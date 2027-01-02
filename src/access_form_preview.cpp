#include "native_control_lock.hpp"
#include "vba_project_types.hpp"
#include "native_class_catalog.hpp"
#include "vba_array.hpp"
#include "native_object_types.hpp"
#include "vba_conditional.hpp"
#include "execution_capabilities.hpp"
#include "native_application_run.hpp"
#include "native_project_documents.hpp"
#include "native_document_open.hpp"
#include "native_macro_set_value.hpp"
#include "native_macro_runner.hpp"
#include "native_public_procedure_run.hpp"
#include "native_macro_function.hpp"
#include "native_field_defaults.hpp"
#include "native_stored_form.hpp"
#include "native_form_save_arguments.hpp"
#include "native_document_catalog.hpp"
#include "native_column_widths.hpp"
#include "native_combo_policy.hpp"
#include "native_row_source_callback.hpp"
#include "native_control_default.hpp"
#include "native_stored_report.hpp"
#include "native_report_page_store.hpp"
#include "native_imported_report_page_store.hpp"
#include "native_report_metadata.hpp"
#include "native_report_imported_page_layout.hpp"
#include "native_report_control_geometry.hpp"
#include "native_continuous_combo_lookup.hpp"
#include "native_report_embedded_raster.hpp"
#include "native_report_text_layout.hpp"
#include "native_report_aggregate.hpp"
#include "native_report_running.hpp"
#include "native_domain_lookup.hpp"
#include <QTextBlock>
#include <QTextLayout>
#include <QGlyphRun>
#include <QRawFont>
#include <QFontMetricsF>
#include <QToolButton>
#include <QStyle>
#include <QStyleOptionComboBox>
#include "access_form_preview.hpp"
#include "native_form_multi_delete_scope.hpp"
#include "native_grid_mime.hpp"
#include "csv.hpp"
#include <QClipboard>
#include <QMimeData>
#include "native_document_parameter_prompt.hpp"
#include "access_form_objects.hpp"
#include "native_access_cursor.hpp"
#include "native_project_close_guard.hpp"
#include "access_list_box.hpp"
#include "native_send_keys.hpp"
#include "native_input_box.hpp"
#include "native_clock_keys.hpp"
#include "access_date_entry.hpp"
#include "native_cell_zoom.hpp"
#include "native_tab_style.hpp"
#include "native_find_value.hpp"
#include "native_selection_filter.hpp"
#include "native_build_criteria.hpp"
#include "native_filter_criteria_window.hpp"
#include "native_advanced_filter_window.hpp"
#include "native_advanced_query_store.hpp"
#include "native_filter_for_input.hpp"
#include <QContextMenuEvent>
#include <QMenu>
#include <QWidgetAction>
#include "native_table_find.hpp"
#include "native_text_replace.hpp"
#include "native_find_record_arguments.hpp"
#include <QVariantMap>
#include <QSqlIndex>
#include <QSqlDriver>
#include <sqlite3.h>

#include "vba_runtime.hpp"
#include "vba_module_context.hpp"
#include "vba_currency.hpp"
#include "vba_decimal.hpp"
#include "vba_calendar.hpp"
#include "dao_database.hpp"
#include "native_observed_record.hpp"
#include "vba_qt_value.hpp"
#include "native_schema_editor.hpp"
#include "access_query.hpp"
#include "access_table_import.hpp"
#include "access_value_list.hpp"
#include "access_autonumber.hpp"
#include "access_format.hpp"
#include "native_report_display_format.hpp"
#include <QElapsedTimer>
#include "sqlite_execution.hpp"
#include "jet_sql_functions.hpp"
#include "vba_analyzer.hpp"
#include "vba_source_codec.hpp"
#include "native_conditional_reference.hpp"

#include <QApplication>
#include <QScreen>
#include <QFont>
#include <QCalendarWidget>
#include <QDate>
#include <QDateTime>
#include <QCloseEvent>
#include <QKeyEvent>
#include <QMouseEvent>
#include <QRubberBand>
#include <QTimer>
#include <QEventLoop>
#include <QScopedValueRollback>
#include <QValidator>
#include <QRegularExpressionValidator>
#include "native_required_digit_mask.hpp"
#include <QScopeGuard>
#include <QSignalBlocker>
#include <QCheckBox>
#include <QDialogButtonBox>
#include <QDoubleSpinBox>
#include <QListWidget>
#include <QListView>
#include <QScrollBar>
#include <QStyledItemDelegate>
#include <QGroupBox>
#include <QTabWidget>
#include <QButtonGroup>
#include <QRadioButton>
#include <QWheelEvent>
#include <QComboBox>
#include <QCompleter>
#include <QStandardItemModel>
#include <QTreeView>
#include <QTableView>
#include <QHeaderView>
#include <QItemSelectionModel>
#include <QAbstractTableModel>
#include <QMainWindow>
#include <QFormLayout>
#include <QHBoxLayout>
#include <QLabel>
#include <QColor>
#include <QPalette>
#include <QPainter>
#include <QStylePainter>
#include <QStyleOptionFrame>
#include <QStyleOptionButton>
#include <QTextDocument>
#include <QAbstractTextDocumentLayout>
#include <QLineEdit>
#include <QMessageBox>
#include <QPushButton>
#include <QRegularExpression>
#include <QScrollArea>
#include <QSqlError>
#include <QSqlQuery>
#include <QSqlRecord>
#include <QSqlField>
#include <QVBoxLayout>

#include <algorithm>
#include <cmath>
#include <functional>
#include <limits>
#include <stdexcept>

namespace {
QString formFindType(int column,const QStringList& names,const QMap<QString,QString>& transport,
                     const QVector<QString>& projectedTypes,bool direct);
class AccessReportRaster final : public QWidget {
public:
    AccessReportRaster(QImage image,QWidget* parent):QWidget(parent),image_(std::move(image)) {setProperty("la_report_raster_verified",true);setProperty("la_report_raster_size",image_.size());}
protected:
    void paintEvent(QPaintEvent*) override {QPainter painter(this);painter.setRenderHint(QPainter::SmoothPixmapTransform);painter.setRenderHint(QPainter::LosslessImageRendering);painter.drawImage(rect(),image_);}
private: QImage image_;
};
class AccessReportHorizontalLine final : public QWidget {
public:
    AccessReportHorizontalLine(QColor color,bool solid,QWidget* parent):QWidget(parent),color_(color),solid_(solid) {}
protected:
    void paintEvent(QPaintEvent*) override {if(solid_){QPainter painter(this);painter.fillRect(rect(),color_);}}
private:
    QColor color_;bool solid_;
};
// A projection of the form's already loaded recordset, not a second query
// or an independent editing model. Data is kept in its original native types.
bool datasheetFloatingNumeric(const QString& type) {
    return type=="SINGLE_REAL"||type=="REAL"||type=="DOUBLE";
}
bool continuousTypedNumeric(const QString& type) {
    return type=="INTEGER1"||type=="INTEGER2"||type=="INTEGER4"||type=="CURRENCY_TICKS"||
           type=="CURRENCY_REAL"||type=="DECIMAL_EXACT"||datasheetFloatingNumeric(type);
}
bool datasheetTypedNumeric(const QString& type) {
    return continuousTypedNumeric(type);
}
QString datasheetTypedText(const QVariant& raw,const QString& type) {
    if(raw.isNull())return {};
    if(datasheetFloatingNumeric(type)) {
        const auto value=linaccess::qtFieldValue(raw,type);
        return QString::number(value.number,'g',std::numeric_limits<double>::max_digits10);
    }
    return linaccess::qtFieldText(raw,type);
}
class FormDatasheetModel final : public QAbstractTableModel {
public:
    struct Column {
        int field{-1};
        QString name,caption,type,format;
        int decimals{255},width{-1},alignment{};
        bool editable{};
        // Only a proved lookup supplies this map.
        // The physical record value remains available through rawValue().
        std::optional<QHash<QString,QString>> lookupCaptions;
        bool checkbox{},tripleState{},lookup{},lookupNumeric{};
        std::optional<QPair<int,int>> decimalShape;
        bool operator==(const Column&) const=default;
    };
    explicit FormDatasheetModel(QObject* parent):QAbstractTableModel(parent){}
    std::function<bool(int,const Column&,const QVariant&)> editCell;
    void setDraft(int row,const QVariantList& values,const QSet<int>& rawFields={}) {
        if(row==draftRow_&&values==draft_&&draftRaw_==rawFields)return;
        const int before=draftRow_;draftRow_=row;draft_=values;draftRaw_=rawFields;
        if(columns_.isEmpty())return;
        const auto notify=[&](int position){if(position>=0&&position<rowCount())emit dataChanged(index(position,0),index(position,columns_.size()-1),{Qt::DisplayRole,Qt::EditRole,Qt::CheckStateRole});};
        notify(before);if(row!=before)notify(row);
    }
    bool replace(const QVector<QVariantList>& rows,const QVector<Column>& columns,bool editExisting=false,bool newSlot=false) {
        if(((rows_.constData()==rows.constData()&&rows_.size()==rows.size())||rows_==rows)&&columns_==columns&&editExisting_==editExisting&&newSlot_==newSlot)return false;
        beginResetModel();rows_=rows;columns_=columns;editExisting_=editExisting;newSlot_=newSlot;draftRow_=-1;draft_.clear();draftRaw_.clear();endResetModel();return true;
    }
    bool isNewRow(int row) const {return newSlot_&&row==rows_.size();}
    QStringList columnNames() const {QStringList result;for(const auto& column:columns_)result.append(column.name);return result;}
    bool plainTextColumn(const QModelIndex& index) const {
        if(!index.isValid()||index.model()!=this||index.column()<0||index.column()>=columns_.size())return false;
        const auto& column=columns_[index.column()];const auto type=column.type.toUpper();
        return !column.checkbox&&!column.lookup&&column.format.isEmpty()&&
            (type=="TEXT"||type.startsWith("VARCHAR")||type.startsWith("CHAR")||type=="CLOB");
    }
    bool navigationPasteColumn(const QModelIndex& index) const {
        if(plainTextColumn(index))return true;
        if(!index.isValid()||index.model()!=this||index.column()<0||index.column()>=columns_.size())return false;
        const auto& column=columns_[index.column()];
        // The existing grid projection already proves these typed
        // TextBox editors and their supported formats; preserve the
        // same raw date/number input and validation path as F2.
        return !column.checkbox&&!column.lookup&&(datasheetTypedNumeric(column.type)||column.type=="DATE"||column.type=="DATETIME");
    }
    bool lookupColumn(const QModelIndex& index) const {
        return index.isValid()&&index.model()==this&&index.row()>=0&&index.row()<rowCount()&&index.column()>=0&&index.column()<columns_.size()&&columns_[index.column()].lookup;
    }
    bool lookupEditor(const QModelIndex& index) const {
        return lookupColumn(index)&&columns_[index.column()].editable&&(isNewRow(index.row())||editExisting_);
    }
    QVariant rawValue(int row,int column) const {
        if(row<0||row>=rowCount()||column<0||column>=columns_.size())return {};
        const auto field=columns_[column].field;
        return row==draftRow_?draft_.value(field):isNewRow(row)?QVariant{}:rows_.at(row).value(field);
    }
    int rowCount(const QModelIndex& parent={}) const override {return parent.isValid()?0:rows_.size()+(newSlot_?1:0);}
    int columnCount(const QModelIndex& parent={}) const override {return parent.isValid()?0:columns_.size();}
    QVariant headerData(int section,Qt::Orientation orientation,int role) const override {
        // Exact original control identity is separate from its displayed
        // attached-label caption, for native SetFocus/ActiveControl.
        if(role==Qt::UserRole&&orientation==Qt::Horizontal)return section>=0&&section<columns_.size()?QVariant(columns_[section].name):QVariant{};
        if(role!=Qt::DisplayRole)return {};
        if(orientation==Qt::Vertical)return isNewRow(section)?QVariant(QStringLiteral("*")):section>=0&&section<rows_.size()?QVariant(section+1):QVariant{};
        return section>=0&&section<columns_.size()?QVariant(columns_[section].caption):QVariant{};
    }
    QVariant data(const QModelIndex& index,int role) const override {
        if(!index.isValid()||index.row()<0||index.row()>=rowCount()||index.column()<0||index.column()>=columns_.size())return {};
        const auto& column=columns_[index.column()];
        // Unknown computed numeric outputs are an observed-Double display
        // lane only. They are never retyped as Currency or exposed as DAO
        // metadata, and the complete rowset is validated before presentation.
        const auto displayType=column.type.isEmpty()?QStringLiteral("REAL"):column.type;
        if(role==Qt::CheckStateRole&&column.checkbox) {
            const auto v=rawValue(index.row(),index.column());
            return static_cast<int>(v.isNull()?(column.tripleState?Qt::PartiallyChecked:Qt::Unchecked):
                v.toLongLong()!=0?Qt::Checked:Qt::Unchecked);
        }
        if(column.checkbox&&(role==Qt::DisplayRole||role==Qt::EditRole))return {};
        if(role==Qt::TextAlignmentRole) {
            const auto type=displayType.toUpper();
            const bool numeric=type.contains("INT")||type.contains("REAL")||type.contains("FLOA")||type.contains("DOUB")||
                type.contains("NUM")||type.contains("DEC")||type.contains("DATE")||type.contains("CURRENCY");
            const auto horizontal=column.alignment==2?Qt::AlignHCenter:column.alignment==3||(column.alignment==0&&(column.lookup?column.lookupNumeric:numeric))?Qt::AlignRight:Qt::AlignLeft;
            return static_cast<int>(horizontal|Qt::AlignVCenter|Qt::AlignAbsolute);
        }
        if(role!=Qt::DisplayRole&&role!=Qt::EditRole)return {};
        const auto value=index.row()==draftRow_?draft_.value(column.field):isNewRow(index.row())?QVariant{}:rows_.at(index.row()).value(column.field);
        if(role==Qt::EditRole) {
            if(!column.editable)return {};
            if(index.row()==draftRow_&&draftRaw_.contains(column.field))return value.toString();
            // The physical Currency value is integral ten-thousandths,
            // not the amount entered into a bound TextBox.
            try {return datasheetTypedNumeric(column.type)?datasheetTypedText(value,column.type):value.toString();}
            catch(const std::exception&){return {};}
        }
        if(index.row()==draftRow_&&draftRaw_.contains(column.field))return value.toString();
        if(column.lookupCaptions) {
            if(value.isNull())return QString{};
            const auto key=linaccess::nativeReportLookupKey(value);
            return key&&column.lookupCaptions->contains(*key)?column.lookupCaptions->value(*key):QStringLiteral("#Fehler");
        }
        try {
            if(column.format.isEmpty())return linaccess::qtFieldText(value,displayType);
            if(value.isNull()) {
                const auto literal=linaccess::accessExplicitNullDisplay(column.format.toUtf8().toStdString());
                return literal?QString::fromStdString(*literal):QString{};
            }
            return QString::fromStdString(linaccess::formatAccessTableNumber(linaccess::qtFieldValue(value,displayType),
                column.format.toUtf8().toStdString(),column.decimals).asText());
        }catch(const linaccess::VbaRuntimeError& error){return "#Fehler ("+QString::number(error.number)+")";}
        catch(const std::exception&){return QStringLiteral("#Fehler");}
    }
    Qt::ItemFlags flags(const QModelIndex& index) const override {
        if(!index.isValid()||index.column()<0||index.column()>=columns_.size()||index.row()<0||index.row()>=rowCount())return Qt::NoItemFlags;
        auto result=Qt::ItemFlags(Qt::ItemIsEnabled|Qt::ItemIsSelectable);
        const auto& column=columns_[index.column()];
        if(column.editable&&editCell&&(isNewRow(index.row())||editExisting_)) {
            if(column.checkbox) {
                result|=Qt::ItemIsUserCheckable;
                if(column.tripleState)result|=Qt::ItemIsUserTristate;
            } else if(!column.lookup)result|=Qt::ItemIsEditable; // The actual bound ComboBox owns lookup editing.
        }
        return result;
    }
    bool setData(const QModelIndex& index,const QVariant& value,int role) override {
        const auto capabilities=flags(index);
        if((role==Qt::CheckStateRole&&!(capabilities&Qt::ItemIsUserCheckable))||
           (role==Qt::EditRole&&!(capabilities&Qt::ItemIsEditable))||
           (role!=Qt::CheckStateRole&&role!=Qt::EditRole))return false;
        const auto column=columns_.at(index.column());
        return editCell(index.row(),column,value);
    }
private:
    QVector<QVariantList> rows_;
    QVector<Column> columns_;
    int draftRow_{-1};QVariantList draft_;QSet<int> draftRaw_;bool editExisting_{},newSlot_{};
};
// Use the very same style option as the painting delegate for a real
// checkbox hit. A default Qt delegate consumes the indicator press
// before QTableView selects a different record; the form must own that
// navigation and only then accept the matching release.
class FormDatasheetDelegate final : public QStyledItemDelegate {
public:
    using QStyledItemDelegate::QStyledItemDelegate;
    QWidget* createEditor(QWidget* parent,const QStyleOptionViewItem& option,const QModelIndex& index) const override {
        auto* editor=QStyledItemDelegate::createEditor(parent,option,index);
        if(auto* line=qobject_cast<QLineEdit*>(editor)) {
            // The default Qt string editor silently cuts text at 32767
            // UTF-16 units before setEditorData. Match the bound form
            // TextBox's capacity; physical field validation stays authoritative.
            line->setMaxLength(std::numeric_limits<int>::max());
            line->setProperty("la_form_datasheet_cell_index",QVariant::fromValue(QPersistentModelIndex(index)));
        }
        return editor;
    }
    bool zoomCellEditor(QLineEdit* editor,QTableView* grid) const {
        if(!editor||!grid||!grid->isVisible()||!editor->isVisible()||!editor->isEnabled()||
           !grid->viewport()->isAncestorOf(editor)||editor->property("la_form_datasheet_zoom_open").toBool())return false;
        if(auto* modal=QApplication::activeModalWidget();modal&&!modal->isAncestorOf(editor)&&modal!=grid->window())return false;
        auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());
        const auto target=editor->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
        if(!model||!target.isValid()||target.model()!=model||target!=grid->currentIndex()||
           !model->plainTextColumn(target)||model->isNewRow(target.row())||!(model->flags(target)&Qt::ItemIsEditable))return false;
        const QPointer<QLineEdit> line(editor);const QPointer<QTableView> sheet(grid);
        const auto original=editor->text();const auto previous=editor->property("la_form_datasheet_zoom_open");
        editor->setProperty("la_form_datasheet_zoom_open",true);
        const auto opening=qScopeGuard([line,previous]{if(line)line->setProperty("la_form_datasheet_zoom_open",previous);});
        const auto result=linaccess::nativeCellZoom(editor,original,editor->isReadOnly());
        if(!result||(!result->modified&&result->text==original))return true;
        if(!line||!sheet||!target.isValid()||target.model()!=sheet->model()||sheet->currentIndex()!=target||
           !sheet->isVisible()||!sheet->viewport()->isAncestorOf(line)||!line->isVisible()||!line->isEnabled()||line->isReadOnly()||
           line->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>()!=target||line->text()!=original||
           !(target.flags()&Qt::ItemIsEditable))
            throw linaccess::VbaRuntimeError(2501,"Datasheet Zoom editor changed");
        if(result->text.size()>line->maxLength())throw linaccess::VbaRuntimeError(3251,"Zoom text exceeds the native editor capacity");
        // Preserve the actual transient editor and its draft. The delegate
        // normally validates the cell on a later edit commit, not Zoom.
        line->setText(result->text);line->setModified(true);return true;
    }
    enum class CellFinish {Unavailable,Refused,Accepted};
    CellFinish finishCellEditor(QLineEdit* editor,QTableView* grid) {
        if(!editor||!grid||!grid->isVisible()||!editor->isVisible()||!editor->isEnabled()||editor->isReadOnly()||
           !grid->viewport()->isAncestorOf(editor)||editor->property("la_form_datasheet_zoom_open").toBool()||
           editor->property("la_form_datasheet_f2_commit").toBool())return CellFinish::Unavailable;
        auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());
        const auto target=editor->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
        if(!model||!target.isValid()||target.model()!=model||target!=grid->currentIndex()||
           !(model->flags(target)&Qt::ItemIsEditable))return CellFinish::Unavailable;
        const QPointer<QLineEdit> line(editor);const QPointer<QTableView> sheet(grid);
        const auto previous=editor->property("la_form_datasheet_f2_commit");
        editor->setProperty("la_form_datasheet_f2_commit",true);
        const auto committing=qScopeGuard([line,previous]{if(line)line->setProperty("la_form_datasheet_f2_commit",previous);});
        // F2 leaves the same field's edit mode through the same actual
        // typed cell-validation path as ordinary delegate editing.
        if(!model->setData(target,editor->text(),Qt::EditRole)) {
            if(line&&sheet&&line->isVisible()&&target.isValid()&&sheet->currentIndex()==target)line->setFocus(Qt::OtherFocusReason);
            return CellFinish::Refused;
        }
        if(!sheet||!target.isValid()||sheet->currentIndex()!=target)return CellFinish::Refused;
        if(line)emit closeEditor(line,QAbstractItemDelegate::NoHint);
        if(!sheet||!target.isValid()||sheet->currentIndex()!=target)return CellFinish::Refused;
        sheet->setFocus(Qt::OtherFocusReason);
        return CellFinish::Accepted;
    }
    // 0: no pending form field (ordinary Qt editor cancellation);
    // 1: the actual pending field was undone; -1: refused/stale.
    std::function<int(const QPersistentModelIndex&)> undoPendingField;
    bool cancelPendingCellEditor(QLineEdit* editor,QTableView* grid) {
        if(!editor||!grid||!grid->isVisible()||!editor->isVisible()||
           !grid->viewport()->isAncestorOf(editor)||!undoPendingField)return false;
        const auto target=editor->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
        if(!target.isValid()||target.model()!=grid->model()||target!=grid->currentIndex())return false;
        const QPointer<QLineEdit> line(editor);const QPointer<QTableView> sheet(grid);
        const auto previous=editor->property("la_form_datasheet_f2_commit");
        editor->setProperty("la_form_datasheet_f2_commit",true);
        const auto undoing=qScopeGuard([line,previous]{if(line)line->setProperty("la_form_datasheet_f2_commit",previous);});
        const int undone=undoPendingField(target);
        if(undone==0)return false; // no form draft, delegate's ordinary Escape suffices
        if(undone<0)return true; // do not fall through to record Undo on refusal
        if(line)emit closeEditor(line,QAbstractItemDelegate::NoHint);
        if(sheet&&target.isValid()&&sheet->currentIndex()==target)sheet->setFocus(Qt::OtherFocusReason);
        return true;
    }
    std::function<bool(QKeyEvent*)> documentKeyRequested;
    std::function<bool(const QPersistentModelIndex&)> newlineOnEnter;
    std::function<bool(const QPersistentModelIndex&,bool)> fieldShortcut;
    bool eventFilter(QObject* watched,QEvent* event) override {
        auto* line=qobject_cast<QLineEdit*>(watched);
        if(line&&(line->property("la_form_datasheet_zoom_open").toBool()||line->property("la_form_datasheet_f2_commit").toBool())&&event->type()==QEvent::FocusOut)
            return false; // The scoped modal or explicit F2 path owns this edit validation.
        if(line&&event->type()==QEvent::KeyPress) {
            auto* key=static_cast<QKeyEvent*>(event);
            const auto keyModifiers=key->modifiers()&~Qt::KeypadModifier;
            if((key->key()==Qt::Key_Return||key->key()==Qt::Key_Enter)&&
               (keyModifiers==Qt::ControlModifier||(keyModifiers==Qt::NoModifier&&newlineOnEnter&&newlineOnEnter(line->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>())))) {
                for(auto* parent=line->parentWidget();parent;parent=parent->parentWidget())
                    if(auto* grid=qobject_cast<QTableView*>(parent)) {
                        auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());
                        const auto target=line->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
                        if(model&&grid->isVisible()&&line->isVisible()&&line->isEnabled()&&!line->isReadOnly()&&
                           target.isValid()&&target.model()==model&&target==grid->currentIndex()&&model->plainTextColumn(target)&&
                           (target.flags()&Qt::ItemIsEditable)&&
                           !line->property("la_form_datasheet_zoom_open").toBool()&&
                           !line->property("la_form_datasheet_f2_commit").toBool()&&
                           line->text().size()-line->selectedText().size()+2<=line->maxLength())
                            line->insert(QStringLiteral("\r\n"));
                        return true;
                    }
            }
            if(const auto text=linaccess::nativeClockKeyText(*key)) {
                for(auto* parent=line->parentWidget();parent;parent=parent->parentWidget())
                    if(auto* grid=qobject_cast<QTableView*>(parent)) {
                        const auto target=line->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
                        if(grid->isVisible()&&line->isVisible()&&line->isEnabled()&&!line->isReadOnly()&&
                           target.isValid()&&target.model()==grid->model()&&target==grid->currentIndex()&&
                           (target.flags()&Qt::ItemIsEditable)&&
                           !line->property("la_form_datasheet_zoom_open").toBool()&&
                           !line->property("la_form_datasheet_f2_commit").toBool()&&
                           line->text().size()-line->selectedText().size()+text->size()<=line->maxLength())
                            line->insert(*text);
                        return true;
                    }
            }
            const bool fieldDefault=key->key()==Qt::Key_Space&&keyModifiers==(Qt::ControlModifier|Qt::AltModifier);
            if(fieldDefault||(key->key()==Qt::Key_Apostrophe&&keyModifiers==Qt::ControlModifier)) {
                const QPointer<QLineEdit> editor(line);QPointer<QTableView> sheet;
                const auto cell=line->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
                for(auto* parent=line->parentWidget();parent;parent=parent->parentWidget())if((sheet=qobject_cast<QTableView*>(parent)))break;
                if(fieldShortcut&&sheet&&sheet->isVisible()&&editor->isVisible()&&editor->isEnabled()&&!editor->isReadOnly()&&
                   cell.isValid()&&cell.model()==sheet->model()&&cell==sheet->currentIndex()&&
                   !editor->property("la_form_datasheet_zoom_open").toBool()&&!editor->property("la_form_datasheet_f2_commit").toBool()&&
                   fieldShortcut(cell,fieldDefault)&&editor&&sheet&&cell.isValid()&&cell==sheet->currentIndex()) {
                    setEditorData(editor,cell);editor->setFocus(Qt::OtherFocusReason);
                }
                return true;
            }
            if(key->key()==Qt::Key_F2&&(key->modifiers()&~Qt::KeypadModifier)==Qt::ShiftModifier&&documentKeyRequested)
                if(documentKeyRequested(key))return true; // use ordinary form command/error handling
            if(key->key()==Qt::Key_F2&&(key->modifiers()&~Qt::KeypadModifier)==Qt::NoModifier)
                for(auto* parent=line->parentWidget();parent;parent=parent->parentWidget())
                    if(auto* grid=qobject_cast<QTableView*>(parent)) {
                        if(finishCellEditor(line,grid)!=CellFinish::Unavailable)return true;
                        break;
                    }
            if((key->key()==Qt::Key_Return||key->key()==Qt::Key_Enter)&&(key->modifiers()&~Qt::KeypadModifier)==Qt::ShiftModifier)
                for(auto* parent=line->parentWidget();parent;parent=parent->parentWidget())
                    if(auto* grid=qobject_cast<QTableView*>(parent)) {
                        const auto finished=finishCellEditor(line,grid);
                        if(finished==CellFinish::Accepted) {
                            if(documentKeyRequested)(void)documentKeyRequested(key);
                            return true;
                        }
                        if(finished==CellFinish::Refused)return true; // do not save any other field after rejected cell validation
                        break;
                    }
            if(key->key()==Qt::Key_Escape&&(key->modifiers()&~Qt::KeypadModifier)==Qt::NoModifier)
                for(auto* parent=line->parentWidget();parent;parent=parent->parentWidget())
                    if(auto* grid=qobject_cast<QTableView*>(parent)) {
                        if(cancelPendingCellEditor(line,grid))return true;
                        break;
                    }
        }
        return QStyledItemDelegate::eventFilter(watched,event);
    }
    QRect checkboxIndicator(const QTableView& grid,const QModelIndex& index) const {
        if(!index.isValid()||!index.data(Qt::CheckStateRole).isValid())return {};
        QStyleOptionViewItem option;option.initFrom(&grid);option.rect=grid.visualRect(index);option.widget=&grid;
        initStyleOption(&option,index);
        return grid.style()->subElementRect(QStyle::SE_ItemViewItemCheckIndicator,&option,&grid);
    }
};
class FormDatasheetView final : public QTableView {
public:
    using QTableView::QTableView;
    std::function<void()> positionEditor;
    void moveLookupFocus(bool forward) {
        const auto next=moveCursor(forward?MoveNext:MovePrevious,Qt::NoModifier);
        if(next.isValid()){setCurrentIndex(next);scrollTo(currentIndex());}
    }
protected:
    void scrollContentsBy(int dx,int dy) override {QTableView::scrollContentsBy(dx,dy);if(positionEditor)positionEditor();}
    void resizeEvent(QResizeEvent* event) override {QTableView::resizeEvent(event);if(positionEditor)positionEditor();}
};
bool formDatasheetHasTransientEditor(const QTableView& grid) {
    for(auto* combo:grid.findChildren<QComboBox*>())if(combo->isVisible()&&
        (combo->view()->isVisible()||(combo->lineEdit()&&combo->lineEdit()->isModified())))return true;
    for(auto* editor:grid.findChildren<QLineEdit*>())if(editor->isVisible()&&!qobject_cast<QComboBox*>(editor->parentWidget()))return true;
    return false;
}
// A native continuous form repeats the detail section geometry once per
// real record. The delegate draws field values from the same checked
// bound read-only model used for native datasheets, not a second query.
struct ContinuousFormPart {
    QRect rectangle;
    QString caption,controlName;
    int column{-1};
    QFont font;
    QColor foreground,background;
    Qt::Alignment alignment{Qt::AlignLeft|Qt::AlignVCenter};
    bool fill{},checkbox{},tripleState{},combo{};
};
struct ContinuousStaticBand {
    QVector<ContinuousFormPart> parts;
    int height{};
    QColor background;
};
struct ContinuousFormPresentation {
    QVector<ContinuousFormPart> parts;
    ContinuousStaticBand header,footer;
    QVector<FormDatasheetModel::Column> columns;
    QSize rowSize;
    QColor background;
    int markerWidth{};
    bool dividingLines{},editable{},dirty{},recordSelected{};
};
class ContinuousFormDelegate final : public QStyledItemDelegate {
public:
    explicit ContinuousFormDelegate(QObject* parent):QStyledItemDelegate(parent){}
    ContinuousFormPresentation presentation;
    QSize sizeHint(const QStyleOptionViewItem&,const QModelIndex&) const override {return presentation.rowSize;}
    void paint(QPainter* painter,const QStyleOptionViewItem& option,const QModelIndex& index) const override {
        painter->save();painter->setClipRect(option.rect);painter->translate(option.rect.topLeft());
        const QRect band(QPoint(),presentation.rowSize);painter->fillRect(band,presentation.background);
        const bool current=option.state.testFlag(QStyle::State_Selected);
        const auto* model=dynamic_cast<const FormDatasheetModel*>(index.model());
        const bool newRow=model&&model->isNewRow(index.row());
        if(presentation.markerWidth>0) {
            const QRect marker(0,0,presentation.markerWidth,band.height());
            const bool selectedRecord=current&&presentation.recordSelected;
            painter->fillRect(marker,option.palette.color(selectedRecord?QPalette::Highlight:QPalette::Button));
            if(current||newRow) {
                painter->setPen(option.palette.color(selectedRecord?QPalette::HighlightedText:QPalette::ButtonText));
                painter->drawText(marker,Qt::AlignHCenter|Qt::AlignVCenter,current&&presentation.dirty?QStringLiteral("✎"):newRow?QStringLiteral("*"):QStringLiteral("▶"));
            }
        }
        for(const auto& part:presentation.parts) {
            if(current&&presentation.editable&&!part.controlName.isEmpty())continue; // The actual TextBox paints this record.
            const auto rect=part.rectangle.translated(presentation.markerWidth,0);
            painter->save();painter->setClipRect(rect,Qt::IntersectClip);
            if(part.fill)painter->fillRect(rect,part.background);
            if(part.checkbox&&model) {
                const auto raw=model->rawValue(index.row(),part.column);
                QStyleOptionButton state;state.rect=rect;state.text=part.caption;state.palette=option.palette;
                state.palette.setColor(QPalette::WindowText,part.foreground);state.palette.setColor(QPalette::ButtonText,part.foreground);
                state.state=QStyle::State_Enabled|(raw.isNull()?(part.tripleState?QStyle::State_NoChange:QStyle::State_Off):
                    raw.toLongLong()!=0?QStyle::State_On:QStyle::State_Off);
                painter->setFont(part.font);
                const auto* style=option.widget?option.widget->style():QApplication::style();
                style->drawControl(QStyle::CE_CheckBox,&state,painter,option.widget);
                painter->restore();continue;
            }
            if(part.combo&&model) {
                QStyleOptionComboBox state;state.rect=rect;state.editable=true;state.palette=option.palette;
                state.state=QStyle::State_Enabled;state.subControls=QStyle::SC_All;
                state.palette.setColor(QPalette::Base,part.background);state.palette.setColor(QPalette::Text,part.foreground);
                const auto* style=option.widget?option.widget->style():QApplication::style();
                style->drawComplexControl(QStyle::CC_ComboBox,&state,painter,option.widget);
                const auto field=style->subControlRect(QStyle::CC_ComboBox,&state,QStyle::SC_ComboBoxEditField,option.widget);
                painter->setFont(part.font);painter->setPen(part.foreground);
                const auto text=index.sibling(index.row(),part.column).data(Qt::DisplayRole).toString();
                painter->drawText(field.adjusted(2,0,-2,0),static_cast<int>(part.alignment)|Qt::TextSingleLine,text);
                painter->restore();continue;
            }
            if(part.column>=0) {
                painter->setPen(option.palette.color(QPalette::Mid));painter->drawRect(rect.adjusted(0,0,-1,-1));
            }
            painter->setFont(part.font);painter->setPen(part.foreground);
            const auto text=part.column>=0?index.sibling(index.row(),part.column).data(Qt::DisplayRole).toString():part.caption;
            painter->drawText(rect.adjusted(3,0,-3,0),static_cast<int>(part.alignment)|Qt::TextSingleLine,text);
            painter->restore();
        }
        if(presentation.dividingLines) {
            painter->setPen(option.palette.color(QPalette::Mid));painter->drawLine(0,band.height()-1,band.width()-1,band.height()-1);
        }
        if(current&&presentation.markerWidth==0) {
            painter->setPen(option.palette.color(QPalette::Highlight));painter->drawRect(band.adjusted(0,0,-1,-1));
        }
        painter->restore();
    }
};
// The passive repeated records retain their delegate. Only the current
// editable record uses the actual existing bound TextBox widgets.
class ContinuousFormView final : public QListView {
public:
    using QListView::QListView;
    std::function<void()> positionEditors;
    std::function<void(const QPoint&)> clickEditor;
protected:
    void scrollContentsBy(int dx,int dy) override {
        QListView::scrollContentsBy(dx,dy);if(positionEditors)positionEditors();
    }
    void resizeEvent(QResizeEvent* event) override {
        QListView::resizeEvent(event);if(positionEditors)positionEditors();
    }
    void mousePressEvent(QMouseEvent* event) override {
        const QPointer<ContinuousFormView> alive(this);const auto point=event->position().toPoint();
        const bool left=event->button()==Qt::LeftButton;
        QListView::mousePressEvent(event);
        if(alive&&left&&clickEditor)clickEditor(point);
    }
};
// The form header/footer remain fixed above and below the scrolling
// detail viewport. They are not another record, and static labels do
// not introduce a second copy of any bound control.
class ContinuousFormBand final : public QWidget {
public:
    explicit ContinuousFormBand(QListView* list,QWidget* parent):QWidget(parent),list_(list) {
        setSizePolicy(QSizePolicy::Expanding,QSizePolicy::Fixed);
        setFocusPolicy(Qt::NoFocus);
        setFixedHeight(0);
        connect(list->horizontalScrollBar(),&QScrollBar::valueChanged,this,[this]{update();});
    }
    void apply(const ContinuousStaticBand& band,int markerWidth,int width) {
        band_=band;markerWidth_=markerWidth;width_=width;
        setFixedHeight(band_.height);setVisible(band_.height>0);update();
    }
protected:
    void paintEvent(QPaintEvent*) override {
        if(!list_||band_.height<=0)return;
        QPainter painter(this);
        painter.fillRect(rect(),palette().color(QPalette::Window));
        const int left=list_->viewport()->geometry().left();
        const int offset=list_->horizontalScrollBar()->value();
        painter.setClipRect(QRect(left,0,list_->viewport()->width(),height()));
        painter.translate(left-offset,0);
        painter.fillRect(QRect(0,0,width_,height()),band_.background);
        for(const auto& part:band_.parts) {
            const auto target=part.rectangle.translated(markerWidth_,0);
            painter.save();painter.setClipRect(target,Qt::IntersectClip);
            if(part.fill)painter.fillRect(target,part.background);
            painter.setFont(part.font);painter.setPen(part.foreground);
            painter.drawText(target.adjusted(3,0,-3,0),static_cast<int>(part.alignment)|Qt::TextSingleLine,part.caption);
            painter.restore();
        }
    }
private:
    QPointer<QListView> list_;
    ContinuousStaticBand band_;
    int markerWidth_{},width_{};
};
class AccessSectionCanvas final : public QWidget {
public:
    AccessSectionCanvas(int contentWidth,QVector<QPair<QRect,QColor>> backgrounds,QWidget* parent)
        : QWidget(parent),contentWidth_(contentWidth),backgrounds_(std::move(backgrounds)) {}
    void replaceLayout(int contentWidth,QVector<QPair<QRect,QColor>> backgrounds) {
        contentWidth_=contentWidth;backgrounds_=std::move(backgrounds);
        setProperty("la_section_runtime_backgrounds",QVariant{});update();
    }
protected:
    void paintEvent(QPaintEvent* event) override {
        QWidget::paintEvent(event);
        QPainter painter(this);
        const auto active=property("la_print_band_rect");
        if (active.isValid()) {
            painter.fillRect(active.toRect(),property("la_print_band_color").value<QColor>());
            return;
        }
        for (const auto& band:backgrounds_)
            painter.fillRect(QRect(0,band.first.y(),contentWidth_,band.first.height()),band.second);
        const auto overrides=property("la_section_runtime_backgrounds").toMap();
        for(const auto& value:overrides) {
            const auto background=value.toMap();
            painter.fillRect(background.value("rect").toRect(),background.value("color").value<QColor>());
        }
    }
private:
    int contentWidth_;
    QVector<QPair<QRect,QColor>> backgrounds_;
};
void waitForNativeDialog(QDialog* document) {
    if(!document || !document->isVisible()) return;
    QEventLoop loop;
    class VisibilityWatcher final : public QObject {
    public:
        explicit VisibilityWatcher(QEventLoop& loop):loop_(loop) {}
        bool eventFilter(QObject* watched,QEvent* event) override {
            if(event->type()==QEvent::Hide) loop_.quit();
            return QObject::eventFilter(watched,event);
        }
    private:
        QEventLoop& loop_;
    } watcher(loop);
    document->installEventFilter(&watcher);
    QObject::connect(document,&QDialog::finished,&loop,&QEventLoop::quit);
    QObject::connect(document,&QObject::destroyed,&loop,&QEventLoop::quit);
    loop.exec();
}
QPointer<AccessFormPreview>& activeDocument() {
    static QPointer<AccessFormPreview> document;
    return document;
}
struct DatabaseWindowContext { QPointer<QWidget> window; QString project; };
DatabaseWindowContext& databaseWindowContext() { static DatabaseWindowContext context; return context; }
QSet<QString>& closingProjects() { static QSet<QString> projects; return projects; }
QString projectKey(const QSqlDatabase& db) { return db.connectionName()+QChar(0)+db.databaseName(); }

bool closeWithProjectPreflight(const QString& connection,const std::function<bool()>& closeDocuments) {
    QVector<QPointer<QWidget>> windows;
    for(auto* window:QApplication::topLevelWidgets())
        if(dynamic_cast<linaccess::NativeProjectCloseGuard*>(window)) windows.append(window);

    QVector<linaccess::NativeProjectCloseGuard::Completion> participants;
    bool accepted=false;
    const auto finish=qScopeGuard([&] {
        for(const auto& participant:participants)
            if(participant) participant(accepted);
    });
    for(const auto& window:windows) {
        if(!window) continue;
        auto* guard=dynamic_cast<linaccess::NativeProjectCloseGuard*>(window.data());
        auto prepared=guard->prepareProjectClose(connection);
        if(!prepared) return false;
        participants.append(std::move(*prepared));
    }
    accepted=closeDocuments();
    return accepted;
}
int& nativeExecutionDepth() { static thread_local int depth=0; return depth; }
int& calculatedReferenceEvaluationDepth() { static thread_local int depth=0; return depth; }
QVector<QPointer<AccessFormPreview>>& pendingFormDisposals() {
    static thread_local QVector<QPointer<AccessFormPreview>> pending; return pending;
}
void disposeClosedForms() {
    if (nativeExecutionDepth()!=0) return;
    linaccess::resetNativeHourglass();
    auto pending=std::move(pendingFormDisposals()); pendingFormDisposals().clear();
    for (const auto& form:pending) if (form) form->deleteLater();
}
void deferFormDisposal(AccessFormPreview* form) {
    auto& pending=pendingFormDisposals();
    if (!pending.contains(form)) pending.append(form);
    disposeClosedForms();
}

void clearDefaultError(QWidget* widget) {
    widget->setProperty("la_default_error",0);
    auto* editor=qobject_cast<QLineEdit*>(widget);
    if(auto* combo=qobject_cast<QComboBox*>(widget)) editor=combo->lineEdit();
    if(editor && editor->property("la_default_placeholder").isValid()) {
        editor->setPlaceholderText(editor->property("la_default_placeholder").toString()); editor->setProperty("la_default_placeholder",QVariant{});
    }
    if(widget->property("la_default_tooltip").isValid()) {
        widget->setToolTip(widget->property("la_default_tooltip").toString()); widget->setProperty("la_default_tooltip",QVariant{});
    }
}
enum class NativeMousePhase { Down, Up, Move };
using NativeMouseHandler=std::function<bool(QMouseEvent*,NativeMousePhase)>;
// A validator, rather than QLineEdit::setInputMask, preserves arbitrary
// values loaded from the database or assigned by VBA. Only real user edits
// are restricted. This is the pure obligatory-digit subset, not Access's
// literal/optional/overtyping mask renderer.
class RequiredDigitMaskValidator final : public QValidator {
public:
    RequiredDigitMaskValidator(QLineEdit* editor,int digits,int capacity):QValidator(editor),editor_(editor),digits_(digits),capacity_(capacity){}
    int digits() const{return digits_;}
    int capacity() const{return capacity_;}
    State validate(QString& text,int&) const override {
        if(editor_->property("la_digit_mask_programmatic").toBool())return Acceptable;
        if(!linaccess::nativeAsciiMaskDigits(text)||text.size()>capacity_)return Invalid;
        return text.isEmpty()||text.size()>=digits_?Acceptable:Intermediate;
    }
private:
    QLineEdit* editor_;
    int digits_,capacity_;
};
class RegionalDateMaskValidator final : public QRegularExpressionValidator {
public:
    RegionalDateMaskValidator(QLineEdit* editor,const linaccess::NumericShortDateLayout& layout)
        :QRegularExpressionValidator(QRegularExpression(
            "(?:[0-9]{1,2}"+QRegularExpression::escape(layout.separator)+"[0-9]{1,2}"+
            QRegularExpression::escape(layout.separator)+"[0-9]{2})?"),editor),editor_(editor) {setLocale(QLocale());}
    State validate(QString& text,int& position) const override {
        if(editor_->property("la_digit_mask_programmatic").toBool())return Acceptable;
        return QRegularExpressionValidator::validate(text,position);
    }
private:QLineEdit* editor_;
};
class AccessTextBox : public QLineEdit {
public:
    using QLineEdit::QLineEdit;
    std::function<void()> clicked;
    NativeMouseHandler mouse;
protected:
    void mousePressEvent(QMouseEvent* event) override {
        pressed_=event->button()==Qt::LeftButton;
        const QPointer<QLineEdit> alive(this); const auto callback=mouse;
        QLineEdit::mousePressEvent(event);
        if(alive && callback && !callback(event,NativeMousePhase::Down) && alive) pressed_=false;
    }
    void mouseDoubleClickEvent(QMouseEvent* event) override {
        pressed_=false;
        QLineEdit::mouseDoubleClickEvent(event);
    }
    void mouseReleaseEvent(QMouseEvent* event) override {
        const bool fire=pressed_ && event->button()==Qt::LeftButton && rect().contains(event->position().toPoint());
        pressed_=false;
        const auto callback=clicked; const auto released=mouse; const QPointer<QLineEdit> alive(this);
        QLineEdit::mouseReleaseEvent(event);
        if(alive && released && !released(event,NativeMousePhase::Up)) return;
        if(alive && fire && callback) callback();
    }
    void mouseMoveEvent(QMouseEvent* event) override {
        const QPointer<QLineEdit> alive(this);
        const auto callback=hasMouseTracking() ? mouse : NativeMouseHandler{};
        QLineEdit::mouseMoveEvent(event);
        if(alive && callback) (void)callback(event,NativeMousePhase::Move);
    }
private:
    bool pressed_{};
};
class AccessReportTextBox final : public AccessTextBox, public NativeReportTextLayout {
public:
    using AccessTextBox::AccessTextBox;
    void setReportTextClip(std::optional<QRect> clip) override { reportClip_=clip; }
    QVector<QRectF> reportTextLines() const override {
        QStyleOptionFrame frame; const auto area=textArea(frame);
        if(area.width()<=0) return {};
        QTextDocument text; prepareText(text,area.width());
        (void)text.size(); // Force layout before visiting QTextLayout lines.
        QVector<QRectF> result;
        for(auto block=text.begin();block.isValid();block=block.next()) {
            const auto* layout=block.layout();
            for(int index=0;index<layout->lineCount();++index) {
                const auto line=layout->lineAt(index);
                const auto ink=lineInk(line);
                if(!ink.isEmpty()) result.append(ink.translated(QPointF(area.topLeft())+layout->position()));
            }
        }
        return result;
    }
    QSize sizeHint() const override {
        auto result=QLineEdit::sizeHint(); QStyleOptionFrame frame;
        const auto area=textArea(frame); if(area.width()<=0) return result;
        QTextDocument text; prepareText(text,area.width());
        const double content=text.size().height(); const int extra=qMax(0,height()-area.height());
        if(!std::isfinite(content) || content>std::numeric_limits<int>::max()-extra)
            return QSize(result.width(),std::numeric_limits<int>::max());
        result.setHeight(qMax(1,int(std::ceil(content))+extra)); return result;
    }
protected:
    void paintEvent(QPaintEvent*) override {
        QStyleOptionFrame frame; const auto area=textArea(frame);
        QStylePainter painter(this);
        if(reportClip_) painter.setClipRect(*reportClip_);
        painter.drawPrimitive(QStyle::PE_PanelLineEdit,frame);
        if(area.isEmpty()) return;
        QTextDocument text; prepareText(text,area.width());
        painter.setClipRect(reportClip_ ? area.intersected(*reportClip_) : area);
        painter.translate(area.topLeft());
        if(reportClip_) {
            (void)text.size();
            const auto fragment=QRectF(area.intersected(*reportClip_)).translated(-area.topLeft());
            painter.setPen(frame.palette.color(QPalette::Text));
            for(auto block=text.begin();block.isValid();block=block.next()) {
                const auto* layout=block.layout();
                for(int index=0;index<layout->lineCount();++index) {
                    const auto line=layout->lineAt(index);
                    if(lineInk(line).translated(layout->position()).intersects(fragment))
                        line.draw(&painter,layout->position());
                }
            }
        } else {
            QAbstractTextDocumentLayout::PaintContext context; context.palette=frame.palette;
            text.documentLayout()->draw(&painter,context);
        }
    }
private:
    std::optional<QRect> reportClip_;
    QRectF lineInk(const QTextLine& line) const {
        QRectF ink;
        for(const auto& run:line.glyphRuns()) {
            const auto glyphs=run.glyphIndexes(); const auto positions=run.positions();
            for(qsizetype glyph=0;glyph<glyphs.size();++glyph) {
                const auto box=run.rawFont().boundingRect(glyphs[glyph]).translated(positions[glyph]);
                if(!box.isEmpty()) ink=ink.isEmpty() ? box : ink.united(box);
            }
        }
        const QFontMetricsF metrics(font());
        const auto decoration=[&](double displacement) {
            const QRectF box(line.x(),line.y()+line.ascent()+displacement,
                             line.naturalTextWidth(),qMax(1.0,metrics.lineWidth()));
            if(!box.isEmpty()) ink=ink.isEmpty() ? box : ink.united(box);
        };
        if(font().underline()) decoration(metrics.underlinePos());
        if(font().strikeOut()) decoration(-metrics.strikeOutPos());
        if(font().overline()) decoration(-metrics.overlinePos());
        return ink;
    }
    QRect textArea(QStyleOptionFrame& frame) const {
        initStyleOption(&frame);
        auto area=style()->subElementRect(QStyle::SE_LineEditContents,&frame,this);
        const auto margins=textMargins();
        return area.adjusted(margins.left()+2,margins.top(),-margins.right()-2,-margins.bottom());
    }
    void prepareText(QTextDocument& text,int width) const {
        text.setDocumentMargin(0); text.setDefaultFont(font());
        QTextOption options; options.setWrapMode(QTextOption::WrapAtWordBoundaryOrAnywhere);
        options.setAlignment(alignment() & Qt::AlignHorizontal_Mask);
        text.setDefaultTextOption(options);
        // Normal QLineEdit display text flattens paragraph characters. Use
        // its original text only for unmasked normal echo; preserve the
        // authoritative display string for password/other input masks.
        const auto presentation=echoMode()==QLineEdit::Normal && inputMask().isEmpty()
            ? QLineEdit::text() : displayText();
        text.setPlainText(presentation); text.setTextWidth(width);
    }
};
class AccessComboBox final : public QComboBox {
public:
    explicit AccessComboBox(QWidget* parent) : QComboBox(parent) {
        connect(this,&QComboBox::currentIndexChanged,this,[this] { popupRow_=-1; });
    }
    std::function<bool()> preparePopup;
    void showPopup() override {
        ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
        if (!isVisible() || !isEnabled() || property("la_access_input_readonly").toBool()) return;
        if (preparePopup && !preparePopup()) return;
        // Qt also emits activated for the current popup row. Compare rows,
        // since different bound keys can have identical display labels.
        popupRow_=currentIndex()>=0 && currentText()==itemText(currentIndex()) ? currentIndex() : -1;
        // SaveAsText ListWidth is in twips; Auto is the control width.
        // Set the native popup container, not the control or its row model.
        auto* popup=view()->window();
        const int twips=property("la_access_list_width_twips").toInt();
        const auto* currentScreen=screen();if(!currentScreen){QComboBox::showPopup();return;}
        const auto available=currentScreen->availableGeometry();
        const int target=qMin(available.width(),qMax(width(),qRound(twips/15.0)));
        if(popup && popup!=window() && popup->windowType()==Qt::Popup && target>0)popup->setFixedWidth(target);
        QComboBox::showPopup();
        popup=view()->window();
        if(popup && popup!=window() && popup->windowType()==Qt::Popup && target>0) {
            popup->setFixedWidth(target);
            popup->move(qBound(available.left(),popup->x(),available.right()-popup->width()+1),popup->y());
        }
    }
    bool acceptsRepeatedPopup(const QPoint& point) const {
        QStyleOptionComboBox option;initStyleOption(&option);
        return style()->subControlRect(QStyle::CC_ComboBox,&option,QStyle::SC_ComboBoxArrow,this).contains(point);
    }
    bool reselectedPopupRow(int row) {
        const bool same=row>=0 && row==popupRow_;
        popupRow_=-1;
        return same;
    }
protected:
    void wheelEvent(QWheelEvent* event) override {
        if (property("la_access_input_readonly").toBool()) { event->accept(); return; }
        QComboBox::wheelEvent(event);
    }
    void keyPressEvent(QKeyEvent* event) override {
        if (property("la_access_input_readonly").toBool() && (event->key()==Qt::Key_Up || event->key()==Qt::Key_Down || event->key()==Qt::Key_PageUp || event->key()==Qt::Key_PageDown)) { event->accept(); return; }
        QComboBox::keyPressEvent(event);
    }
private:
    int popupRow_=-1;
};
template<class Button> class AccessMouseButton : public Button {
public:
    using Button::Button;
    NativeMouseHandler mouse;
protected:
    void nextCheckState() override { if (!this->property("la_access_input_readonly").toBool()) Button::nextCheckState(); }
    void keyPressEvent(QKeyEvent* event) override {
        // Qt's exclusive radio-button arrow handling can select another
        // button without going through this button's nextCheckState.
        if(this->isCheckable() && this->property("la_access_input_readonly").toBool() &&
           (event->key()==Qt::Key_Left || event->key()==Qt::Key_Right || event->key()==Qt::Key_Up || event->key()==Qt::Key_Down)) {
            event->accept();return;
        }
        Button::keyPressEvent(event);
    }
    void mousePressEvent(QMouseEvent* event) override {
        const QPointer<Button> alive(this); const auto callback=mouse; const bool doublePress=doublePress_;
        Button::mousePressEvent(event);
        if(alive && !doublePress && callback && !callback(event,NativeMousePhase::Down) && alive) this->setDown(false);
    }
    void mouseReleaseEvent(QMouseEvent* event) override {
        const QPointer<Button> alive(this); const auto callback=mouse;
        if(callback && !callback(event,NativeMousePhase::Up)) { if(alive) this->setDown(false); return; }
        if(alive) Button::mouseReleaseEvent(event);
    }
    void mouseDoubleClickEvent(QMouseEvent* event) override {
        const QPointer<Button> alive(this);
        doublePress_=true; Button::mouseDoubleClickEvent(event);
        if(alive) doublePress_=false;
    }
    void mouseMoveEvent(QMouseEvent* event) override {
        const QPointer<Button> alive(this);
        const auto callback=this->hasMouseTracking() ? mouse : NativeMouseHandler{};
        Button::mouseMoveEvent(event);
        if(alive && callback) (void)callback(event,NativeMousePhase::Move);
    }
private:
    bool doublePress_{};
};
class AccessPushButton final:public AccessMouseButton<QPushButton> {
public:
    using AccessMouseButton<QPushButton>::AccessMouseButton;
};
class AccessCheckBox final:public AccessMouseButton<QCheckBox> {
public:
    using AccessMouseButton<QCheckBox>::AccessMouseButton;
    bool acceptsRepeatedClick(const QPoint& point) const {return hitButton(point);}
};
class AccessRadioButton final:public AccessMouseButton<QRadioButton> {
public:
    using AccessMouseButton<QRadioButton>::AccessMouseButton;
};
class AccessMessageBox final : public QMessageBox {
public:
    AccessMessageBox(QWidget* owner,bool dismissible) : QMessageBox(owner),dismissible_(dismissible) {}
protected:
    void keyPressEvent(QKeyEvent* event) override {
        if (event->key()==Qt::Key_Escape && !dismissible_) { event->accept(); return; }
        QMessageBox::keyPressEvent(event);
    }
    void closeEvent(QCloseEvent* event) override {
        if (!dismissible_) { event->ignore(); return; }
        QMessageBox::closeEvent(event);
    }
private:
    bool dismissible_{};
};
int nativeMessageBox(QWidget* owner,std::string_view prompt,int style,const std::optional<std::string>& title) {
    constexpr int allowed=0x0f|0xf0|0x300|0x1000|0x4000|0x10000|0x80000|0x100000;
    const int kind=style&15,icon=style&0xf0,defaultIndex=(style>>8)&3;
    if (style<0 || (style&~allowed)!=0 || kind>5 || (icon!=0 && icon!=16 && icon!=32 && icon!=48 && icon!=64))
        throw linaccess::VbaRuntimeError(5,"Invalid MsgBox style");
    if ((style&0x1000)!=0 || (style&0x4000)!=0) throw linaccess::VbaRuntimeError(3251,"Windows system-modal/Help MsgBox is unsupported");
    const QVector<QVector<QMessageBox::StandardButton>> groups{{QMessageBox::Ok},{QMessageBox::Ok,QMessageBox::Cancel},
        {QMessageBox::Abort,QMessageBox::Retry,QMessageBox::Ignore},{QMessageBox::Yes,QMessageBox::No,QMessageBox::Cancel},
        {QMessageBox::Yes,QMessageBox::No},{QMessageBox::Retry,QMessageBox::Cancel}};
    const auto choices=groups[kind];
    if (defaultIndex>=choices.size()) throw linaccess::VbaRuntimeError(5,"MsgBox default button unavailable");
    const bool dismissible=kind==0 || choices.contains(QMessageBox::Cancel);
    AccessMessageBox box(owner,dismissible);
    box.setWindowModality(Qt::ApplicationModal);
    box.setTextFormat(Qt::PlainText);
    box.setText(QString::fromUtf8(prompt.data(),prompt.size()));
    box.setWindowTitle(title ? QString::fromStdString(*title) : QStringLiteral("LinAccess"));
    box.setIcon(icon==16 ? QMessageBox::Critical : icon==32 ? QMessageBox::Question : icon==48 ? QMessageBox::Warning : icon==64 ? QMessageBox::Information : QMessageBox::NoIcon);
    for (const auto choice : choices) box.addButton(choice);
    box.setDefaultButton(choices[defaultIndex]);
    if (!dismissible) box.setWindowFlag(Qt::WindowCloseButtonHint,false);
    else box.setEscapeButton(kind==0 ? QMessageBox::Ok : QMessageBox::Cancel);
    if ((style&0x100000)!=0) box.setLayoutDirection(Qt::RightToLeft);
    if ((style&0x80000)!=0)
        if (auto* label=box.findChild<QLabel*>("qt_msgbox_label")) label->setAlignment(Qt::AlignRight|Qt::AlignVCenter);
    if ((style&0x10000)!=0) QTimer::singleShot(0,&box,[&box] { box.raise(); box.activateWindow(); });
    const auto result=box.exec();
    auto selected=box.standardButton(box.clickedButton());
    if (selected==QMessageBox::NoButton) {
        for (const auto choice : choices) if (result==choice) selected=choice;
        // Existing OK-only callers may close the dialog through QDialog::accept.
        if (kind==0 && result==QDialog::Accepted) selected=QMessageBox::Ok;
        else if (result==QDialog::Rejected && choices.contains(QMessageBox::Cancel)) selected=QMessageBox::Cancel;
    }
    switch (selected) {
    case QMessageBox::Ok: return 1;
    case QMessageBox::Cancel: return 2;
    case QMessageBox::Abort: return 3;
    case QMessageBox::Retry: return 4;
    case QMessageBox::Ignore: return 5;
    case QMessageBox::Yes: return 6;
    case QMessageBox::No: return 7;
    default: throw linaccess::VbaRuntimeError(5,"MsgBox closed without a supported button");
    }
}
QString sqlIdentifier(QString text) {
    text.replace('"', "\"\"");
    return '"' + text + '"';
}
int pixels(int twips) {
    // 96dpi * twips/1440; do not let a control become unclickably small.
    return qMax(1, qRound(twips / 15.0));
}
bool eventProcedure(const QString& value) {
    return value.compare("[Event Procedure]",Qt::CaseInsensitive) == 0;
}
QString eventName(QString name) {
    name.replace(QRegularExpression("[^\\p{L}\\p{N}_]"),"_"); return name;
}
bool failed(const linaccess::VbaExecutionResult& result) {
    return result.status == linaccess::VbaExecutionStatus::Error || result.status == linaccess::VbaExecutionStatus::Unsupported;
}
int columnIndex(QString source,const QStringList& columns);
QJsonObject nativeFormLayoutSnapshot(const linaccess::AccessFormLayout& layout,const QJsonObject& definition,bool verifyBinding=true) {
    QStringList names;QJsonObject columns;
    for(const auto& value:definition.value("fields").toArray()) {
        const auto name=value.toString();names.append(name);
        const linaccess::AccessVisualControl* found=nullptr;
        for(const auto& field:layout.controls)if(field.name==name) {
            if(found)throw linaccess::VbaRuntimeError(3251,"Ambiguous native form layout column");
            found=&field;
        }
        if(!found||found->type!="TextBox"||(verifyBinding&&found->controlSource!=name))
            throw linaccess::VbaRuntimeError(3251,"Unproven native form layout column");
        columns.insert(name,QJsonObject{{"order",found->datasheetColumnOrder.value_or(0)},
            {"width",found->datasheetColumnWidth.value_or(-1)},{"hidden",found->datasheetColumnHidden.value_or(false)}});
    }
    return linaccess::checkedNativeFormDatasheetLayout(QJsonObject{{"version",1},
        {"row_height",layout.datasheetRowHeight.value_or(-1)},{"columns",columns}},names);
}
// Only these form-level callbacks have an established datasheet filter
// lifecycle. Other bound form/control events still require their own view
// proof; in particular this must not widen arbitrary query projections.
bool datasheetFilterEventBindings(const linaccess::AccessFormLayout& layout) {
    for(auto it=layout.events.cbegin();it!=layout.events.cend();++it) {
        if(it.value().trimmed().isEmpty())continue;
        if(!QStringList{"oncurrent","onfilter","onapplyfilter"}.contains(it.key().toCaseFolded())||!eventProcedure(it.value()))return false;
    }
    return true;
}
// Use one checked projection for both the renderer and complete query
// membership. A form that does not qualify keeps the original row cap.
std::optional<QVector<FormDatasheetModel::Column>> formDatasheetColumns(
    const linaccess::AccessFormLayout& layout,const QStringList& dataColumns,
    const QMap<QString,QString>& dataTypes,const QVector<QString>& dataColumnTypes,bool hasSubforms,bool totalsSource,bool editableExisting=false,const QSet<QString>& generatedFields={},bool allowNaturalOrder=false,int effectiveView=-1,bool directFilterEvents=false,
    const QMap<QString,QPair<int,int>>& decimalShapes={}) {
    // Access Snapshot is inherently read-only, even when the form's
    // individual Allow* properties remain True. Do not equate lack of a
    // native writable-query adapter with an Access Snapshot.
    const bool readOnly=totalsSource||layout.recordsetType==2||(!layout.allowEdits&&!layout.allowAdditions&&!layout.allowDeletions);
    if(layout.kind!=linaccess::AccessDocumentKind::Form||(effectiveView<0?layout.defaultView:effectiveView)!=2||(!readOnly&&!editableExisting)||
       layout.dataEntry||layout.timerInterval>0||(!layout.events.isEmpty()&&(!directFilterEvents||!datasheetFilterEventBindings(layout)))||hasSubforms||
       (layout.datasheetGridlinesBehavior&&*layout.datasheetGridlinesBehavior!=0&&*layout.datasheetGridlinesBehavior!=3)) return {};
    struct Ordered {int order,index;bool hidden;FormDatasheetModel::Column column;};
    QVector<Ordered> ordered;QSet<int> explicitPositions,fieldIndices;
    for(int i=0;i<layout.controls.size();++i) {
        const auto& c=layout.controls[i];
        if(c.type=="Label")continue;
        // Only the native designer's standard bound-record navigation
        // buttons are outside the field columns of its datasheet. Retain
        // their actual Form View definitions and do not suppress custom
        // imported controls or authored auxiliary buttons.
        if(layout.nativeAuthoredDatasheet&&c.type=="CommandButton"&&c.controlSource.isEmpty()&&
           (c.eventProcPrefix=="btnNeu"||c.eventProcPrefix=="btnSpeichern")&&
           c.onMouseDown.isEmpty()&&c.onMouseMove.isEmpty()&&c.onMouseUp.isEmpty())continue;
        const bool hidden=c.datasheetColumnHidden.value_or(false)||c.datasheetColumnWidth.value_or(-1)==0;
        const bool checkBox=c.type=="CheckBox",hiddenCheckBox=checkBox&&hidden,combo=c.type=="ComboBox";
        if((c.type!="TextBox"&&!checkBox&&!combo)||c.section!="Section"||c.optionGroupIndex>=0||c.tabPageIndex>=0||c.controlSource.trimmed().isEmpty()||
           c.controlSource.startsWith('=')||!c.onClick.isEmpty()||!c.onDblClick.isEmpty()||(!c.onChange.isEmpty()&&(c.type!="TextBox"||!c.locked))||!c.onUndo.isEmpty()||
           !c.onDirty.isEmpty()||!c.onGotFocus.isEmpty()||!c.onLostFocus.isEmpty()||!c.onExit.isEmpty()||!c.onEnter.isEmpty()||
           !c.beforeUpdate.isEmpty()||!c.afterUpdate.isEmpty()||!c.onKeyDown.isEmpty()||!c.onKeyPress.isEmpty()||!c.onKeyUp.isEmpty()||
           !c.onMouseDown.isEmpty()||!c.onMouseMove.isEmpty()||!c.onMouseUp.isEmpty()||!c.onNotInList.isEmpty()) return {};
        const int field=columnIndex(c.controlSource,dataColumns);
        if(field<0||fieldIndices.contains(field)) return {};fieldIndices.insert(field);
        // The query engine keeps ordinary proven display types separately
        // from its exact numeric/DAO transport map. Use that per-position
        // evidence for Text/CHAR fields, never infer from a cell's contents.
        const auto type=dataTypes.value(dataColumns[field].toCaseFolded(),dataColumnTypes.value(field));
        int matches=0;for(const auto& name:dataColumns)matches+=name.compare(dataColumns[field],Qt::CaseInsensitive)==0;
        if(matches!=1)return {};
        const int order=c.datasheetColumnOrder.value_or(0),width=c.datasheetColumnWidth.value_or(-1);
        if(order>0&&explicitPositions.contains(order))return {};if(order>0)explicitPositions.insert(order);
        if(hiddenCheckBox&&!type.contains("BOOL",Qt::CaseInsensitive)&&!type.contains("INT",Qt::CaseInsensitive))return {};
        if(checkBox&&!hidden&&(!QStringList{"BOOLEAN","INTEGER","INT","INTEGER1","INTEGER2","INTEGER4"}.contains(type.toUpper())||
                               !c.format.isEmpty()))return {};
        if(combo&&(c.boundColumn<=0||c.columnCount<=0||c.boundColumn>c.columnCount||(!hidden&&!c.format.isEmpty())))return {};
        if(!hidden&&(!c.enabled||!c.inputMask.isEmpty()||c.textAlign==4||width==-2||
                     (type.isEmpty()&&(!c.locked||c.format.isEmpty())))) return {};
        bool editable=false;
        if(editableExisting&&(layout.allowEdits||layout.allowAdditions)) {
            if(!c.onChange.isEmpty())return {};
            const bool protectedField=generatedFields.contains(dataColumns[field].toCaseFolded());
            // No silent lock of a normally writable column: unsupported
            // visible editors continue to use the established Form View.
            if(!hidden&&!c.locked&&!protectedField) {
                const auto storage=type.toUpper();
                const bool plainText=c.format.isEmpty()&&(storage=="TEXT"||storage.startsWith("VARCHAR")||storage.startsWith("CHAR")||storage=="CLOB");
                const bool generalDate=(storage=="DATETIME"||storage=="DATE")&&(c.format.isEmpty()||c.format.compare("General Date",Qt::CaseInsensitive)==0);
                const auto format=c.format.toCaseFolded();
                const bool standardNumeric=datasheetTypedNumeric(storage)&&(storage!="DECIMAL_EXACT"||decimalShapes.contains(dataColumns[field].toCaseFolded()))&&
                    (format.isEmpty()||format=="general number"||format=="fixed"||format=="standard"||format=="currency");
                if(checkBox) {
                    if(!QStringList{"BOOLEAN","INTEGER2","INTEGER4"}.contains(storage))return {};
                } else if(combo) {
                    if(!linaccess::nativeEditableContinuousComboShape(c,storage))return {};
                } else if(c.type!="TextBox"||!c.inputMask.isEmpty()||(!plainText&&!generalDate&&!standardNumeric))return {};
                editable=true;
            }
        }
        QString caption=dataColumns[field];int labels=0;
        for(const auto& label:layout.controls)if(label.type=="Label"&&label.attachedControlIndex==i&&!label.caption.isEmpty()) {
            caption=label.caption;++labels;
        }
        // A native generated normal form retains its separate label and
        // original control order. The generator records the exact label
        // identity so the datasheet uses the same authored caption.
        if(layout.nativeAuthoredDatasheet&&!c.nativeDatasheetLabel.isEmpty()) {
            if(labels)return {};
            for(const auto& label:layout.controls)if(label.type=="Label"&&label.attachedControlIndex<0&&label.section==c.section&&label.name.compare(c.nativeDatasheetLabel,Qt::CaseInsensitive)==0) {
                if(!label.caption.isEmpty())caption=label.caption;
                ++labels;
            }
            if(labels!=1)return {};
        }
        if(labels>1)return {};
        FormDatasheetModel::Column projected{field,c.name,caption,type,c.format,c.decimalPlaces,width,c.textAlign,editable,std::nullopt,checkBox,c.tripleState,combo};
        if(editable&&type=="DECIMAL_EXACT")projected.decimalShape=decimalShapes.value(dataColumns[field].toCaseFolded());
        ordered.append({order,i,hidden,std::move(projected)});
    }
    // Access documents positive saved positions and uses zero for fields
    // to the right of them. Only accept a complete explicit prefix and
    // at most one visible unpositioned column; do not invent mixed order.
    for(int i=1;i<=explicitPositions.size();++i)if(!explicitPositions.contains(i))return {};
    int unpositionedVisible=0;for(const auto& item:ordered)unpositionedVisible+=!item.hidden&&item.order==0;
    if(unpositionedVisible>1) {
        // Native authored additional controls retain their explicit design
        // order after the generated prefix. Only accept that tail when
        // it independently agrees with the complete visible source order.
        // Imported forms keep the original closed natural-order proof.
        const bool authoredTail=layout.nativeAuthoredDatasheet;
        if((!allowNaturalOrder&&!authoredTail)||(!explicitPositions.isEmpty()&&!authoredTail)||ordered.size()!=dataColumns.size())return {};
        for(int i=0;i<ordered.size();++i)if(ordered[i].hidden||ordered[i].column.field!=i)return {};
    }
    std::stable_sort(ordered.begin(),ordered.end(),[](const auto& a,const auto& b){
        return (a.order?a.order:std::numeric_limits<int>::max())<(b.order?b.order:std::numeric_limits<int>::max());
    });
    QVector<FormDatasheetModel::Column> columns;
    for(const auto& item:ordered)if(!item.hidden)columns.append(item.column);
    if(columns.isEmpty())return {};
    return columns;
}
// A flat saved datasheet over an unfiltered one-table partial projection
// has a real writable source, not a joined or computed result. Keep this
// proof separate from native authoring's complete projection/DAO contract.
bool partialDatasheetProjection(QSqlDatabase db,const linaccess::NativeFormQueryWriteProof& proof) {
    if(proof.completeUnaliased||proof.parameterized||!proof.predicate.isEmpty()||!proof.ordering.isEmpty()||
       proof.physicalFields!=proof.visibleFields||proof.physicalFields.isEmpty()||
       !linaccess::nativeFormWritableTable(db,proof.table))return false;
    const auto physical=db.record(proof.table);
    if(proof.physicalFields.size()>=physical.count())return false;
    // Insertion may omit only ordinary nullable physical columns. Do not
    // manufacture unavailable Required values or hidden/generated fields.
    const auto quotedTable='"'+QString(proof.table).replace('"',"\"\"")+'"';
    QSqlQuery q(db);
    if(!q.exec("PRAGMA main.table_xinfo("+quotedTable+")"))return false;
    int seen=0;
    while(q.next()) {
        ++seen;
        const auto field=q.value(1).toString();
        if(!proof.physicalFields.contains(field,Qt::CaseInsensitive)&&
           (q.value(3).toBool()||q.value(5).toInt()!=0||q.value(6).toInt()!=0))return false;
    }
    if(q.lastError().isValid()||seen!=physical.count())return false;
    q.finish();
    // The form buffer is keyed by a physical row identity, not merely a
    // displayed primary key. Do not select this lane on WITHOUT ROWID
    // tables or when every rowid alias is obscured by a real column.
    bool rowIdentity=false;
    for(const auto* name:{"rowid","_rowid_","oid"}) {
        bool shadowed=false;
        for(int i=0;i<physical.count();++i)shadowed|=physical.fieldName(i).compare(name,Qt::CaseInsensitive)==0;
        if(!shadowed&&q.prepare("SELECT "+quotedTable+".\""+QString(name)+"\" FROM main."+quotedTable+" LIMIT 0")){rowIdentity=true;break;}
    }
    if(!rowIdentity)return false;
    q.finish();
    // Existing native mutation paths require a complete bounded rowset.
    // Avoid turning a large previously readable source into a partially
    // loaded editable grid.
    if(!q.exec("SELECT count(*) FROM (SELECT 1 FROM main."+quotedTable+" LIMIT 10001)")||!q.next())return false;
    return q.value(0).toLongLong()<=10000;
}
// Match the existing control-value display boundary for computed
// numeric results whose compiler type is not known. No integer/tick,
// string, binary or nonfinite value can establish this display lane.
QMap<QString,QPair<int,int>> formDatasheetDecimalShapes(QSqlDatabase db,const QString& table,
        const QMap<QString,QString>& types,bool editable,const QStringList& visibleFields={},const QStringList& physicalFields={}) {
    if(!editable||table.isEmpty()||!types.values().contains("DECIMAL_EXACT"))return {};
    try {
        const auto shapes=linaccess::nativeTableDecimalTypes(db,table);
        if(visibleFields.isEmpty()&&physicalFields.isEmpty())return shapes;
        if(visibleFields.size()!=physicalFields.size())return {};
        // An explicitly authored query form already retains an independently
        // proved physical target projection. Carry only its exact field
        // shape across the alias, never infer from a caption or row value.
        QMap<QString,QPair<int,int>> result;QSet<QString> seenVisible,seenPhysical;
        for(int i=0;i<visibleFields.size();++i) {
            const auto visible=visibleFields[i].toCaseFolded(),physical=physicalFields[i].toCaseFolded();
            if(seenVisible.contains(visible)||seenPhysical.contains(physical))return {};
            seenVisible.insert(visible);seenPhysical.insert(physical);
            if(types.value(visible)!="DECIMAL_EXACT")continue;
            const auto shape=shapes.constFind(physical);
            if(shape==shapes.cend())return {};
            result.insert(visible,*shape);
        }
        return result;
    } catch(const std::exception&){return {};}
}
bool formDatasheetValuesSupported(const QVector<FormDatasheetModel::Column>& columns,const QVector<QVariantList>& rows) {
    for(const auto& column:columns) {
        if(column.checkbox)for(const auto& row:rows) {
            const auto v=row.value(column.field);if(v.isNull())continue;
            const auto t=v.metaType().id();
            if(t!=QMetaType::Int&&t!=QMetaType::LongLong&&t!=QMetaType::UInt&&t!=QMetaType::Bool)return false;
            const auto value=v.toLongLong();if(value!=-1&&value!=0&&value!=1)return false;
        }
        if(column.type.isEmpty())for(const auto& row:rows) {
            const auto v=row.value(column.field);
            if(!v.isNull()&&(v.metaType().id()!=QMetaType::Double||!std::isfinite(v.toDouble())))return false;
        }
        if(column.editable&&datasheetTypedNumeric(column.type))for(const auto& row:rows) {
            const auto v=row.value(column.field);
            if(v.isNull())continue;
            // Do not infer the physical Jet type from arbitrary observed
            // strings, doubles or out-of-range values in the stored rows.
            const auto storage=v.metaType().id();
            if(column.type=="DECIMAL_EXACT") {
                if(!column.decimalShape||storage!=QMetaType::QByteArray)return false;
            } else if(column.type=="CURRENCY_REAL"||datasheetFloatingNumeric(column.type)) {
                if(storage!=QMetaType::Double)return false;
            } else if(storage!=QMetaType::LongLong&&storage!=QMetaType::Int)return false;
            try {
                const auto value=linaccess::qtFieldValue(v,column.type);
                if(column.decimalShape&&linaccess::sqlDecimalFieldValue(value,column.decimalShape->first,column.decimalShape->second)!=v)return false;
                if(datasheetFloatingNumeric(column.type)&&(value.number!=v.toDouble()||(value.number==0&&std::signbit(v.toDouble()))))return false;
            }catch(const std::exception&){return false;}
        }
    }
    return true;
}
// The same closed physical lookup proof used for report captions also
// bounds this first read-only continuous ComboBox lane. Compare the
// existing loaded control's typed row model to the proof; do not make a
// separate conversion from raw IDs to arbitrary display text.
linaccess::NativeReportLookup continuousComboProof(QSqlDatabase db,const linaccess::AccessVisualControl& control,
        const QStringList& dataColumns,const QMap<QString,QString>& dataTypes,const QVector<QString>& columnTypes,
        const QVector<QVariantList>& rows) {
    QVector<QString> types;for(int i=0;i<dataColumns.size();++i)
        types.append(dataTypes.value(dataColumns[i].toCaseFolded(),columnTypes.value(i)));
    return linaccess::nativeContinuousComboLookup(db,control,dataColumns,types,rows);
}
std::optional<QHash<QString,QString>> continuousComboCaptions(const QComboBox& combo,const linaccess::NativeReportLookup& proof) {
    if(!combo.property("la_rows_loaded").toBool()||combo.property("la_rows_error").toInt()||combo.count()>10000)return {};
    QHash<QString,QString> result;
    for(int row=0;row<combo.count();++row) {
        const auto bound=combo.itemData(row,Qt::UserRole);if(bound.isNull())continue;
        const auto key=linaccess::nativeReportLookupKey(bound);
        if(!key||result.contains(*key)||!proof.captions.contains(*key))return {};
        const auto text=combo.itemText(row);
        if(text!=proof.captions.value(*key).text)return {};
        result.insert(*key,text);
    }
    if(result.size()!=proof.captions.size())return {};
    return result;
}
QMap<QString,linaccess::NativeReportLookup> datasheetComboProofs(QSqlDatabase db,const linaccess::AccessFormLayout& layout,
        const QVector<FormDatasheetModel::Column>& columns,const QStringList& dataColumns,const QMap<QString,QString>& dataTypes,
        const QVector<QString>& columnTypes,const QVector<QVariantList>& rows) {
    QMap<QString,linaccess::NativeReportLookup> proofs;
    for(const auto& column:columns)if(column.lookup) {
        const auto control=std::find_if(layout.controls.cbegin(),layout.controls.cend(),[&](const auto& c){return c.name==column.name;});
        if(control==layout.controls.cend()||!db.isOpen())throw linaccess::VbaRuntimeError(3251,"Datasheet lookup unavailable");
        auto proof=continuousComboProof(db,*control,dataColumns,dataTypes,columnTypes,rows);
        if(proof.recordColumn!=column.field)throw linaccess::VbaRuntimeError(3251,"Datasheet lookup binding unavailable");
        proofs.insert(column.name,std::move(proof));
    }
    return proofs;
}
std::optional<ContinuousFormPresentation> continuousFormPresentation(
        const linaccess::AccessFormLayout& layout,const QStringList& dataColumns,const QMap<QString,QString>& dataTypes,
        const QVector<QString>& columnTypes,const QVector<QVariantList>& rows,const QMap<QString,QPointer<QWidget>>& widgets,
        const std::function<QColor(qint32)>& resolve,bool editableProof=false,const QSet<QString>& protectedFields={},QSqlDatabase database={},
        const QMap<QString,QPair<int,int>>& decimalShapes={}) {
    // Flat read-only presentation or a proven existing physical-table
    // record with actual TextBox widgets. No calculated/write aliases.
    // Access 11 disables Delete Record for existing rows if AllowEdits
    // is false, independently of the saved AllowDeletions flag.
    const bool readOnly=layout.recordsetType==2||(!layout.allowEdits&&!layout.allowAdditions);
    if(layout.kind!=linaccess::AccessDocumentKind::Form||layout.defaultView!=1||(!readOnly&&!editableProof)||
       (layout.dataEntry&&layout.allowAdditions&&!editableProof)||layout.popup||layout.modal||layout.timerInterval>0||!layout.events.isEmpty()||layout.recordSource.trimmed().isEmpty()||
       rows.size()>10000||layout.width<=0||layout.width>30000)return {};
    const int detail=layout.sectionHeights.value("Section",0);
    if(detail<=0||detail>30000||!layout.sectionVisible.value("Section",true)||layout.sectionDisplayWhen.value("Section")==1)return {};
    for(auto it=layout.sectionHeights.constBegin();it!=layout.sectionHeights.constEnd();++it)
        if(it.value()>0&&(it.value()>30000||(it.key()!="Section"&&it.key()!="FormHeader"&&it.key()!="FormFooter")))return {};
    ContinuousFormPresentation result;
    result.editable=!readOnly&&editableProof;
    result.markerWidth=layout.recordSelectors?20:0;
    result.rowSize={pixels(layout.width)+result.markerWidth,pixels(detail)};
    result.background=layout.sectionBackColors.contains("Section")?resolve(layout.sectionBackColors.value("Section")):QApplication::palette().color(QPalette::Window);
    result.dividingLines=layout.dividingLines;
    const auto staticBand=[&](const QString& name,ContinuousStaticBand& band) {
        const int height=layout.sectionHeights.value(name,0);
        if(height>0&&layout.sectionVisible.value(name,true)&&layout.sectionDisplayWhen.value(name)!=1)band.height=pixels(height);
        band.background=layout.sectionBackColors.contains(name)?resolve(layout.sectionBackColors.value(name)):QApplication::palette().color(QPalette::Window);
    };
    staticBand("FormHeader",result.header);staticBand("FormFooter",result.footer);
    QSet<int> fields;
    for(const auto& control:layout.controls) {
        if(control.type!="Label"&&control.type!="TextBox"&&control.type!="CheckBox"&&control.type!="ComboBox")return {};
        const bool detailControl=control.section=="Section";
        auto* band=control.section=="FormHeader"?&result.header:control.section=="FormFooter"?&result.footer:nullptr;
        if((!detailControl&&(!band||control.type!="Label"))||control.optionGroupIndex>=0||control.tabPageIndex>=0||!control.onClick.isEmpty()||!control.onDblClick.isEmpty()||
           !control.onChange.isEmpty()||!control.onUndo.isEmpty()||!control.onDirty.isEmpty()||!control.onGotFocus.isEmpty()||!control.onLostFocus.isEmpty()||
           !control.onExit.isEmpty()||!control.onEnter.isEmpty()||!control.beforeUpdate.isEmpty()||!control.afterUpdate.isEmpty()||
           !control.onKeyDown.isEmpty()||!control.onKeyPress.isEmpty()||!control.onKeyUp.isEmpty()||!control.onMouseDown.isEmpty()||
           !control.onMouseMove.isEmpty()||!control.onMouseUp.isEmpty()||!control.inputMask.isEmpty())return {};
        if(!control.visible||control.displayWhen==1||(band&&band->height==0))continue;
        const int sectionTop=layout.sectionOffsets.value(control.section,0);
        const int sectionHeight=layout.sectionHeights.value(control.section,0);
        if(!control.enabled||control.left<0||control.top<sectionTop||control.width<180||control.height<210||
           qint64(control.left)+control.width>layout.width||qint64(control.top)-sectionTop+control.height>sectionHeight)return {};
        const auto* widget=widgets.value(control.name.toCaseFolded()).data();if(!widget)return {};
        ContinuousFormPart part;part.rectangle=QRect(qRound(control.left/15.0),qRound((control.top-sectionTop)/15.0),pixels(control.width),pixels(control.height));
        part.font=widget->font();part.fill=control.backStyle!=0;part.caption=control.caption;
        const auto horizontal=control.textAlign==2?Qt::AlignHCenter:control.textAlign==3?Qt::AlignRight:Qt::AlignLeft;
        part.alignment=horizontal|Qt::AlignVCenter;
        if(control.type=="Label") {
            if(!control.controlSource.trimmed().isEmpty())return {};
            // Caption is a live runtime property; the hidden original
            // control is the same label whose text VBA reads and writes.
            const auto* label=qobject_cast<const QLabel*>(widget);if(!label)return {};
            part.caption=label->text();
            part.foreground=control.foreColor?resolve(*control.foreColor):widget->palette().color(QPalette::WindowText);
            part.background=control.backColor?resolve(*control.backColor):widget->palette().color(QPalette::Window);
        } else {
            if(control.controlSource.trimmed().isEmpty()||control.controlSource.startsWith('=')||control.textAlign==4)return {};
            const int field=columnIndex(control.controlSource,dataColumns);
            if(field<0||fields.contains(field))return {};
            int matches=0;for(const auto& name:dataColumns)matches+=name.compare(dataColumns[field],Qt::CaseInsensitive)==0;
            if(matches!=1)return {};fields.insert(field);
            const auto type=dataTypes.value(dataColumns[field].toCaseFolded(),columnTypes.value(field));
            if(type.isEmpty()||type.contains("BLOB",Qt::CaseInsensitive)||type.contains("BINARY",Qt::CaseInsensitive)||type.contains("OBJECT",Qt::CaseInsensitive))return {};
            if(control.type=="CheckBox") {
                // In this browsing lane use the real typed recordset, not
                // the formatted display string or the currently selected box.
                const auto* box=qobject_cast<const QCheckBox*>(widget);
                const auto storage=type.toUpper();
                if(!box||!QStringList{"BOOLEAN","INTEGER","INT","INTEGER1","INTEGER2","INTEGER4"}.contains(storage))return {};
                if(result.editable&&!control.locked&&!protectedFields.contains(dataColumns[field].toCaseFolded())&&
                   !QStringList{"BOOLEAN","INTEGER2","INTEGER4"}.contains(storage))return {};
                for(const auto& row:rows) {
                    const auto value=row.value(field);if(value.isNull())continue;
                    bool valid=false;const auto state=value.toLongLong(&valid);
                    if(!valid||(state!=-1&&state!=0&&state!=1))return {};
                }
                part.checkbox=true;part.tripleState=control.tripleState;part.caption=box->text();
            }
            std::optional<QHash<QString,QString>> lookupCaptions;
            bool lookupNumeric=false;
            if(control.type=="ComboBox") {
                if(!database.isOpen()||(result.editable&&!linaccess::nativeEditableContinuousComboShape(control,type.toUpper())))return {};
                const auto* combo=qobject_cast<const QComboBox*>(widget);if(!combo)return {};
                const auto proof=continuousComboProof(database,control,dataColumns,dataTypes,columnTypes,rows);
                if(proof.recordColumn!=field)return {};
                lookupCaptions=continuousComboCaptions(*combo,proof);if(!lookupCaptions)return {};part.combo=true;
                for(auto it=proof.captions.cbegin();it!=proof.captions.cend();++it)lookupNumeric|=it->numeric;
            }
            if(result.editable) {
                if(!part.checkbox&&!part.combo&&!qobject_cast<const QLineEdit*>(widget))return {};
                // Writable fields use the same checked typed TextBox
                // conversion as the established datasheet lane. Locked
                // and generated controls retain their native widgets.
                const bool writable=!control.locked&&!protectedFields.contains(dataColumns[field].toCaseFolded());
                const auto shape=decimalShapes.constFind(dataColumns[field].toCaseFolded());
                if(writable&&!part.checkbox&&!part.combo&&!linaccess::nativeContinuousWritableField(type,control.format,shape!=decimalShapes.cend()))return {};
                if(writable&&!part.checkbox&&!part.combo&&(type=="CURRENCY_REAL"||type=="DECIMAL_EXACT"||datasheetFloatingNumeric(type))) {
                    // Passive rows are display projections, not editors.
                    // Independently verify the newly writable raw storage
                    // without changing the model's readonly presentation flags.
                    FormDatasheetModel::Column checked;checked.field=field;checked.type=type;checked.editable=true;
                    if(type=="DECIMAL_EXACT"){if(shape==decimalShapes.cend())return {};checked.decimalShape=*shape;}
                    if(!formDatasheetValuesSupported({checked},rows))return {};
                }
                part.controlName=control.name;
            }
            part.column=result.columns.size();part.foreground=control.foreColor?resolve(*control.foreColor):widget->palette().color(QPalette::Text);
            part.background=control.backColor?resolve(*control.backColor):widget->palette().color(QPalette::Base);
            result.columns.append({field,control.name,dataColumns[field],type,part.checkbox?QString{}:control.format,control.decimalPlaces,-1,control.textAlign,false,lookupCaptions});
            if(control.textAlign==0) {
                const auto t=type.toUpper();
                if(lookupCaptions?lookupNumeric:(t.contains("INT")||t.contains("REAL")||t.contains("FLOA")||t.contains("DOUB")||t.contains("NUM")||t.contains("DEC")||t.contains("DATE")||t.contains("CURRENCY")))
                    part.alignment=Qt::AlignRight|Qt::AlignVCenter;
            }
        }
        if(band)band->parts.append(std::move(part));else result.parts.append(std::move(part));
    }
    if(result.columns.isEmpty()||!formDatasheetValuesSupported(result.columns,rows))return {};
    return result;
}
// Keep the Jet source in the plan so field types and dependencies survive
// requery. This also handles names containing spaces or a closing bracket.
linaccess::AccessQueryPlan controlSourcePlan(QSqlDatabase db,const QString& source) {
    if(linaccess::installAccessQueryViews(db)<0)
        throw linaccess::VbaRuntimeError(3251,"Control source query views are busy");
    if(db.tables().contains(source,Qt::CaseInsensitive) || db.tables(QSql::Views).contains(source,Qt::CaseInsensitive)) {
        auto name=source;
        name.replace(']',"]]");
        return linaccess::compileAccessQuery("SELECT * FROM ["+name+"]");
    }
    const auto sql=source.startsWith("SELECT",Qt::CaseInsensitive) || source.startsWith("PARAMETERS",Qt::CaseInsensitive)
        ? source : linaccess::accessQuerySource(db,source);
    return linaccess::compileAccessQuery(sql);
}


// A field Caption is presentation metadata, not a result-column identity.
// Keep explicit aliases and calculated expressions as projected; only inherit
// a caption from a proved physical main-schema field of the same name.
QStringList controlQueryHeadings(QSqlDatabase db,const linaccess::AccessQueryResult& result,int visibleColumns) {
    auto headings=result.columns;
    QMap<QString,QMap<QString,linaccess::NativeFieldDisplayProperties>> cache;
    for(int i=0;i<qMin<qsizetype>(headings.size(),visibleColumns);++i) {
        const auto origin=result.fieldOrigins.value(i);
        if(origin.first.isEmpty()||origin.second!=headings[i]||origin.first.startsWith("_la_",Qt::CaseInsensitive)||origin.first.startsWith("sqlite_",Qt::CaseInsensitive))continue;
        if(!cache.contains(origin.first)) {
            QMap<QString,linaccess::NativeFieldDisplayProperties> display;
            QSqlQuery physical(db);
            physical.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
            physical.addBindValue(origin.first);physical.addBindValue(origin.first);
            if(!physical.exec())throw linaccess::VbaRuntimeError(3251,"Control heading source verification failed");
            const bool proven=physical.next()&&physical.value(0).toString()==origin.first;
            physical.finish();
            if(proven)try {display=linaccess::nativeTableFieldDisplayProperties(db,origin.first);}
            catch(const linaccess::VbaRuntimeError& error) {
                // Optional, unproved display properties must not replace a
                // usable SQL label or invalidate otherwise readable rows.
                if(error.number!=3251&&error.number!=3265&&error.number!=3420&&error.number!=5)throw;
            }
            cache.insert(origin.first,std::move(display));
        }
        const auto caption=cache.value(origin.first).value(origin.second.toCaseFolded()).caption;
        if(caption&&!caption->isEmpty())headings[i]=*caption;
    }
    return headings;
}

std::optional<QMap<QString,QVariant>> promptDocumentParameters(QWidget* parent,const linaccess::AccessQueryPlan& plan,const std::function<void(const QMap<QString,QVariant>&)>& validate={}) {
    if(plan.parameters.size()>32) throw linaccess::VbaRuntimeError(3251,"Zu viele Dokumentparameter.");
    QDialog dialog(parent);dialog.setObjectName("native-document-parameter-dialog");dialog.setWindowTitle("Dokumentparameter");dialog.resize(560,qMin(500,150+45*static_cast<int>(plan.parameters.size())));
    auto* layout=new QVBoxLayout(&dialog);
    auto* description=new QLabel("Die Werte gelten für dieses geöffnete Dokument. NULL wird nur über die entsprechende Checkbox gewählt.",&dialog);description->setWordWrap(true);layout->addWidget(description);
    auto* scroll=new QScrollArea(&dialog);scroll->setWidgetResizable(true);auto* body=new QWidget(scroll);auto* rows=new QFormLayout(body);scroll->setWidget(body);layout->addWidget(scroll);
    struct Input {QString key,name,type;QLineEdit* text;QCheckBox* null;};QList<Input> inputs;
    const auto normalize=[](QString text,const QString& type) {
        if(type=="date" || type=="datetime") {
            static const QRegularExpression german(R"(^([0-9]{2})\.([0-9]{2})\.([0-9]{4})(?: ([0-9]{2}):([0-9]{2})(?::([0-9]{2}))?)?$)");
            const auto match=german.match(text.trimmed());
            if(match.hasMatch()) {
                const QDate date(match.captured(3).toInt(),match.captured(2).toInt(),match.captured(1).toInt());
                const QTime time(match.captured(4).toInt(),match.captured(5).toInt(),match.captured(6).toInt());
                if(date.isValid() && time.isValid())return date.toString("yyyy-MM-dd")+" "+time.toString("HH:mm:ss");
            }
        } else if(type=="boolean" || type=="yesno") {
            const auto spelling=text.trimmed().toCaseFolded();
            if(spelling=="ja")return QString("true");if(spelling=="nein")return QString("false");
        }
        return text;
    };
    for(const auto& parameter:plan.parameters) {
        auto* row=new QWidget(body);auto* line=new QHBoxLayout(row);line->setContentsMargins(0,0,0,0);
        auto* edit=new QLineEdit(row);edit->setObjectName("native-document-parameter-value");edit->setProperty("parameter_name",parameter.name);edit->setMaxLength(32768);line->addWidget(edit,1);
        auto* null=new QCheckBox("NULL",row);null->setObjectName("native-document-parameter-null");line->addWidget(null);
        QObject::connect(null,&QCheckBox::toggled,edit,&QLineEdit::setDisabled);
        auto* label=new QLabel(parameter.name+" ("+parameter.type+")",body);label->setTextFormat(Qt::PlainText);label->setWordWrap(true);label->setBuddy(edit);rows->addRow(label,row);
        QString hint;
        if(parameter.type=="date" || parameter.type=="datetime")hint="TT.MM.JJJJ [HH:MM:SS] oder JJJJ-MM-TT";
        else if(parameter.type=="boolean" || parameter.type=="yesno")hint="Ja / Nein, true / false oder 0 / -1";
        else if(parameter.type=="currency")hint="Währungsbetrag, z. B. 12.3456";
        if(!hint.isEmpty()) {edit->setPlaceholderText(hint);edit->setToolTip(hint);}
        inputs.append({parameter.name.toCaseFolded(),parameter.name,parameter.type,edit,null});
    }
    auto* status=new QLabel(&dialog);status->setObjectName("native-document-parameter-status");status->setWordWrap(true);layout->addWidget(status);
    auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);buttons->setObjectName("native-document-parameter-buttons");layout->addWidget(buttons);
    std::optional<QMap<QString,QVariant>> result;QObject::connect(buttons,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    const auto check=[&](const QMap<QString,QVariant>& values){if(validate)validate(values);else (void)linaccess::bindAccessQueryParameters(plan,values);};
    QObject::connect(buttons,&QDialogButtonBox::accepted,&dialog,[&] {
        QMap<QString,QVariant> values;for(const auto& input:inputs) values.insert(input.key,input.null->isChecked()?QVariant{}:QVariant(normalize(input.text->text().isNull()?QStringLiteral(""):input.text->text(),input.type)));
        try {check(values);result=std::move(values);dialog.accept();}
        catch(const std::exception&) {
            // Identify the first independently invalid input without
            // clearing any values or changing the explicit NULL choices.
            QMap<QString,QVariant> isolated;for(const auto& input:inputs)isolated.insert(input.key,QVariant{});
            for(const auto& input:inputs) {
                if(input.null->isChecked())continue;
                isolated[input.key]=values.value(input.key);
                try {check(isolated);}catch(const std::exception&) {
                    status->setText("Ungültiger Wert für „"+input.name+"“ ("+input.type+"). "+input.text->placeholderText());
                    input.text->setFocus();input.text->selectAll();return;
                }
                isolated[input.key]=QVariant{};
            }
            status->setText("Mindestens ein Wert passt nicht zum deklarierten Parametertyp.");
        }
    });
    if(!inputs.isEmpty()) inputs.front().text->setFocus();dialog.exec();return result;
}

linaccess::VbaValue selectedRowValue(QWidget* widget,const QVariant& value) {
    const auto type=widget->property("la_sql_type").toString();
    if(type.isEmpty()) return linaccess::qtFieldValue(value,widget->property("la_row_bound_type").toString());
    // An integer key from a different RowSource is a whole amount, not the
    // storage representation of a bound Currency field.
    if(type=="CURRENCY_TICKS" && !value.isNull())
        return linaccess::qtFieldValue(value.toString(),type);
    return linaccess::qtFieldValue(value,type);
}

// Only actual user-edited DateTime TextBoxes in the supported lanes participate. The
// original physical codec and programmatic VBA Text/Value paths are not
// broadened. Keep the buffered Text separate from its typed Date value.
std::optional<linaccess::VbaValue> manualDateDraft(QWidget* widget,const QString& mask) {
    auto* line=qobject_cast<QLineEdit*>(widget);
    if(!line||!line->property("la_digit_mask_user_edit").toBool())return {};
    const bool dateMask=mask=="99/99/00;0"&&line->property("la_short_date_mask").toBool();
    if(!mask.isEmpty()&&!dateMask)return {};
    const auto type=line->property("la_sql_type").toString();
    if(!type.contains("DATE",Qt::CaseInsensitive))return {};
    const auto text=line->text();
    if(text.isEmpty())return linaccess::VbaValue{};
    auto canonical=linaccess::numericShortDateEntry(text,QLocale(),dateMask);
    if(!dateMask&&!canonical)canonical=linaccess::numericRegionalDateTimeEntry(text,QLocale());
    if(dateMask&&!canonical)throw linaccess::VbaRuntimeError(13,"Eingabemaske: gültiges Datum mit zweistelligem Jahr erforderlich.");
    return linaccess::qtFieldValue(canonical.value_or(text),type);
}
// The checked datasheet and current continuous TextBox edit paths set
// this marker. Use the existing Jet subtype codec for exact Currency, rather than a second
// parser or a floating-point conversion of monetary values.
std::optional<linaccess::VbaValue> manualTypedFormDraft(QWidget* widget,const QString& mask) {
    if(const auto date=manualDateDraft(widget,mask))return date;
    auto* line=qobject_cast<QLineEdit*>(widget);
    if(!line||!line->property("la_grid_numeric_edit").toBool()||!mask.isEmpty())return {};
    const auto type=line->property("la_sql_type").toString();
    if(!datasheetTypedNumeric(type))return {};
    const auto text=line->text();
    if(text.isEmpty())return linaccess::VbaValue{};
    linaccess::VbaValue value;
    if(type=="DECIMAL_EXACT") {
        const auto canonical=linaccess::accessLocalizedExplicitNumber(text.toUtf8().toStdString());
        // Precision and scale are checked at the actual bound field, both
        // before validation events and at commit, not by guessing a shape.
        return linaccess::decimalLiteral(canonical.value_or(text.toUtf8().toStdString()));
    }
    try {value=linaccess::qtFieldValue(text,type);}
    catch(const linaccess::VbaRuntimeError& error) {
        if((type!="CURRENCY_TICKS"&&type!="CURRENCY_REAL"&&!datasheetFloatingNumeric(type))||error.number!=13)throw;
        // The existing bounded locale adapter keeps decimal comma input
        // exact, without guessing grouping or converting through Double.
        const auto canonical=linaccess::accessLocalizedExplicitNumber(text.toUtf8().toStdString());
        if(!canonical)throw;
        value=linaccess::qtFieldValue(QString::fromStdString(*canonical),type);
    }
    if(datasheetFloatingNumeric(type)&&value.number==0&&std::signbit(value.number))throw linaccess::VbaRuntimeError(3251,"Negative-zero floating storage is not validated");
    (void)linaccess::sqlFieldValue(value,type);
    return value;
}
QString textOf(QWidget* editor) {
    if(auto* list=dynamic_cast<AccessListBox*>(editor)) return list->valueText();
    if (qobject_cast<QGroupBox*>(editor)) return editor->property("la_option_value").toString();
    if (auto* calendar=qobject_cast<QCalendarWidget*>(editor)) return calendar->selectedDate().toString(Qt::ISODate)+" 00:00:00";
    if (auto* line = qobject_cast<QLineEdit*>(editor)) return line->text();
    if (auto* checkbox = qobject_cast<QCheckBox*>(editor)) return checkbox->isChecked() ? "-1" : "0";
    if (auto* combo = qobject_cast<QComboBox*>(editor)) {
        if (combo->property("la_rows_loaded").toBool() && combo->currentIndex()>=0 && combo->currentText()==combo->itemText(combo->currentIndex()))
            return combo->currentData().toString();
        return combo->currentText();
    }
    return {};
}
void setText(QWidget* editor, const QString& text,bool isNull=false) {
    if(auto* list=dynamic_cast<AccessListBox*>(editor)) { list->setValueText(text,isNull); return; }
    if (auto* group=qobject_cast<QGroupBox*>(editor)) {
        group->setProperty("la_option_value",text);
        if (auto* buttons=group->findChild<QButtonGroup*>("access-options")) {
            buttons->setExclusive(false);
            for (auto* button:buttons->buttons()) button->setChecked(!text.isEmpty() && button->property("la_option_value").toString()==text);
            buttons->setExclusive(true);
        }
        return;
    }
    if (auto* calendar=qobject_cast<QCalendarWidget*>(editor)) {
        const auto date=QDate::fromString(text.left(10),Qt::ISODate); if (date.isValid()) calendar->setSelectedDate(date);
    }
    else if (auto* line = qobject_cast<QLineEdit*>(editor)) line->setText(text);
    else if (auto* checkbox = qobject_cast<QCheckBox*>(editor)) {
        const bool checked=text == "-1" || text == "1" || text.compare("true", Qt::CaseInsensitive) == 0;
        checkbox->setCheckState(isNull&&checkbox->isTristate()?Qt::PartiallyChecked:checked&&!isNull?Qt::Checked:Qt::Unchecked);
    }
    else if (auto* combo = qobject_cast<QComboBox*>(editor)) {
        if(isNull) { combo->setCurrentIndex(-1); combo->setEditText({}); return; }
        if (combo->property("la_rows_loaded").toBool()) {
            for (int i=0;i<combo->count();++i) if (!combo->itemData(i).isNull() && combo->itemData(i).toString()==text) { combo->setCurrentIndex(i); return; }
            combo->setCurrentIndex(-1); combo->setEditText(text);
        } else combo->setCurrentText(text);
    }
}
int columnIndex(QString source, const QStringList& columns) {
    source = source.trimmed();
    if (source.startsWith('[') && source.endsWith(']')) source = source.mid(1, source.size() - 2).replace("]]","]");
    for (int i = 0; i < columns.size(); ++i)
        if (columns[i].compare(source, Qt::CaseInsensitive) == 0) return i;
    return -1;
}
}

linaccess::NativeDocumentParameterPrompt linaccess::promptNativeDocumentParameters(QSqlDatabase database,const QString& source,QWidget* owner,const std::function<void()>& guard,bool nativeEditableQuery) {
    guard();const auto plan=controlSourcePlan(database,source);
    if(!plan.makeTable.isEmpty() || !plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"Dokumentparameter benötigen eine Auswahlabfrage.");
    if(plan.parameters.isEmpty()) return {};
    if(nativeEditableQuery) {
        const auto proof=nativeFormQueryWriteProof(database,source);
        if(!proof.parameterized || proof.parameterSource!=plan.source) throw VbaRuntimeError(3420,"Editable parameter source changed");
    }
    const auto validate=[&](const QMap<QString,QVariant>& supplied) {
        // Validate only typed input inside the modal dialog. Source changes
        // must be reported by the guard after it closes, not as bad input.
        if(!nativeEditableQuery) {(void)bindAccessQueryParameters(plan,supplied);return;}
        auto inputPlan=plan;inputPlan.parameters.clear();
        for(const auto& parameter:plan.parameters) {
            if(parameter.type!="currency") {inputPlan.parameters.append(parameter);continue;}
            const auto raw=supplied.constFind(parameter.name.toCaseFolded());
            if(raw==supplied.cend())throw VbaRuntimeError(3061,"DAO: required query parameter is unset");
            if(!raw->isNull())(void)convertCurrency(qtFieldValue(*raw,{}));
        }
        (void)bindAccessQueryParameters(inputPlan,supplied);
    };
    auto values=promptDocumentParameters(owner,plan,validate);if(!values)return {true,{}};
    guard();NativeDocumentParameterPrompt result{false,NativeDocumentParameters{plan.source,std::move(*values)}};
    verifyNativeDocumentParameters(database,source,result.parameters,nativeEditableQuery);
    return result;
}
void linaccess::verifyNativeDocumentParameters(QSqlDatabase database,const QString& source,const std::optional<NativeDocumentParameters>& parameters,bool nativeEditableQuery) {
    const auto plan=controlSourcePlan(database,source);
    if((!parameters && !plan.parameters.isEmpty()) || (parameters && (plan.source!=parameters->source || plan.parameters.isEmpty())))
        throw VbaRuntimeError(3420,"Dokument oder Datenquelle wurde während der Parametereingabe geändert.");
    if(parameters && nativeEditableQuery) {
        const auto proof=nativeFormQueryWriteProof(database,source,&parameters->values);
        if(!proof.parameterized || proof.parameterSource!=parameters->source)throw VbaRuntimeError(3420,"Editable parameter source changed");
    } else if(parameters) (void)bindAccessQueryParameters(plan,parameters->values);
}

QString AccessFormPreview::controlEventPrefix(const QString& name) const {
    for (const auto& control:layout_.controls)
        if (control.name.compare(name,Qt::CaseInsensitive)==0)
            return control.eventProcPrefix.isEmpty() ? eventName(control.name) : control.eventProcPrefix;
    return eventName(name);
}
std::shared_ptr<linaccess::VbaObject> AccessFormPreview::recordsetSnapshot() {
    if (layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"Report has no form recordset");
    if (!dataSourceAvailable_) throw linaccess::VbaRuntimeError(3146,"Form record source unavailable");
    if (dataTruncated_) throw linaccess::VbaRuntimeError(3035,"Form recordset is incomplete");
    if(!recordsetSnapshot_) {
        QString metadataSource;QStringList metadataFields;
        if(directTable_&&layout_.nativeQueryUpdateOnly&&!linkedSubform_&&queryWriteVisibleFields_==dataColumns_&&queryWritePhysicalFields_.size()==dataColumns_.size()) {
            // The same write proof establishes the exact physical origin of
            // each projected field, including an alias that shadows another
            // physical field. A changed source cannot supply new metadata
            // for the previously loaded rows.
            try {
                checkPhysicalRecordSource();
                metadataSource=physicalFormTable_;metadataFields=queryWritePhysicalFields_;
            } catch(const linaccess::VbaRuntimeError&) {
                // Stored snapshot reads remain available; unproven metadata
                // is refused by the Field facade.
            }
        } else if(directTable_&&!layout_.nativeQueryUpdateOnly&&!linkedSubform_&&!physicalFormTable_.isEmpty()&&layout_.recordSource.trimmed().compare(physicalFormTable_,Qt::CaseInsensitive)==0) {
            // Do not infer metadata from a query name, a shadow table or a
            // schema changed since the rows were loaded.
            QSqlQuery proof(db_);
            if(proof.exec("PRAGMA main.schema_version")&&proof.next()&&proof.value(0).toLongLong()==loadedPhysicalSchemaVersion_) {
                proof.finish();
                if(proof.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE AND type IN ('table','view'))")) {
                    proof.addBindValue(physicalFormTable_);proof.addBindValue(physicalFormTable_);
                    if(proof.exec()&&proof.next())metadataSource=proof.value(0).toString();proof.finish();
                }
            }
        }
        // Preserve the actual saved Access form recordset kind only where
        // it is independently established. The underlying frozen read
        // adapter remains frozen; this is DAO Type metadata, not permission
        // to edit or a new cursor mode. Generic query/host snapshots without
        // a physical origin continue to report unsupported Type.
        std::optional<int> reportedType;
        if(layout_.recordsetType==2)reportedType=4;
        else if(layout_.recordsetType==0&&directTable_&&!metadataSource.isEmpty())reportedType=2;
        recordsetSnapshot_=linaccess::makeDaoSnapshot(db_,dataColumns_,dataTypes_,recordRows_,rowIds_,metadataSource,metadataFields,reportedType);
    }
    return recordsetSnapshot_;
}
QVector<int> AccessFormPreview::liveRecordsetPhysicalOrder() const {
    QVector<int> order;
    if(!layout_.nativeQueryUpdateOnly) {
        for(int i=0;i<dataColumns_.size();++i)order.append(i);
        return order;
    }
    const auto physical=db_.record(physicalFormTable_);
    if(queryWriteVisibleFields_!=dataColumns_||queryWritePhysicalFields_.size()!=dataColumns_.size()||dataColumns_.isEmpty()||dataColumns_.size()>physical.count())
        throw linaccess::VbaRuntimeError(3251,"Form DAO query edit requires a proven physical projection");
    QSet<int> seen;
    for(int i=0;i<physical.count();++i) {
        int position=-1;
        for(int at=0;at<queryWritePhysicalFields_.size();++at)
            if(queryWritePhysicalFields_[at].compare(physical.fieldName(i),Qt::CaseInsensitive)==0) {
                if(position>=0)throw linaccess::VbaRuntimeError(3251,"Form DAO query projection is ambiguous");position=at;
            }
        if(position>=0) {
            if(seen.contains(position))throw linaccess::VbaRuntimeError(3251,"Form DAO query projection is ambiguous");
            seen.insert(position);
        }
        order.append(position);
    }
    if(seen.size()!=dataColumns_.size())throw linaccess::VbaRuntimeError(3251,"Form DAO query projection is incomplete");
    return order;
}
bool AccessFormPreview::dataEntryRecordsetSourceEligible() const {
    // Entry identities are a subset of a single physical table. The query
    // variant intentionally accepts only its complete, unaliased projection
    // with an unfiltered original query; the existing physical-source proof revalidates the
    // actual query and schema before every DAO mutation.
    if(!layout_.allowAdditions||linkedSubform_||!subforms_.isEmpty())return false;
    if(filterOn_&&(entryFilterPhysicalPredicate_.isEmpty()||entryFilterSql_.isEmpty()||entryFilterIdentityAlias_.isEmpty()))return false;
    if(!layout_.nativeQueryUpdateOnly&&!orderByOn_&&!filterOn_)return true;
    if(physicalFormTable_.isEmpty())return false;
    if(layout_.nativeQueryUpdateOnly&&(!layout_.nativeQueryFullWrites||!queryWritePredicate_.isEmpty()||recordParameters_||
       queryWritePhysicalFields_!=dataColumns_||queryWriteVisibleFields_!=dataColumns_))return false;
    // A direct ordered entry session still needs the entire physical row;
    // do not widen the projected edit guard for unrelated direct forms.
    const auto physical=db_.record(physicalFormTable_);
    if(physical.count()!=dataColumns_.size())return false;
    for(int i=0;i<physical.count();++i)if(physical.fieldName(i)!=dataColumns_[i])return false;
    return true;
}
QString AccessFormPreview::entryFilterMembershipPredicate() const {
    if(!filterOn_||(!layout_.dataEntry&&!directRecordsetScopeEligible()))return {};
    if(layout_.dataEntry&&!dataEntryRecordsetSourceEligible())throw linaccess::VbaRuntimeError(3251,"Unproven DataEntry filter");
    return "("+entryFilterPhysicalPredicate_+") AND "+sqlIdentifier(physicalFormTable_)+'.'+sqlIdentifier(recordIdentity_)+
        " IN (SELECT "+sqlIdentifier(entryFilterIdentityAlias_)+" FROM ("+entryFilterSql_+") AS __la_entry_filter)";
}
QVector<QVariant> AccessFormPreview::recordsetPreviousIds() const {
    if(!layout_.dataEntry)return rowIds_;
    QVector<QVariant> ids;ids.reserve(dataEntryRows_.size());
    for(const auto id:dataEntryRows_)ids.append(QVariant::fromValue(id));
    return ids;
}
void AccessFormPreview::verifyEntryFilterMembership(std::optional<qlonglong> deleted) const {
    using linaccess::VbaRuntimeError;
    if(!layout_.dataEntry||!filterOn_)return;
    if(!dataEntryRecordsetSourceEligible())throw VbaRuntimeError(3251,"Unproven DataEntry filter");
    // A saved query may have changed since the view was loaded. Re-witness
    // the same full unaliased physical query before comparing session rows.
    if(layout_.nativeQueryUpdateOnly){
        checkPhysicalRecordSource();
        if(queryWriteVisibleSql_!=entryFilterSql_||queryWriteIdentityAlias_!=entryFilterIdentityAlias_)
            throw VbaRuntimeError(3420,"DataEntry query filter proof changed");
    }
    if(dataEntryRows_.size()>10000)throw VbaRuntimeError(3251,"DataEntry filter session exceeds its bound");
    const auto proof=linaccess::nativeFormQueryWriteProof(db_,"SELECT * FROM ["+QString(physicalFormTable_).replace(']',"]]")+"] WHERE ("+filter_+")");
    if(proof.table!=physicalFormTable_||!proof.completeUnaliased||proof.parameterized||!proof.ordering.isEmpty()||
       proof.predicate!=entryFilterPhysicalPredicate_||proof.physicalFields!=dataColumns_)
        throw VbaRuntimeError(3420,"DataEntry filter proof changed");
    QSet<qlonglong> expectedAll=dataEntryRows_,expectedVisible;
    if(deleted)expectedAll.remove(*deleted);
    for(const auto& row:rowIds_){bool ok=false;const auto id=row.toLongLong(&ok);
        if(!ok||!dataEntryRows_.contains(id)||expectedVisible.contains(id))throw VbaRuntimeError(3420,"DataEntry filter identity changed");
        if(!deleted||id!=*deleted)expectedVisible.insert(id);
    }
    if(expectedAll.isEmpty())return;
    QStringList placeholders;for(qsizetype i=0;i<expectedAll.size();++i)placeholders.append("?");
    auto readIds=[&](const QString& sql){
        linaccess::SqliteExecutionBudget budget(db_);QSqlQuery query(db_);
        if(!query.prepare(sql))throw VbaRuntimeError(3146,"DataEntry filter membership proof unavailable");
        for(const auto id:expectedAll)query.addBindValue(id);
        if(!query.exec())throw VbaRuntimeError(3146,"DataEntry filter membership proof failed");
        QSet<qlonglong> ids;
        while(query.next()){bool ok=false;const auto id=query.value(0).toLongLong(&ok);
            if(!ok||!expectedAll.contains(id)||ids.contains(id))throw VbaRuntimeError(3420,"DataEntry filter identity changed");
            ids.insert(id);
        }
        if(query.lastError().isValid())throw VbaRuntimeError(3146,"DataEntry filter membership proof interrupted");
        return ids;
    };
    const auto identity=sqlIdentifier(recordIdentity_),alias=sqlIdentifier(entryFilterIdentityAlias_);
    const auto physical="SELECT "+identity+" FROM main."+sqlIdentifier(physicalFormTable_)+" WHERE "+identity+" IN ("+placeholders.join(',')+")";
    const auto visible="SELECT "+alias+" FROM ("+entryFilterSql_+") AS __la_entry_filter WHERE "+alias+" IN ("+placeholders.join(',')+")";
    if(readIds(physical)!=expectedAll||readIds(physical+" AND ("+entryFilterPhysicalPredicate_+")")!=expectedVisible||readIds(visible)!=expectedVisible)
        throw VbaRuntimeError(3420,"DataEntry filter session changed; Requery required");
}
bool AccessFormPreview::directRecordsetScopeEligible() const {
    // Existing-row operations only: a normal flat complete physical form,
    // with an independently prepared deterministic filter and/or order.
    if(layout_.kind!=linaccess::AccessDocumentKind::Form||layout_.nativeQueryUpdateOnly||layout_.dataEntry||
       !directTable_||linkedSubform_||!subforms_.isEmpty()||!subformErrors_.isEmpty()||(!filterOn_&&!orderByOn_)||
       dataTruncated_||physicalFormTable_.isEmpty()||directRecordsetScopeSql_.isEmpty())return false;
    if(filterOn_&&(entryFilterPhysicalPredicate_.isEmpty()||entryFilterSql_.isEmpty()||entryFilterIdentityAlias_.isEmpty()))return false;
    const auto physical=db_.record(physicalFormTable_);
    if(physical.count()!=dataColumns_.size()||dataColumns_.isEmpty())return false;
    for(int i=0;i<physical.count();++i)if(physical.fieldName(i)!=dataColumns_[i])return false;
    return true;
}
void AccessFormPreview::verifyDirectRecordsetScope(std::optional<qlonglong> changed,std::optional<qlonglong> deleted,QMap<qlonglong,QVariantList>* beforeRows) const {
    using linaccess::VbaRuntimeError;
    if(!directRecordsetScopeEligible())throw VbaRuntimeError(3251,"Unproven direct form filter/order");
    checkPhysicalRecordSource();
    if(filterOn_){
        const auto proof=linaccess::nativeFormQueryWriteProof(db_,"SELECT * FROM ["+QString(physicalFormTable_).replace(']',"]]")+"] WHERE ("+filter_+")");
        if(proof.table!=physicalFormTable_||!proof.completeUnaliased||proof.parameterized||!proof.ordering.isEmpty()||
           proof.predicate!=entryFilterPhysicalPredicate_||proof.physicalFields!=dataColumns_)
            throw VbaRuntimeError(3420,"Direct form filter proof changed");
    }
    if(orderByOn_)(void)linaccess::accessOrderByClause(orderBy_,dataColumns_,layout_.recordSource.trimmed());
    if(rowIds_.size()!=recordRows_.size()||rowIds_.size()>10000)throw VbaRuntimeError(3251,"Direct form scope unavailable");
    linaccess::SqliteExecutionBudget budget(db_);QSqlQuery query(db_);
    if(!query.exec(directRecordsetScopeSql_))throw VbaRuntimeError(3146,"Direct form scope verification unavailable");
    if(query.record().count()!=dataColumns_.size()+1)throw VbaRuntimeError(3420,"Direct form projection changed");
    for(int i=0;i<dataColumns_.size();++i)if(query.record().fieldName(i+1)!=dataColumns_[i])throw VbaRuntimeError(3420,"Direct form field changed");
    // A sort/filter membership witness must not treat a form's cached
    // display row as an actual current SQLite observation. Capture the
    // other rows immediately before the mutation inside its savepoint;
    // compare the same actual typed values afterward. Ordinary preexisting
    // peer changes may require Refresh, but are not trigger side effects.
    const bool compare=beforeRows&&(changed.has_value()||deleted.has_value());
    if(beforeRows&&!compare)beforeRows->clear();
    if(compare&&beforeRows->size()!=rowIds_.size())throw VbaRuntimeError(3420,"Direct form mutation observation unavailable");
    QSet<qlonglong> seen;
    for(int i=0;i<rowIds_.size();++i){
        bool valid=false;const auto expected=rowIds_[i].toLongLong(&valid);
        if(!valid||seen.contains(expected)||recordRows_[i].size()!=dataColumns_.size())throw VbaRuntimeError(3420,"Direct form identity unavailable");
        seen.insert(expected);
        if(deleted&&expected==*deleted)continue;
        if(!query.next())throw VbaRuntimeError(3197,"Direct form filter membership changed");
        const auto actual=query.value(0).toLongLong(&valid);
        if(!valid||actual!=expected)throw VbaRuntimeError(3197,"Direct form membership or sort changed");
        if(!beforeRows)continue;
        if(changed&&expected==*changed)continue; // checked edited row is provided by the DAO writer
        QVariantList actualRow;for(int column=0;column<dataColumns_.size();++column)actualRow.append(query.value(column+1));
        if(!compare){beforeRows->insert(expected,actualRow);continue;}
        const auto prior=beforeRows->constFind(expected);
        if(prior==beforeRows->cend()||prior->size()!=actualRow.size())throw VbaRuntimeError(3420,"Direct form mutation row unavailable");
        for(int column=0;column<actualRow.size();++column){
            const auto& old=prior->at(column);const auto& now=actualRow[column];
            if(old.isNull()!=now.isNull()||(!old.isNull()&&(old.metaType()!=now.metaType()||old!=now)))
                throw VbaRuntimeError(3197,"Another observed form row changed during mutation");
        }
    }
    if(query.next())throw VbaRuntimeError(3197,"Direct form filter membership expanded");
    if(query.lastError().isValid())throw VbaRuntimeError(3146,"Direct form scope verification interrupted");
}
void AccessFormPreview::checkLiveRecordsetEditSource(bool adding,bool queryEdit,bool independentEntryCursor) const {
    using linaccess::VbaRuntimeError;
    if(closed_||closing_||openCancelled_||!opened_||!dataSourceAvailable_||!db_.isOpen())throw VbaRuntimeError(3420,"Form is unavailable");
    if(formRecordsetDeletedOrdinal_)throw VbaRuntimeError(3167,"Current form Recordset row was deleted");
    // Only the independently positioned flat entry clone may write while
    // the live form is still on its unsaved, clean new-record slot.
    const bool entryClone=independentEntryCursor&&layout_.dataEntry;
    if(layout_.kind!=linaccess::AccessDocumentKind::Form||(!adding&&!layout_.allowEdits)||(adding&&!layout_.allowAdditions)||
       !directTable_||(linkedSubform_&&((adding&&!linkedSubform_->addNew)||(!adding&&!queryEdit&&!linkedSubform_->deleteExisting)||!linkedSubform_->editExisting||!linkedValue_))||dataTruncated_||
       currentRecordIndex_<0||(!entryClone&&currentRecordIndex_==0&&(!adding||!recordRows_.isEmpty()))||
       currentRecordIndex_>recordRows_.size()||rowIds_.size()!=recordRows_.size()||saving_||loading_||navigating_||
       refreshingRecords_||recordCommandRunning_||!validatingControl_.isEmpty())
        throw VbaRuntimeError(3251,"Direct form Recordset edit requires a clean writable physical-source form");
    if(layout_.dataEntry) {
        // A session subset of a direct table or its complete physical
        // query projection; every visible identity must be committed by
        // this very entry session.
        if(!dataEntryRecordsetSourceEligible()||(!filterOn_&&rowIds_.size()!=dataEntryRows_.size()))
            throw VbaRuntimeError(3251,"DataEntry Recordset writes require a complete physical entry session");
        QSet<qlonglong> seen;
        for(const auto& item:rowIds_){
            bool valid=false;const auto id=item.toLongLong(&valid);
            if(!valid||!dataEntryRows_.contains(id)||seen.contains(id))
                throw VbaRuntimeError(3420,"DataEntry row identity no longer belongs to this session");
            seen.insert(id);
        }
        // A native Access table has no arbitrary SQL triggers. Refuse them
        // and self-referencing mutation cascades here: unobserved pre-entry
        // rows must not be changed indirectly by a scoped DAO operation.
        QSqlQuery trigger(db_);
        if(!trigger.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='trigger' AND tbl_name=? COLLATE NOCASE UNION ALL SELECT 1 FROM temp.sqlite_schema WHERE type='trigger' AND tbl_name=? COLLATE NOCASE LIMIT 1"))
            throw VbaRuntimeError(3146,"DataEntry trigger proof unavailable");
        trigger.addBindValue(physicalFormTable_);trigger.addBindValue(physicalFormTable_);
        if(!trigger.exec())throw VbaRuntimeError(3146,"DataEntry trigger proof failed");
        if(trigger.next())throw VbaRuntimeError(3251,"DataEntry Recordset writes with table triggers are not supported");
        trigger.finish();
        QSqlQuery relation(db_);if(!relation.exec("PRAGMA main.foreign_key_list("+sqlIdentifier(physicalFormTable_)+")"))
            throw VbaRuntimeError(3146,"DataEntry relation proof unavailable");
        while(relation.next())if(relation.value(2).toString().compare(physicalFormTable_,Qt::CaseInsensitive)==0){
            for(const int col:{5,6})if(!QSet<QString>{"NO ACTION","RESTRICT"}.contains(relation.value(col).toString().toUpper()))
                throw VbaRuntimeError(3251,"DataEntry Recordset writes with self-referencing cascades are not supported");
        }
        if(relation.lastError().isValid())throw VbaRuntimeError(3146,"DataEntry relation proof failed");
    }
    if(!subformErrors_.isEmpty())throw VbaRuntimeError(3251,"Form DAO edit requires every linked child to be available");
    if(!subforms_.isEmpty()) {
        // A direct master may edit an existing row or append a new row
        // while retaining a proven child observation, or delete an
        // existing master with an exact verified relation proof. Arbitrary
        // child queries and nested links remain separate operations.
        if(layout_.nativeQueryUpdateOnly||linkedSubform_||filterOn_||orderByOn_)
            throw VbaRuntimeError(3251,"DAO master form operation requires a direct unfiltered master");
        const bool firstMaster=adding&&currentRecordIndex_==0&&recordRows_.isEmpty();
        for(const auto& child:subforms_) {
            if(!child||!child->linkedSubform_||(!firstMaster&&!child->linkedValue_)||
               !child->subforms_.isEmpty()||!child->subformErrors_.isEmpty()||!child->opened_||child->closed_||child->closing_||
               child->openCancelled_||!child->dataSourceAvailable_||child->dataTruncated_||child->formRecordsetDeletedOrdinal_||
               child->filterOn_||child->orderByOn_||child->dataColumns_.isEmpty())
                throw VbaRuntimeError(3251,"DAO master edit requires proven complete linked child rowsets");
            if(child->dirty_||child->formRecordsetEditor_||child->insertionStarted_||!child->pendingControls_.isEmpty()||
               !child->bufferedTextControls_.isEmpty()||!child->recordFieldEdits_.isEmpty()||child->saving_||child->loading_||
               child->navigating_||child->recordCommandRunning_||!child->validatingControl_.isEmpty())
                throw VbaRuntimeError(2501,"Complete the linked child draft before editing or updating the master Recordset");
            const auto& link=*child->linkedSubform_;
            const auto verified=linaccess::checkedNativeLinkedSubform(db_,link.masterTable,link.masterField,link.childTable,link.childField,link.editExisting,link.addNew,link.deleteExisting);
            if(link.masterTable!=physicalFormTable_||verified.querySource!=link.querySource||verified.pairs!=link.pairs||
               (firstMaster?(child->linkedValue_.has_value()||!child->recordRows_.isEmpty()):(child->linkedValue_->size()!=link.pairs.size())))
                throw VbaRuntimeError(3420,"Linked master/child source changed; reopen the form");
            const auto columns=db_.record(link.childTable);QStringList physicalColumns;for(int i=0;i<columns.count();++i)physicalColumns.append(columns.fieldName(i));
            if(physicalColumns!=child->dataColumns_)throw VbaRuntimeError(3251,"DAO master edit requires every linked child physical column");
            if(link.editExisting) {
                if(link.childTable!=child->physicalFormTable_||link.querySource!=child->layout_.recordSource||
                   !child->layout_.nativeQueryUpdateOnly||child->queryWritePhysicalFields_!=child->dataColumns_||
                   child->queryWriteVisibleFields_!=child->dataColumns_||child->rowIds_.size()!=child->recordRows_.size())
                    throw VbaRuntimeError(3420,"Linked editable child source changed; reopen the form");
            } else {
                if(!link.querySource.isEmpty()||!linaccess::nativeFormWritableTable(db_,link.childTable)||
                   child->layout_.recordSource.trimmed()!=link.childTable||child->layout_.recordsetType!=2||child->directTable_||child->layout_.nativeQueryUpdateOnly||
                   db_.primaryIndex(link.childTable).isEmpty())throw VbaRuntimeError(3251,"Readonly linked child requires a proven direct physical primary-key source");
            }
            if(firstMaster)continue;
            for(int i=0;i<link.pairs.size();++i) {
                const auto& pair=link.pairs[i];const int field=columnIndex(pair.master,dataColumns_);
                if(field<0)throw VbaRuntimeError(3420,"Linked master key unavailable");
                const auto key=linaccess::checkedLinkedMasterValue(recordRows_.at(currentRecordIndex_-1).value(field),pair.text);
                if(!key||*key!=child->linkedValue_->at(i))throw VbaRuntimeError(3420,"Linked child no longer belongs to the current master");
            }
        }
    }
    if(adding&&(((filterOn_||orderByOn_)&&!layout_.dataEntry)||recordRows_.size()>=10000||(layout_.dataEntry&&dataEntryRows_.size()>=10000)))
        throw VbaRuntimeError(3251,"Direct form Recordset AddNew requires an unfiltered unordered bounded form source");
    if(dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()||!recordFieldEdits_.isEmpty())
        throw VbaRuntimeError(2501,"Save or undo the form's control draft before editing its Recordset");
    checkPhysicalRecordSource(linkedSubform_.has_value());
    if(layout_.nativeQueryUpdateOnly) {
        if((adding||!queryEdit)&&(filterOn_||orderByOn_)&&!layout_.dataEntry)
            throw VbaRuntimeError(3251,"Form DAO query AddNew/Delete requires a source without additional form filter/order");
        if(filterOn_&&(queryWriteVisibleSql_.isEmpty()||queryWriteIdentityAlias_.isEmpty()))
            throw VbaRuntimeError(3420,"Form filter proof unavailable");
        const auto order=liveRecordsetPhysicalOrder();
        if(adding||!queryEdit) {
            // The existing full-write proof is stronger than an editable
            // projection: all physical fields, unaliased and in order, and
            // no query predicate. A query ORDER BY only determines the
            // current snapshot; DAO AddNew appends until Requery.
            const bool linkedWrite=linkedSubform_&&linkedValue_&&((adding&&linkedSubform_->addNew)||(!adding&&linkedSubform_->deleteExisting));
            if((!linkedWrite&&(!layout_.nativeQueryFullWrites||!queryWritePredicate_.isEmpty()||recordParameters_))||
               queryWritePhysicalFields_!=dataColumns_||queryWriteVisibleFields_!=dataColumns_||
               order.size()!=dataColumns_.size())
                throw VbaRuntimeError(3251,"Form DAO query AddNew/Delete requires full unfiltered physical fields");
            for(int i=0;i<order.size();++i)if(order[i]!=i)
                throw VbaRuntimeError(3251,"Form DAO query AddNew/Delete requires original physical field order");
        }
    }
    QSqlQuery schema(db_);
    const auto loadedVersion=layout_.nativeQueryUpdateOnly?queryWriteSchemaVersion_:loadedPhysicalSchemaVersion_;
    if(!schema.exec("PRAGMA main.schema_version")||!schema.next()||schema.value(0).toLongLong()!=loadedVersion)
        throw VbaRuntimeError(3420,"Form source schema changed; use Requery");
    schema.finish();verifyEntryFilterMembership();
    if(!layout_.nativeQueryUpdateOnly&&!layout_.dataEntry&&!linkedSubform_&&subforms_.isEmpty()&&(filterOn_||orderByOn_))
        verifyDirectRecordsetScope();
}
QString AccessFormPreview::linkedRecordsetMasterPredicate() const {
    using linaccess::VbaRuntimeError;
    if(!linkedSubform_)return {};
    const auto& link=*linkedSubform_;QStringList predicates;
    if(!linkedValue_||linkedValue_->size()!=link.pairs.size())throw VbaRuntimeError(3420,"Linked DAO master proof unavailable");
    for(int i=0;i<link.pairs.size();++i) {
        const auto& pair=link.pairs[i];auto literal=linkedValue_->at(i).toString();
        if(pair.text){literal.replace("'","''");literal="'"+literal+"'";}
        predicates.append(sqlIdentifier(pair.master)+" COLLATE BINARY IS "+literal);
    }
    return "EXISTS(SELECT 1 FROM main."+sqlIdentifier(link.masterTable)+" WHERE "+predicates.join(" AND ")+")";
}
std::shared_ptr<linaccess::VbaObject> AccessFormPreview::makeRecordsetRowEditorAt(int position) const {
    using linaccess::VbaRuntimeError;
    if(position<1||position>rowIds_.size()||position>recordRows_.size())throw VbaRuntimeError(3021,"Form row observation unavailable");
    bool valid=false;const auto id=rowIds_.at(position-1).toLongLong(&valid);if(!valid)throw VbaRuntimeError(3251,"Form row identity unavailable");
    const auto order=liveRecordsetPhysicalOrder();QStringList fields;QVariantList observed;
    for(const int visible:order)if(visible>=0){fields.append(physicalFormField(dataColumns_[visible]));observed.append(recordRows_.at(position-1).at(visible));}
    QStringList stableSortFields;QString membershipPredicate=entryFilterMembershipPredicate();
    if(layout_.nativeQueryUpdateOnly && !(layout_.dataEntry&&filterOn_)) {
        membershipPredicate=queryWritePredicate_;
        if(filterOn_) {
            // Use the already checked visible query, including the form's
            // typed filter and its physical identity column. The immutable
            // target rowid is a validated 64-bit literal, not a user value.
            membershipPredicate="EXISTS(SELECT 1 FROM ("+queryWriteVisibleSql_+") AS __la_checked_query_row WHERE "+
                sqlIdentifier(queryWriteIdentityAlias_)+"="+QString::number(id)+" LIMIT 1)";
        }
    }
    const bool directEntryOrder=(layout_.dataEntry||directRecordsetScopeEligible())&&!layout_.nativeQueryUpdateOnly&&orderByOn_;
    if((layout_.nativeQueryUpdateOnly||directEntryOrder)&&orderByOn_) {
        QStringList visibleSortFields;
        (void)linaccess::accessOrderByClause(orderBy_,dataColumns_,directEntryOrder?layout_.recordSource.trimmed():QString{},&visibleSortFields);
        for(const auto& name:visibleSortFields)stableSortFields.append(physicalFormField(name));
    } else if(layout_.nativeQueryUpdateOnly&&!queryWriteOrdering_.isEmpty()) {
        const auto proof=linaccess::nativeFormQueryWriteProof(db_,queryWriteSql_,recordParameters_?&recordParameters_->values:nullptr);
        if(proof.table!=physicalFormTable_||proof.predicate!=queryWritePredicate_||proof.ordering!=queryWriteOrdering_)
            throw VbaRuntimeError(3420,"Form query sort source changed");
        stableSortFields=proof.physicalSortFields;
    }
    QStringList protectedFields;
    if(linkedSubform_) {
        const auto master=linkedRecordsetMasterPredicate();
        for(const auto& pair:linkedSubform_->pairs)protectedFields.append(pair.child);
        membershipPredicate=membershipPredicate.isEmpty()?master:"("+membershipPredicate+") AND "+master;
    }
    for(const auto& child:subforms_)for(const auto& pair:child->linkedSubform_->pairs)
        if(!protectedFields.contains(pair.master,Qt::CaseInsensitive))protectedFields.append(pair.master);
    return linaccess::makeDaoFormRowEditor(db_,physicalFormTable_,id,fields,observed,layout_.nativeQueryUpdateOnly||directEntryOrder||!membershipPredicate.isEmpty(),
        membershipPredicate,stableSortFields,protectedFields);
}
void AccessFormPreview::beginLiveRecordsetEdit() {
    using linaccess::VbaRuntimeError;
    if(formRecordsetEditor_)throw VbaRuntimeError(3219,"Form Recordset edit already in progress");
    checkLiveRecordsetEditSource(false,true);const auto snapshot=recordsetSnapshot();const auto position=currentRecordIndex_;
    auto editor=makeRecordsetRowEditorAt(position);
    formRecordsetEditor_=std::move(editor);formRecordsetEditSnapshot_=snapshot;formRecordsetEditIndex_=position;formRecordsetAdding_=false;
}
std::shared_ptr<linaccess::VbaObject> AccessFormPreview::makeRecordsetRowAdder() const {
    QMap<QString,QVariant> fixedFields;QString membershipPredicate=entryFilterMembershipPredicate();
    if(linkedSubform_) {
        const auto master=linkedRecordsetMasterPredicate();const auto& link=*linkedSubform_;
        for(int i=0;i<link.pairs.size();++i)fixedFields.insert(link.pairs[i].child,linkedValue_->at(i));
        membershipPredicate=queryWritePredicate_.isEmpty()?master:"("+queryWritePredicate_+") AND "+master;
    }
    return linaccess::makeDaoFormRowAdder(db_,physicalFormTable_,dataColumns_,fixedFields,membershipPredicate);
}
void AccessFormPreview::beginLiveRecordsetAdd() {
    using linaccess::VbaRuntimeError;
    if(formRecordsetEditor_)throw VbaRuntimeError(3219,"Form Recordset edit already in progress");
    checkLiveRecordsetEditSource(true);const auto snapshot=recordsetSnapshot();const auto position=currentRecordIndex_;
    auto editor=makeRecordsetRowAdder();
    formRecordsetEditor_=std::move(editor);formRecordsetEditSnapshot_=snapshot;formRecordsetEditIndex_=position;formRecordsetAdding_=true;
}
std::shared_ptr<linaccess::VbaObject> AccessFormPreview::checkedLiveRecordsetEditor() {
    using linaccess::VbaRuntimeError;
    if(!formRecordsetEditor_)throw VbaRuntimeError(3219,"Form Recordset.Edit required");
    if(formRecordsetEditSnapshot_!=recordsetSnapshot()||formRecordsetEditIndex_!=currentRecordIndex_)
        throw VbaRuntimeError(3420,"Form Recordset edit source changed; CancelUpdate required");
    checkLiveRecordsetEditSource(formRecordsetAdding_,!formRecordsetAdding_);return formRecordsetEditor_;
}
void AccessFormPreview::verifyLiveLinkedChildObservations(const QSet<QString>& emptiedTables) const {
    using linaccess::VbaRuntimeError;
    // Use the child's existing full physical projection, captured
    // linked tuple and immutable row identities, not a second VBA
    // event or guessed query. Both the pre-update and in-savepoint
    // proof must see the same cached rows and membership.
    for(const auto& child:subforms_) {
        // With no persisted master there is no previous link
        // tuple. The structurally checked empty child must remain
        // empty until the newly saved master is selected.
        if(!child->linkedValue_){
            if(!child->recordRows_.isEmpty())throw VbaRuntimeError(3197,"Unlinked child unexpectedly contains records");
            continue;
        }
        const auto& link=*child->linkedSubform_;
        const bool editable=link.editExisting;QVector<int> keyColumns;
        if(!editable) {
            const auto pk=db_.primaryIndex(link.childTable);
            for(int i=0;i<pk.count();++i){const int at=columnIndex(pk.fieldName(i),child->dataColumns_);if(at<0)throw VbaRuntimeError(3420,"Readonly child key unavailable");keyColumns.append(at);}
            if(keyColumns.isEmpty())throw VbaRuntimeError(3251,"Readonly child requires a primary key");
        }
        const auto tupleKey=[&](const QVariantList& row) {
            // Length-tagged exact keys avoid delimiter collisions and
            // do not infer equality from a displayed string.
            QString result;for(const int at:keyColumns) {
                if(at<0||at>=row.size()||row[at].isNull())throw VbaRuntimeError(3420,"Readonly child key unavailable");
                const auto& value=row[at];const auto type=value.metaType().id();
                if(type==QMetaType::QString) {
                    const auto text=value.toString();if(text.size()>255||!text.isValidUtf16()||text.contains(QChar(0)))throw VbaRuntimeError(3251,"Readonly child text key unsupported");
                    result+="T"+QString::number(text.size())+":"+text;
                } else if(type==QMetaType::Int||type==QMetaType::LongLong)result+="I"+QString::number(value.toLongLong())+";";
                else throw VbaRuntimeError(3251,"Readonly child key requires integral or exact text storage");
            }
            return result;
        };
        QHash<QString,int> positions;
        const bool emptied=emptiedTables.contains(link.childTable.toCaseFolded());
        for(int i=0;!emptied&&i<child->recordRows_.size();++i) {
            if(child->recordRows_[i].size()!=child->dataColumns_.size())throw VbaRuntimeError(3420,"Linked child row observation unavailable");
            QString key;
            if(editable){bool valid=false;const auto id=child->rowIds_[i].toLongLong(&valid);if(!valid)throw VbaRuntimeError(3420,"Linked child row identity unavailable");key="R"+QString::number(id);}
            else key=tupleKey(child->recordRows_[i]);
            if(positions.contains(key))throw VbaRuntimeError(3420,"Linked child row identity ambiguous");
            positions.insert(key,i);
        }
        QStringList fields,predicates;
        if(editable)fields.append(sqlIdentifier(child->physicalRowIdentity()));
        for(const auto& name:child->dataColumns_)fields.append(sqlIdentifier(name));
        for(const auto& pair:link.pairs)predicates.append(sqlIdentifier(pair.child)+" COLLATE BINARY IS ?");
        linaccess::SqliteExecutionBudget budget(db_);QSqlQuery proof(db_);
        if(!proof.prepare("SELECT "+fields.join(',')+" FROM main."+sqlIdentifier(link.childTable)+" WHERE "+predicates.join(" AND ")+" LIMIT 10001"))
            throw VbaRuntimeError(3146,"Linked child observation unavailable");
        for(const auto& key:*child->linkedValue_)proof.addBindValue(key);
        if(!proof.exec())throw VbaRuntimeError(3146,"Linked child observation failed");
        QSet<QString> seen;
        while(proof.next()){
            QVariantList actualRow;for(int column=0;column<child->dataColumns_.size();++column)actualRow.append(proof.value(column+(editable?1:0)));
            QString key;if(editable){bool valid=false;const auto id=proof.value(0).toLongLong(&valid);if(!valid)throw VbaRuntimeError(3197,"Linked child identity changed");key="R"+QString::number(id);}else key=tupleKey(actualRow);
            if(!positions.contains(key)||seen.contains(key))throw VbaRuntimeError(3197,"Linked children changed; master Update rolled back");
            seen.insert(key);const auto& observed=child->recordRows_[positions.value(key)];
            for(int column=0;column<observed.size();++column){
                const auto actual=actualRow[column],expected=observed[column];
                if(actual.isNull()!=expected.isNull()||(!actual.isNull()&&(actual.metaType()!=expected.metaType()||actual!=expected)))
                    throw VbaRuntimeError(3197,"Linked child values changed; master Update rolled back");
            }
        }
        if(proof.lastError().isValid())throw VbaRuntimeError(3146,"Linked child observation interrupted");
        if(seen.size()!=positions.size())throw VbaRuntimeError(3197,"Linked child membership changed; master Update rolled back");
    }
}
void AccessFormPreview::updateLiveRecordsetEdit() {
    auto editor=checkedLiveRecordsetEditor();const auto index=formRecordsetEditIndex_;const bool adding=formRecordsetAdding_;
    const auto order=liveRecordsetPhysicalOrder();
    linaccess::DaoFormAddedRow added;QVariantList row;
    std::function<void(bool)> verifyChildren;
    if(!subforms_.isEmpty())verifyChildren=[this](bool){verifyLiveLinkedChildObservations();};
    else if(layout_.dataEntry&&filterOn_)verifyChildren=[this](bool){verifyEntryFilterMembership();};
    else if(directRecordsetScopeEligible()){
        const auto id=rowIds_.at(index-1).toLongLong();
        verifyChildren=[this,id,before=QMap<qlonglong,QVariantList>{}](bool after) mutable {verifyDirectRecordsetScope(after?std::optional<qlonglong>(id):std::nullopt,{},&before);};
    }
    if(verifyChildren)verifyChildren(false);
    if(adding)added=linaccess::updateDaoFormRowAdder(editor,recordsetPreviousIds(),verifyChildren);
    else {
        const auto physical=linaccess::updateDaoFormRowEditor(editor,verifyChildren);
        // The scoped DAO editor has already checked exact projection, keys,
        // identity and result size before commit. Map back to visible order.
        row=recordRows_.at(index-1);
        for(int i=0;i<order.size();++i)if(order[i]>=0)row[order[i]]=physical[i];
    }
    // DAO's physical Update has finished successfully, so never allow it
    // to be replayed as a pending draft if a UI refresh subsequently fails.
    formRecordsetEditor_.reset();formRecordsetEditSnapshot_.reset();formRecordsetEditIndex_=0;formRecordsetAdding_=false;
    if(adding) {
        if(layout_.dataEntry)dataEntryRows_.insert(added.rowid);
        rowIds_.append(QVariant::fromValue(added.rowid));recordRows_.append(added.values);
        const QSignalBlocker blocked(recordSelector_);recordSelector_->addItem("Datensatz "+QString::number(recordRows_.size()));
        if(index==0){currentRecordIndex_=1;recordSelector_->setCurrentIndex(1);}
    } else recordRows_[index-1]=row;
    formRecordsetNoMatch_.reset();
    linaccess::refreshDaoSnapshot(recordsetSnapshot_,dataColumns_,dataTypes_,recordRows_,rowIds_,{});
    formRecordsetLastModifiedSnapshot_=recordsetSnapshot_;
    formRecordsetLastModified_=linaccess::daoBookmarkAt(recordsetSnapshot_,adding?recordRows_.size()-1:index-1);
    loadRecord();if(status_)status_->setText("Datensatz über DAO gespeichert.");
    if(adding&&index==0&&opened_&&initialCurrentDispatched_&&!closed_&&!openCancelled_)(void)formEvent("OnCurrent","Form_Current");
}
void AccessFormPreview::cancelLiveRecordsetEdit() {
    if(!formRecordsetEditor_)throw linaccess::VbaRuntimeError(3219,"No pending Form Recordset edit");
    // Discard only the separately staged DAO buffer. Never save or undo
    // a user's unrelated bound-control edits as a side effect.
    formRecordsetEditor_.reset();formRecordsetEditSnapshot_.reset();formRecordsetEditIndex_=0;formRecordsetAdding_=false;
}
void AccessFormPreview::deleteLiveRecordsetCurrent() {
    using linaccess::VbaRuntimeError;
    if(formRecordsetEditor_)throw VbaRuntimeError(2501,"Complete or cancel the live DAO buffer before deletion");
    if(!layout_.allowDeletions)throw VbaRuntimeError(2046,"Form Recordset deletion is disabled");
    checkLiveRecordsetEditSource();const int index=currentRecordIndex_;const auto snapshot=recordsetSnapshot();
    bool valid=false;const auto id=rowIds_.at(index-1).toLongLong(&valid);if(!valid)throw VbaRuntimeError(3251,"Form row identity unavailable");
    const auto masterPredicate=linkedRecordsetMasterPredicate();
    const auto membershipPredicate=masterPredicate.isEmpty()?entryFilterMembershipPredicate():queryWritePredicate_.isEmpty()?masterPredicate:"("+queryWritePredicate_+") AND "+masterPredicate;
    QSet<QString> cascading;
    QHash<QString,QVector<QVariantList>> outside;
    const auto outsideRows=[this](const AccessFormPreview& child,int& remainingRows,qint64& remainingBytes){
        const auto& link=*child.linkedSubform_;const auto physical=db_.record(link.childTable);
        if(physical.count()!=child.dataColumns_.size()||physical.count()==0||!child.linkedValue_)
            throw VbaRuntimeError(3251,"Cascading child requires its complete physical projection");
        QString identity;
        for(const auto* name:{"rowid","_rowid_","oid"}) {
            bool shadowed=false;for(int i=0;i<physical.count();++i)shadowed=shadowed||physical.fieldName(i).compare(name,Qt::CaseInsensitive)==0;
            if(!shadowed){QSqlQuery probe(db_);if(probe.prepare("SELECT "+sqlIdentifier(link.childTable)+'.'+sqlIdentifier(name)+" FROM main."+sqlIdentifier(link.childTable)+" LIMIT 0")){identity=name;break;}}
        }
        if(identity.isEmpty())throw VbaRuntimeError(3251,"Cascading child needs a proven physical row identity");
        QStringList fields{sqlIdentifier(identity)},predicates;
        for(int i=0;i<physical.count();++i){
            const auto name=physical.fieldName(i);if(columnIndex(name,child.dataColumns_)<0)throw VbaRuntimeError(3251,"Cascading child projection is incomplete");
            fields.append(sqlIdentifier(name));
        }
        for(const auto& pair:link.pairs)predicates.append(sqlIdentifier(pair.child)+" COLLATE BINARY IS ?");
        linaccess::SqliteExecutionBudget budget(db_);QSqlQuery proof(db_);
        if(!proof.prepare("SELECT "+fields.join(',')+" FROM main."+sqlIdentifier(link.childTable)+" WHERE NOT ("+predicates.join(" AND ")+") ORDER BY "+sqlIdentifier(identity)+" LIMIT 10001"))
            throw VbaRuntimeError(3146,"Cascading child outside observation unavailable");
        for(const auto& key:*child.linkedValue_)proof.addBindValue(key);
        if(!proof.exec())throw VbaRuntimeError(3146,"Cascading child observation failed");
        QVector<QVariantList> rows;
        while(proof.next()){
            if(--remainingRows<0)throw VbaRuntimeError(3251,"Cascading child outside observation exceeds row limit");
            QVariantList row;
            for(int i=0;i<fields.size();++i){
                const auto value=proof.value(i);const auto type=value.metaType().id();
                remainingBytes-=32;
                if(!value.isNull()){
                    if(type==QMetaType::QString)remainingBytes-=qint64(value.toString().size())*2;
                    else if(type==QMetaType::QByteArray)remainingBytes-=value.toByteArray().size();
                }
                if(remainingBytes<0)throw VbaRuntimeError(3251,"Cascading child outside observation exceeds byte limit");
                row.append(value);
            }
            rows.append(row);
        }
        if(proof.lastError().isValid())throw VbaRuntimeError(3146,"Cascading child observation interrupted");
        return rows;
    };
    std::function<void(bool)> verifyChildren;if(!subforms_.isEmpty())verifyChildren=[this,&cascading,&outside,&outsideRows](bool afterWrite){
        if(!afterWrite) {
            // FK declarations are database-wide, not a list of the currently
            // displayed child rows. Match each mutating incoming relation by
            // its complete explicit mapping, never merely by table name.
            struct Edge {QString child,parent,action;QMap<int,QPair<QString,QString>> pairs;};
            QVector<Edge> edges;bool enforced=false;
            {
                linaccess::SqliteExecutionBudget budget(db_);
                QSqlQuery schema(db_);QStringList tables;
                if(!schema.exec("PRAGMA foreign_keys")||!schema.next())throw VbaRuntimeError(3146,"Foreign-key enforcement unavailable");
                enforced=schema.value(0).toInt()==1;schema.finish();
                if(!schema.exec("SELECT name FROM main.sqlite_schema WHERE type='table' LIMIT 1001"))
                    throw VbaRuntimeError(3146,"Linked master relation catalog unavailable");
                while(schema.next()){
                    tables.append(schema.value(0).toString());
                    if(tables.size()>1000)throw VbaRuntimeError(3251,"Linked master relation catalog exceeds bounded scope");
                }
                if(schema.lastError().isValid())throw VbaRuntimeError(3146,"Linked master relation catalog interrupted");
                schema.finish();int inspected=0;
                for(const auto& table:tables) {
                    if(!schema.exec("PRAGMA main.foreign_key_list("+sqlIdentifier(table)+")"))
                        throw VbaRuntimeError(3146,"Linked master relation mapping unavailable");
                    QMap<int,Edge> grouped;
                    while(schema.next()){
                        if(++inspected>10000)throw VbaRuntimeError(3251,"Linked master relation mapping exceeds bounded scope");
                        const auto action=schema.value(6).toString().toUpper();
                        if(action=="NO ACTION"||action=="RESTRICT")continue;
                        const int key=schema.value(0).toInt(),seq=schema.value(1).toInt();
                        const auto target=schema.value(2).toString();
                        auto& edge=grouped[key];
                        if(edge.pairs.isEmpty()){edge.child=table;edge.parent=target;edge.action=action;}
                        if(edge.parent!=target||edge.action!=action||edge.pairs.contains(seq))
                            throw VbaRuntimeError(3251,"Ambiguous cascading relation mapping");
                        edge.pairs.insert(seq,{schema.value(3).toString(),schema.value(4).toString()});
                    }
                    if(schema.lastError().isValid())throw VbaRuntimeError(3146,"Linked master relation mapping interrupted");
                    schema.finish();for(const auto& edge:grouped)edges.append(edge);
                }
            }
            cascading.clear();outside.clear();
            for(const auto& edge:edges){
                if(edge.parent.compare(physicalFormTable_,Qt::CaseInsensitive)!=0)continue;
                if(!enforced||edge.action!="CASCADE")throw VbaRuntimeError(3251,"DAO master Delete requires an enforced explicit cascade");
                const AccessFormPreview* matched=nullptr;
                for(const auto& child:subforms_){
                    const auto& link=*child->linkedSubform_;
                    if(link.childTable.compare(edge.child,Qt::CaseInsensitive)!=0)continue;
                    if(matched||link.pairs.size()!=edge.pairs.size())throw VbaRuntimeError(3251,"Ambiguous cascading child mapping");
                    for(int i=0;i<edge.pairs.size();++i){
                        if(!edge.pairs.contains(i))throw VbaRuntimeError(3251,"Incomplete cascading relation mapping");
                        const auto pair=edge.pairs.value(i);int found=0;
                        for(const auto& p:link.pairs)if(p.child.compare(pair.first,Qt::CaseInsensitive)==0&&p.master.compare(pair.second,Qt::CaseInsensitive)==0)++found;
                        if(found!=1)throw VbaRuntimeError(3251,"Cascading relation does not match the displayed child link");
                    }
                    matched=child;
                }
                const auto key=edge.child.toCaseFolded();
                if(!matched||cascading.contains(key))throw VbaRuntimeError(3251,"DAO master Delete has an undisplayed or duplicate cascading relation");
                cascading.insert(key);
            }
            for(const auto& edge:edges)if(cascading.contains(edge.parent.toCaseFolded()))
                throw VbaRuntimeError(3251,"Nested cascading relations require separate proof");
            int remainingRows=10000;qint64 remainingBytes=32*1024*1024;
            for(const auto& child:subforms_) {
                const auto key=child->linkedSubform_->childTable.toCaseFolded();
                if(!cascading.contains(key)){
                    if(!child->recordRows_.isEmpty())throw VbaRuntimeError(3251,"Nonempty linked child has no verified cascade");
                    continue;
                }
                outside.insert(key,outsideRows(*child,remainingRows,remainingBytes));
            }
            verifyLiveLinkedChildObservations();
        } else {
            // Let the actual foreign key perform the cascade. Verify no
            // linked row remains and every outside physical row is unchanged.
            verifyLiveLinkedChildObservations(cascading);
            int remainingRows=10000;qint64 remainingBytes=32*1024*1024;
            for(const auto& child:subforms_){
                const auto key=child->linkedSubform_->childTable.toCaseFolded();
                if(!cascading.contains(key))continue;
                const auto actual=outsideRows(*child,remainingRows,remainingBytes);
                const auto previous=outside.constFind(key);
                if(previous==outside.cend())throw VbaRuntimeError(3420,"Cascade outside observation unavailable");
                const auto& expected=previous.value();
                if(actual.size()!=expected.size())throw VbaRuntimeError(3197,"Cascade changed unrelated child membership; Delete rolled back");
                for(int row=0;row<actual.size();++row){
                    if(actual[row].size()!=expected[row].size())throw VbaRuntimeError(3197,"Cascade changed unrelated child projection; Delete rolled back");
                    for(int col=0;col<actual[row].size();++col){
                        const auto a=actual[row][col],b=expected[row][col];
                        if(a.isNull()!=b.isNull()||(!a.isNull()&&(a.metaType()!=b.metaType()||a!=b)))
                            throw VbaRuntimeError(3197,"Cascade changed unrelated child values; Delete rolled back");
                    }
                }
            }
        }
    };
    if(layout_.dataEntry&&filterOn_)verifyChildren=[this,id](bool after){verifyEntryFilterMembership(after?std::optional<qlonglong>(id):std::nullopt);};
    else if(directRecordsetScopeEligible())verifyChildren=[this,id,before=QMap<qlonglong,QVariantList>{}](bool after) mutable {verifyDirectRecordsetScope({},after?std::optional<qlonglong>(id):std::nullopt,&before);};
    if(verifyChildren)verifyChildren(false);
    linaccess::deleteDaoFormRow(db_,physicalFormTable_,id,dataColumns_,recordRows_.at(index-1),rowIds_,recordRows_,membershipPredicate,masterPredicate,verifyChildren);
    if(layout_.dataEntry)dataEntryRows_.remove(id);
    // Keep an explicit deleted cursor position, not a different stored row
    // or the new-entry slot. The next actual navigation clears the marker.
    recordRows_.removeAt(index-1);rowIds_.removeAt(index-1);formRecordsetDeletedOrdinal_=index;currentRecordIndex_=-1;
    formRecordsetNoMatch_.reset();
    {
        const QSignalBlocker blocked(recordSelector_);recordSelector_->removeItem(index);
        for(int i=index;i<recordSelector_->count();++i)recordSelector_->setItemText(i,"Datensatz "+QString::number(i));
        recordSelector_->setCurrentIndex(-1);
    }
    linaccess::refreshDaoSnapshot(snapshot,dataColumns_,dataTypes_,recordRows_,rowIds_,{});
    loadRecord();if(status_)status_->setText("Datensatz gelöscht. Wählen Sie einen anderen Datensatz.");
}
QString AccessFormPreview::controlMemberName(const QString& name) const {
    if (controls_.contains(name.toCaseFolded())) return name;
    QString resolved;
    for (const auto& control:layout_.controls) {
        if (!controls_.contains(control.name.toCaseFolded()) || eventName(control.name).compare(name,Qt::CaseInsensitive)!=0) continue;
        if (!resolved.isEmpty() && resolved.compare(control.name,Qt::CaseInsensitive)!=0)
            throw linaccess::VbaRuntimeError(2465,"Ambiguous generated control member");
        resolved=control.name;
    }
    return resolved.isEmpty() ? name : resolved;
}

AccessFormPreview* activePreviewDocument() { return activeDocument().data(); }

int nativeModuleMessageBox(QWidget* owner,std::string_view prompt,int style,const std::optional<std::string>& title) {return nativeMessageBox(owner,prompt,style,title);}

class PreviewVbaHost final : public linaccess::VbaHost {
public:
    std::shared_ptr<linaccess::VbaObject> errorObject() override {if(preview_.closed_ || preview_.openCancelled_ || preview_.db_.databaseName()!=observationDatabase_) throw linaccess::VbaRuntimeError(3420,"VBA document environment is closed");return linaccess::projectVbaErrorObject(preview_.db_);}
    std::shared_ptr<linaccess::VbaRandomState> randomState() override {if(preview_.closed_ || preview_.openCancelled_ || preview_.db_.databaseName()!=observationDatabase_) throw linaccess::VbaRuntimeError(3420,"VBA document environment is closed");return linaccess::projectVbaRandomState(preview_.db_);}
    static void openProjectDocument(QSqlDatabase,QWidget*,linaccess::AccessDocumentKind,const QString&,const QString&,std::optional<QString>,int,int,QPointer<AccessFormPreview> caller={},bool printReport=false,const QString& namedDocumentFilter={},int requestedFormView=-1);
    explicit PreviewVbaHost(AccessFormPreview& preview) : preview_(preview),observationDatabase_(preview.db_.databaseName()),
        observationConnection_(preview.db_.connectionName()),beganLive_(!preview.closed_&&!preview.openCancelled_) {
        for(auto* ancestor=preview.parentWidget();ancestor;ancestor=ancestor->parentWidget())
            if(auto* owner=qobject_cast<QMainWindow*>(ancestor)) {projectOwner_=owner;hadProjectOwner_=true;projectGeneration_=owner->property("la_project_generation").toULongLong();break;}
    }
    linaccess::VbaEnumAliases projectEnumAliases() override {if(preview_.closed_ || preview_.openCancelled_ || preview_.db_.databaseName()!=observationDatabase_) throw linaccess::VbaRuntimeError(3420,"VBA type environment is closed");return linaccess::projectVbaEnumAliases(preview_.db_);}
    std::string projectClassName(std::string_view name) override {requireInstance();return linaccess::nativeProjectClassName(preview_.db_,name);}
    bool knowsClassType(std::string_view name) override {requireInstance();return linaccess::nativeProjectClassTypeKnown(preview_.db_,name);}
    bool canConstructClass(std::string_view name) override {requireInstance();return linaccess::nativeProjectClassAvailable(preview_.db_,name);}
    std::shared_ptr<linaccess::VbaObject> constructClass(std::string_view name) override {
        requireInstance();QPointer<AccessFormPreview> owner=&preview_;
        return linaccess::constructNativeProjectClass(preview_.db_,&preview_,name,[owner]{if(!owner || owner->closed_ || owner->openCancelled_) throw linaccess::VbaRuntimeError(3420,"Native class standalone document closed");});
    }
    void executionObserved(std::string_view source,std::string_view procedure,const linaccess::VbaExecutionResult& result,bool stopped) override { if(preview_.closed_ || preview_.openCancelled_ || preview_.db_.databaseName()!=observationDatabase_) return;linaccess::recordVbaObservation(preview_.db_,source,procedure,result,stopped,"document"); }
    int compareStrings(std::string_view left,std::string_view right,linaccess::VbaCompareMode mode) override {
        if (mode==linaccess::VbaCompareMode::Binary) return linaccess::VbaHost::compareStrings(left,right,mode);
        return QString::compare(QString::fromUtf8(left.data(),left.size()),QString::fromUtf8(right.data(),right.size()),Qt::CaseInsensitive);
    }
    std::optional<std::string> field(std::string_view name) override {
        const auto key = QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        if (key == "dirty") return preview_.dirty_ ? "-1" : "0";
        if (key == "newrecord") return makePreviewFormObject(preview_)->member("NewRecord",{}).asField();
        if (windowGeometryProperty(key) || key == "recordsettype" || key == "dataentry" || key == "modal" || key == "popup" || key == "openargs" || key == "currentrecord" || key=="orderby" || key=="orderbyon") return makePreviewFormObject(preview_)->member(name,{}).asField();
        return preview_.getField(name);
    }
    linaccess::VbaValue controlValue(std::string_view name) override { requireInstance(); return preview_.getFieldValue(name); }
    void enterModule(std::string_view source) override { moduleScopes_.push_back(source==preview_.vba_.toUtf8().toStdString()); ++nativeExecutionDepth(); }
    void leaveModule() noexcept override { moduleScopes_.pop_back(); --nativeExecutionDepth(); disposeClosedForms(); }
    bool hasInstanceIdentifier(std::string_view name) override {
        return instanceScope() && (recordProperty(name) || preview_.controls_.contains(preview_.controlMemberName(QString::fromUtf8(name.data(),name.size())).toCaseFolded()));
    }
    bool hasImplicitInstanceMethod(std::string_view name) override {
        return instanceScope() && preview_.layout_.kind==linaccess::AccessDocumentKind::Form &&
            QString::fromUtf8(name.data(),name.size()).compare("Undo",Qt::CaseInsensitive)==0 && !hasInstanceIdentifier(name);
    }
    void invokeImplicitInstanceMethod(std::string_view name) override {
        requireInstance();
        if(!hasImplicitInstanceMethod(name))throw linaccess::VbaRuntimeError(438,"Implicit form method unavailable");
        (void)makePreviewFormObject(preview_)->member("Undo",{});
    }
    std::shared_ptr<linaccess::VbaModuleState> moduleState(std::string_view source) override {
        if (source!=preview_.vba_.toUtf8().toStdString() && !linaccess::isVbaClassModule(source))
            return linaccess::standardVbaModuleState(preview_.db_,source);
        const auto aliases=projectEnumAliases();const auto key=linaccess::vbaModuleBindingKey(source,aliases);
        if (const auto found=preview_.moduleStates_.find(key);found!=preview_.moduleStates_.end()) return found->second;
        auto state=linaccess::createVbaModuleState(source,&aliases); preview_.moduleStates_.emplace(key,state); return state;
    }
    std::vector<std::shared_ptr<linaccess::VbaModuleState>> globalModuleStates() override {
        return linaccess::publicVbaModuleStates(preview_.db_);
    }
    std::optional<linaccess::VbaValue> resolveIdentifier(std::string_view name,bool reference) override {
        if (!instanceScope()) return std::nullopt;
        if (auto value=preview_.getModuleMember(name,false)) return value;
        const auto canonical=memberControlName(name);
        if (!preview_.controls_.contains(QString::fromStdString(canonical).toCaseFolded())) {
            if(recordProperty(name)) return makePreviewFormObject(preview_)->member(name,{});
            return std::nullopt;
        }
        return reference ? makePreviewFormObject(preview_)->objectItem(canonical) : preview_.getFieldValue(canonical);
    }
    bool assignIdentifier(std::string_view name,const linaccess::VbaValue& value) override {
        if (!instanceScope()) return false;
        if(preview_.setModuleMember(name,value,false)) return true;
        const auto canonical=memberControlName(name);
        if (!preview_.controls_.contains(QString::fromStdString(canonical).toCaseFolded())) {
            if(recordProperty(name)) { makePreviewFormObject(preview_)->assign(name,value); return true; }
            return false;
        }
        preview_.setFieldValue(canonical,value); return true;
    }
    bool assignObjectIdentifier(std::string_view name,const linaccess::VbaValue& value) override {
        return instanceScope() && preview_.invokeModuleProperty(name,linaccess::VbaPropertyAccess::Set,{value},false).has_value();
    }
    linaccess::VbaValue bracketValue(std::string_view name,bool reference) override {
        if (!instanceScope()) throw linaccess::VbaRuntimeError(438,"Unqualified bracket reference requires a native instance context");
        return reference ? makePreviewFormObject(preview_)->objectItem(name) : preview_.getFieldValue(name);
    }
    linaccess::VbaValue expressionValue(std::string_view name,bool reference) override {
        if (aggregateRow_) {
            if (reference) return linaccess::VbaValue::errorValue(3251);
            const auto key=QString::fromUtf8(name.data(),name.size());
            const auto column=columnIndex(key,preview_.dataColumns_);
            if (column<0) return linaccess::VbaValue::errorValue(2465);
            return linaccess::qtFieldValue(preview_.recordRows_[*aggregateRow_][column],
                preview_.dataTypes_.value(preview_.dataColumns_[column].toCaseFolded()));
        }
        try { return reference ? makePreviewFormObject(preview_)->objectItem(name) : preview_.getFieldValue(name); }
        catch(const linaccess::VbaRuntimeError& failure) {
            if(failure.number==2465 && recordProperty(name)) {
                try { return makePreviewFormObject(preview_)->member(name,{}); }
                catch(const linaccess::VbaRuntimeError& propertyFailure) { return linaccess::VbaValue::errorValue(propertyFailure.number); }
            }
            return linaccess::VbaValue::errorValue(failure.number);
        }
    }
    linaccess::VbaValue domainAggregate(std::string_view function,const std::vector<linaccess::VbaValue>& args) override {
        return linaccess::nativeDomainValue(preview_.db_,args,function);
    }
    QPair<int,int> aggregateBounds() const {
        const auto range=preview_.reportGroupRange_.value_or(QPair<int,int>{0,static_cast<int>(preview_.recordRows_.size())});
        if(range.first<0 || range.second<range.first || range.second>preview_.recordRows_.size()) throw linaccess::VbaRuntimeError(3251,"Report aggregate scope invalid");return range;
    }
    linaccess::VbaValue cachedAggregate(const QString& expressionKey,const std::function<linaccess::VbaValue()>& compute) {
        const auto key=preview_.reportGroupRange_ ? QString("group:%1:%2:").arg(preview_.reportGroupRange_->first).arg(preview_.reportGroupRange_->second)+expressionKey : "report:"+expressionKey;
        if (aggregateRow_) return linaccess::VbaValue::errorValue(3251);
        if (preview_.reportAggregateCaching_) {
            const auto found=preview_.reportAggregateValues_.constFind(key);
            if (found!=preview_.reportAggregateValues_.cend()) return **found;
        }
        auto value=compute();
        if (preview_.reportAggregateCaching_ && preview_.reportAggregateValues_.size()<512
            && (value.kind==linaccess::VbaValue::Kind::Number || value.kind==linaccess::VbaValue::Kind::Null
                || value.kind==linaccess::VbaValue::Kind::Error || value.kind==linaccess::VbaValue::Kind::Empty
                || value.kind==linaccess::VbaValue::Kind::Boolean || value.kind==linaccess::VbaValue::Kind::Date
                || value.kind==linaccess::VbaValue::Kind::Currency || value.kind==linaccess::VbaValue::Kind::Decimal
                || (value.kind==linaccess::VbaValue::Kind::Text && value.text.size()<=4096)))
            preview_.reportAggregateValues_.insert(key,std::make_shared<linaccess::VbaValue>(value));
        return value;
    }
    linaccess::VbaValue expressionAggregate(std::string_view function,std::string_view field,bool allRecords) override {
        const auto key=QString::fromStdString(std::string(function)+(allRecords ? ":all:" : ":field:")+std::string(field));
        return cachedAggregate(key,[&]() -> linaccess::VbaValue {
        try {
        if (aggregateRow_) throw linaccess::VbaRuntimeError(3251,"Nested aggregates are unsupported");
        if (!preview_.dataSourceAvailable_) throw linaccess::VbaRuntimeError(3146,"Aggregate record source unavailable");
        if (preview_.dataTruncated_) throw linaccess::VbaRuntimeError(3035,"Aggregate would use incomplete records");
        if (allRecords) {
            if (function!="count") throw linaccess::VbaRuntimeError(5,"Aggregate field required");
            const auto bounds=aggregateBounds();return linaccess::VbaValue::numeric(bounds.second-bounds.first);
        }
        const auto name=QString::fromUtf8(field.data(),field.size());
        const auto index=columnIndex(name,preview_.dataColumns_);
        if (index<0) throw linaccess::VbaRuntimeError(2465,"Aggregate field unavailable");
        linaccess::NativeReportAggregate aggregate(function,true);
        const auto bounds=aggregateBounds();
        for(int position=bounds.first;position<bounds.second;++position) {
            const auto& row=preview_.recordRows_[position];
            if(row[index].isNull()) {
                if(function=="first" || function=="last") aggregate.add(linaccess::VbaValue{});
                continue;
            }
            // Count must not coerce field types just to count non-NULL cells.
            aggregate.add(function=="count" ? linaccess::VbaValue::integer(1)
                : linaccess::qtFieldValue(row[index],preview_.dataTypes_.value(name.toCaseFolded())));
        }
        return aggregate.result();
        } catch(const linaccess::VbaRuntimeError& failure) { return linaccess::VbaValue::errorValue(failure.number); }
        });
    }
    linaccess::VbaValue expressionAggregateExpression(std::string_view function,std::string_view expression) override {
        const auto key=QString::fromStdString(std::string(function)+":expression:"+std::string(expression));
        return cachedAggregate(key,[&]() -> linaccess::VbaValue {
        try {
            if (aggregateRow_) throw linaccess::VbaRuntimeError(3251,"Nested aggregates are unsupported");
            if (!preview_.dataSourceAvailable_) throw linaccess::VbaRuntimeError(3146,"Aggregate record source unavailable");
            if (preview_.dataTruncated_) throw linaccess::VbaRuntimeError(3035,"Aggregate would use incomplete records");
            if (preview_.recordRows_.isEmpty()) throw linaccess::VbaRuntimeError(3251,"Empty compound aggregate binding requires validation");
            const QScopedValueRollback<std::optional<int>> scope(aggregateRow_);
            linaccess::NativeReportAggregate aggregate(function);
            const auto bounds=aggregateBounds();
            for (int row=bounds.first;row<bounds.second;++row) {
                aggregateRow_=row;
                const auto value=linaccess::evaluateAccessExpression(expression,*this);
                if (value.kind==linaccess::VbaValue::Kind::Error) return value;
                aggregate.add(value);
            }
            return aggregate.result();
        } catch(const linaccess::VbaRuntimeError& failure) {
            return linaccess::VbaValue::errorValue(failure.number);
        }
        });
    }
    linaccess::VbaValue fieldValue(std::string_view name) override {
        requireInstance();
        const auto key = QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        if (preview_.layout_.kind==linaccess::AccessDocumentKind::Report && (key=="dirty" || key=="newrecord"))
            throw linaccess::VbaRuntimeError(438,"Report member unsupported");
        if (key == "name") return linaccess::VbaValue::string(preview_.formName_.toUtf8().toStdString());
        if (key == "caption") return makePreviewFormObject(preview_)->member("Caption",{});
        if (key == "tag") return makePreviewFormObject(preview_)->member("Tag",{});
        if(datasheetViewProperty(key))return makePreviewFormObject(preview_)->member(key.toStdString(),{});
        if(key=="onundo")return makePreviewFormObject(preview_)->member("OnUndo",{});
        if(key=="ondblclick")return makePreviewFormObject(preview_)->member("OnDblClick",{});
        if (preview_.layout_.kind==linaccess::AccessDocumentKind::Report && key=="dategrouping") return makePreviewFormObject(preview_)->member("DateGrouping",{});
        if (windowGeometryProperty(key) || key=="recordsettype" || key=="dataentry" || key=="modal" || key=="popup" || key=="openargs" || key=="orderby" || key=="orderbyon" || key=="currentrecord" || key=="visible" || key=="allowadditions" || key=="allowdeletions" || key=="allowedits" || key=="allowfilters" || key=="selheight" || key=="filter" || key=="filteron" || key=="keypreview" || key=="timerinterval" || key=="cycle" || key=="autocenter" || key=="autoresize" || key=="controlbox" || key=="closebutton" || key=="minmaxbuttons" || key=="borderstyle" || key=="navigationbuttons" || key=="recordselectors" || key=="scrollbars" || key=="bookmark" || key=="recordset") return makePreviewFormObject(preview_)->member(key.toStdString(),{});
        if (key == "recordsource") return linaccess::VbaValue::string(preview_.layout_.recordSource.toUtf8().toStdString());
        if (key == "dirty") return linaccess::VbaValue::logical(preview_.dirty_);
        if (key == "newrecord") return makePreviewFormObject(preview_)->member("NewRecord",{});
        if (auto value=preview_.getModuleMember(name,false)) return *value;
        return preview_.getFieldValue(memberControlName(name));
    }
    void setControlValue(std::string_view name,const linaccess::VbaValue& value) override {
        requireInstance();
        // Me!name may be a genuine record-source field with no widget.
        // Preserve the actual control path and use the same checked native
        // field reference as Forms!name!field for the fallback.
        if(preview_.controls_.value(QString::fromUtf8(name.data(),name.size()).toCaseFolded()))preview_.setFieldValue(name,value);
        else makePreviewFormObject(preview_)->objectItem(name).object->assign("Value",value);
    }
    void setFieldValue(std::string_view name,const linaccess::VbaValue& value) override {
        requireInstance();
        const auto key = QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        if (preview_.layout_.kind==linaccess::AccessDocumentKind::Report && key=="dirty")
            throw linaccess::VbaRuntimeError(438,"Report member unsupported");
        if (preview_.layout_.kind==linaccess::AccessDocumentKind::Report && key=="dategrouping") {makePreviewFormObject(preview_)->assign("DateGrouping",value);return;}
        if (key=="recordsource") {makePreviewFormObject(preview_)->assign("RecordSource",value);return;}
        if(datasheetViewProperty(key)){makePreviewFormObject(preview_)->assign(key.toStdString(),value);return;}
        if(key=="onundo"){makePreviewFormObject(preview_)->assign("OnUndo",value);return;}
        if(key=="onerror"){makePreviewFormObject(preview_)->assign("OnError",value);return;}
        if(key=="ondblclick"){makePreviewFormObject(preview_)->assign("OnDblClick",value);return;}
        if (windowGeometryProperty(key) || key == "recordsettype" || key == "dataentry" || key == "modal" || key == "popup" || key == "orderby" || key == "orderbyon" || key == "visible" || key == "caption" || key=="tag" || key=="allowadditions" || key=="allowdeletions" || key=="allowedits" || key=="allowfilters" || key=="filter" || key=="filteron" || key=="keypreview" || key=="timerinterval" || key=="cycle" || key=="autocenter" || key=="autoresize" || key=="controlbox" || key=="closebutton" || key=="minmaxbuttons" || key=="borderstyle" || key=="navigationbuttons" || key=="recordselectors" || key=="scrollbars" || key=="bookmark" || key=="recordset") { makePreviewFormObject(preview_)->assign(key.toUtf8().toStdString(),value); return; }
        if (key == "selheight" || key == "name" || key == "recordsource" || key == "newrecord" || key == "currentrecord" || key=="openargs")
            throw linaccess::VbaRuntimeError(438,"Form property is read-only");
        if (key == "dirty") { setField(name,value.asField()); return; }
        if (preview_.setModuleMember(name,value,false)) return;
        setControlValue(memberControlName(name),value);
    }
    void setField(std::string_view name, std::optional<std::string> value) override {
        const auto key = QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        if(key=="recordsource") {makePreviewFormObject(preview_)->assign("RecordSource",value?linaccess::VbaValue::string(*value):linaccess::VbaValue{});return;}
        if(key=="dataentry" || key=="modal" || key=="popup") throw linaccess::VbaRuntimeError(3251,"Runtime Modal/PopUp mutation is not implemented");
        if(key=="currentrecord" || key=="openargs") throw linaccess::VbaRuntimeError(438,"Form property is read-only");
        if (key == "dirty") {
            if (value && (*value == "0" || *value == "False")) {
                if (!preview_.saveRecord()) throw linaccess::VbaRuntimeError(2501,"Record save cancelled");
            } else {
                if (!preview_.directTable_) throw linaccess::VbaRuntimeError(2448,"Record source is read-only");
                preview_.markDirty({});
            }
            return;
        }
        preview_.setField(name, std::move(value));
    }
    void message(std::string_view value) override {
        (void)nativeMessageBox(&preview_,value,0,std::nullopt);
    }
    int messageBox(std::string_view prompt,int buttons,const std::optional<std::string>& title) override {
        return nativeMessageBox(&preview_,prompt,buttons,title);
    }
    std::string inputBox(const linaccess::VbaInputBoxArguments& arguments) override {
        return linaccess::nativeInputBox(&preview_,arguments);
    }
    linaccess::VbaValue eval(std::string_view expression) override {
        ++nativeExecutionDepth();
        const auto leave=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
        return linaccess::VbaHost::eval(expression);
    }
    bool usesActiveTableContext() const { return preview_.hasActivated_ || preview_.property("la_explicit_table_context").toBool(); }
    bool tableCommand(int code) {
        if(!usesActiveTableContext()) return false;
        QWidget* owner=nullptr;
        for(auto* ancestor=preview_.parentWidget();ancestor;ancestor=ancestor->parentWidget())
            if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
        if(!owner || owner->metaObject()->indexOfMethod("dispatchTableCommand(int)")<0) return false;
        QVariantMap result;
        if(!QMetaObject::invokeMethod(owner,"dispatchTableCommand",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(int,code)))
            throw linaccess::VbaRuntimeError(3251,"Native table command dispatch is unavailable");
        if(!result.value("handled").toBool()) return false;
        const int error=result.value("error").toInt();
        if(error) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());
        return true;
    }
    bool findTableRecord(const linaccess::VbaValue& sought,int mode,bool sensitive,bool first,int direction,bool formatted,bool all) {
        auto request=linaccess::nativeFindValuePayload(sought);
        request.insert("match",mode); request.insert("sensitive",sensitive); request.insert("first",first); request.insert("direction",direction);request.insert("formatted",formatted);request.insert("allfields",all);
        return findTableRequest(request);
    }
    bool findTableRequest(const QVariantMap& request) {
        if(!usesActiveTableContext()) return false;
        QWidget* owner=nullptr;
        for(auto* ancestor=preview_.parentWidget();ancestor;ancestor=ancestor->parentWidget())
            if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
        if(!owner || owner->metaObject()->indexOfMethod("findTableRecord(QVariantMap)")<0) return false;
        QVariantMap result;
        if(!QMetaObject::invokeMethod(owner,"findTableRecord",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(QVariantMap,request)))
            throw linaccess::VbaRuntimeError(3251,"Native FindRecord dispatch is unavailable");
        if(!result.value("handled").toBool()) return false;
        const int error=result.value("error").toInt();
        if(error) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());
        return true;
    }
    void findFormRecord(const linaccess::VbaValue& sought,int mode,bool sensitive,bool first,int direction,bool formatted,bool all) {
        auto& document=datasheetCommandDocument();
        if(auto* modal=QApplication::activeModalWidget(); modal && modal!=document.window())
            throw linaccess::VbaRuntimeError(2046,"FindRecord is blocked by a modal window");
        QString field,formatControl;
        const auto* focus=QApplication::focusWidget();
        if(!all&&!document.recordSelected_) {
            auto* grid=document.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
            auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
            if(grid&&model&&grid->isVisible()&&(focus==grid||focus==grid->viewport())&&!formDatasheetHasTransientEditor(*grid)) {
                const auto cell=grid->currentIndex();
                if(cell.isValid()&&!grid->isColumnHidden(cell.column())&&cell.row()+1==document.currentRecordIndex_) {
                    const auto name=model->columnNames().value(cell.column());
                    for(const auto& control:document.layout_.controls)if(control.name==name) {
                        const int column=columnIndex(control.controlSource,document.dataColumns_);
                        if(column<0)break;
                        const auto type=formFindType(column,document.dataColumns_,document.dataTypes_,document.dataColumnTypes_,document.directTable_);
                        if(formatted&&control.type!="TextBox")throw linaccess::VbaRuntimeError(3251,"Formatted FindRecord requires a TextBox field");
                        if(!formatted&&!linaccess::nativeFindSupports(sought,type))
                            throw linaccess::VbaRuntimeError(3251,"FindRecord value and bound field subtype are not supported together");
                        field=document.dataColumns_[column];formatControl=control.name;break;
                    }
                }
            }
        }
        if(!all&&field.isEmpty()) for(const auto& control:document.layout_.controls) {
            auto* widget=document.controls_.value(control.name.toCaseFolded()).data();
            const auto* combo=qobject_cast<QComboBox*>(widget);
            if(!widget || (widget!=focus && (!combo || combo->lineEdit()!=focus))) continue;
            const auto column=columnIndex(control.controlSource,document.dataColumns_);
            if(column<0) continue;
            const auto type=document.dataTypes_.value(document.dataColumns_[column].toCaseFolded());
            if(formatted && control.type!="TextBox") throw linaccess::VbaRuntimeError(3251,"Formatierte Formularsuche benötigt ein TextBox-Feld");
            if(!formatted && !linaccess::nativeFindSupports(sought,type))
                throw linaccess::VbaRuntimeError(3251,"FindRecord value and bound field subtype are not supported together");
            field=document.dataColumns_[column];formatControl=control.name;break;
        }
        if(field.isEmpty() && !all) throw linaccess::VbaRuntimeError(2046,"No active bound field for FindRecord");
        const bool textValue=sought.kind==linaccess::VbaValue::Kind::Text;
        (void)document.findNextRecord(linaccess::nativeFindValueText(sought),all ? QString{} : field,mode,sensitive,first ? 1 : 2,true,direction,
            textValue ? std::optional<linaccess::VbaValue>{} : sought,formatted,all ? QString{} : formatControl,textValue && linaccess::nativeFindHasWildcards(linaccess::nativeFindValueText(sought)));
    }
    void saveRecord() override {
        if(tableCommand(97)) return;
        if (!commandDocument().saveRecord()) throw linaccess::VbaRuntimeError(2501,"Record save cancelled");
    }
    void refreshRecords() { commandDocument().refreshExistingRecords(); }
    void switchFormView(int view) { commandDocument().switchFormView(view); }
    void formatFormDatasheet(int code) { commandDocument().runFormDatasheetFormatCommand(code); }
    void saveFormLayout(const linaccess::NativeFormSaveArguments& request) {
        QPointer<AccessFormPreview> document;
        if(request.namedForm) {
            for(const auto& candidate:AccessFormPreview::projectDocuments(preview_.db_))
                if(candidate&&candidate->layout_.kind==linaccess::AccessDocumentKind::Form&&candidate->formName_.compare(request.name,Qt::CaseInsensitive)==0) {
                    if(document)throw linaccess::VbaRuntimeError(5,"Save form target is ambiguous");
                    document=candidate;
                }
            if(!document)throw linaccess::VbaRuntimeError(2450,"Save form target is not open");
        } else {
            document=&commandDocument();
            if(!request.name.isEmpty()&&document->formName_.compare(request.name,Qt::CaseInsensitive)!=0)
                throw linaccess::VbaRuntimeError(3251,"An open form cannot be saved under a new name");
        }
        document->saveFormDatasheetLayout();
    }
    void selectCurrentRecord() { datasheetCommandDocument().selectCurrentRecordForCommand(); }
    void selectAllFormRecords() {datasheetCommandDocument().selectAllFormRecordsForCommand();}
    void deleteCurrentRecord() { datasheetCommandDocument().deleteCurrentRecord(); }
    void copyCurrentRecord() { datasheetCommandDocument().copyCurrentRecord(); }
    void pasteAppendRecord() { datasheetCommandDocument().pasteAppendRecord(); }
    void cutSelectedText() {
        const auto error=datasheetCommandDocument().cutFocusedFormText();
        if(error)throw linaccess::VbaRuntimeError(error,"Cut is unavailable in the active text editor");
    }
    void pasteCurrentRectangle() {
        const auto error=datasheetCommandDocument().pasteCurrentFormRectangle();
        if(error)throw linaccess::VbaRuntimeError(error,"Paste is unavailable or the selected form fields refused the clipboard");
    }
    void filterDatasheetSelection(int command) {
        auto& document=datasheetCommandDocument();
        const auto* grid=document.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        const auto* focus=QApplication::focusWidget();
        if(grid&&(focus==grid||focus==grid->viewport())&&document.canRunFormDatasheetEditCommand(command)) {
            document.runFormDatasheetFilterCommand(command);return;
        }
        if(auto* editor=document.clipboardTextEditor(QApplication::focusWidget());document.canRunFormTextFilterCommand(command,editor)) {
            document.runFormTextFilterCommand(command,editor);return;
        }
        throw linaccess::VbaRuntimeError(2046,"Filter command requires a supported current bound form field");
    }
    void undoDatasheetRecord() {
        auto& document=datasheetCommandDocument();
        const auto* grid=document.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        const auto* focus=QApplication::focusWidget();
        if(!grid||(focus!=grid&&focus!=grid->viewport())||!document.canRunFormDatasheetEditCommand(292))
            throw linaccess::VbaRuntimeError(2046,"Undo requires a supported current form datasheet draft");
        if(!document.undoFormEdit())throw linaccess::VbaRuntimeError(2501,"Form Undo cancelled");
    }
    void zoomField() { if(!datasheetCommandDocument().zoomFocusedText()) throw linaccess::VbaRuntimeError(2046,"Zoom is unavailable in the active control"); }
    void findRecords() { datasheetCommandDocument().openFindDialog(); }
    void replaceRecords() { datasheetCommandDocument().openReplaceDialog(); }
    void repeatFind(bool requireValidation=false) { datasheetCommandDocument().repeatFind(requireValidation); }
    void sortRecords(bool descending) {
        auto& document=datasheetCommandDocument();
        if(document.layout_.kind!=linaccess::AccessDocumentKind::Form || !document.dataSourceAvailable_) throw linaccess::VbaRuntimeError(2046,"Sorting requires an active bound form");
        const auto* focus=QApplication::focusWidget();
        if(const auto* grid=document.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
           grid&&grid->isVisible()&&(focus==grid||focus==grid->viewport())) {
            document.sortCurrentFormDatasheet(descending);return;
        }
        for(const auto& control:document.layout_.controls) {
            const auto* widget=document.controls_.value(control.name.toCaseFolded()).data();
            if(!widget || !focus || (widget!=focus && !widget->isAncestorOf(focus))) continue;
            const auto column=columnIndex(control.controlSource,document.dataColumns_);
            if(column<0) continue;
            auto name=document.dataColumns_[column];
            if(document.dataTypes_.value(name.toCaseFolded()).contains("BLOB",Qt::CaseInsensitive)) throw linaccess::VbaRuntimeError(2046,"Binary fields cannot be sorted by this command");
            name.replace(']',"]]"); document.setOrderState('['+name+']'+(descending?" DESC":" ASC"),true); return;
        }
        throw linaccess::VbaRuntimeError(2046,"Sorting requires an active bound field control");
    }
    void selectObject(int type,const QString& name,bool inDatabase) {
        if(type<0 || type>5 || (!inDatabase && type>3 && type!=5)) throw linaccess::VbaRuntimeError(3251,"SelectObject object type/window context is not implemented");
        if(!inDatabase && name.isEmpty()) throw linaccess::VbaRuntimeError(450,"SelectObject requires an open object name");
        QWidget* owner=nullptr;
        for(auto* ancestor=preview_.parentWidget();ancestor;ancestor=ancestor->parentWidget())
            if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
        const auto selectDatabase=[&](bool activate) {
            int error=0;
            if(!owner || !QMetaObject::invokeMethod(owner,"selectDatabaseObject",Qt::DirectConnection,Q_RETURN_ARG(int,error),Q_ARG(int,type),Q_ARG(QString,name),Q_ARG(bool,activate)))
                throw linaccess::VbaRuntimeError(3251,"Native database-window selection is unavailable");
            if(error) throw linaccess::VbaRuntimeError(error,"Database object selection failed");
        };
        QPointer<AccessFormPreview> selected;
        if(inDatabase) selectDatabase(false);
        else {
            if(type==0 || type==1 || type==5) {
                if(QApplication::activeModalWidget()) throw linaccess::VbaRuntimeError(2046,"SelectObject is blocked by a modal window");
                int error=0;
                const char* method=type==0 ? "activateOpenTable" : type==1 ? "activateOpenQuery" : "activateOpenModule";
                if(!owner || !QMetaObject::invokeMethod(owner,method,Qt::DirectConnection,Q_RETURN_ARG(int,error),Q_ARG(QString,name)))
                    throw linaccess::VbaRuntimeError(3251,"Native open-datasheet selection is unavailable");
                if(error) throw linaccess::VbaRuntimeError(error,"Open datasheet selection failed");
                if(type!=5) preview_.setProperty("la_explicit_table_context",true);
                return;
            }
            for(auto* widget:QApplication::topLevelWidgets()) {
                auto* candidate=dynamic_cast<AccessFormPreview*>(widget);
                if(!candidate || !candidate->isWindow() || !candidate->opened_ || candidate->closed_ || candidate->openCancelled_
                    || (candidate->layout_.kind==linaccess::AccessDocumentKind::Form ? 2 : 3)!=type
                    || candidate->db_.connectionName()!=preview_.db_.connectionName() || candidate->db_.databaseName()!=preview_.db_.databaseName()
                    || candidate->formName_.compare(name,Qt::CaseInsensitive)!=0) continue;
                if(selected) throw linaccess::VbaRuntimeError(5,"SelectObject target is ambiguous"); selected=candidate;
            }
            if(!selected) throw linaccess::VbaRuntimeError(type==3 ? 2451 : 2450,"SelectObject target is not open");
            if(QApplication::activeModalWidget() && QApplication::activeModalWidget()!=selected)
                throw linaccess::VbaRuntimeError(2046,"SelectObject is blocked by a modal window");
        }
        auto* current=activePreviewDocument();
        if(current && current!=selected && !current->closed_ && !current->openCancelled_
            && current->db_.connectionName()==preview_.db_.connectionName() && current->db_.databaseName()==preview_.db_.databaseName()
            && !current->commitControls()) throw linaccess::VbaRuntimeError(2501,"SelectObject control validation cancelled");
        if(inDatabase) { selectDatabase(true); return; }
        if(!selected || selected->closed_ || selected->closing_) throw linaccess::VbaRuntimeError(2501,"SelectObject target closed during validation");
        if(selected->isMinimized()) selected->showNormal(); else selected->show();
        selected->raise(); selected->activateWindow(); selected->activateDocument();
    }
    int doEvents() override {
        ++nativeExecutionDepth();
        const auto leave=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
        QCoreApplication::processEvents(QEventLoop::AllEvents);
        linaccess::drainNativeKeys();
        if(linaccess::vbaExecutionStopRequested()) throw linaccess::VbaExecutionStopped{};
        return 0;
    }
    void quitApplication() override { AccessFormPreview::quitApplication(); }
    void maximizeForm() override { commandDocument().window()->showMaximized(); }
    void minimizeForm() { commandDocument().window()->showMinimized(); }
    void restoreForm() { auto* window=commandDocument().window(); window->showNormal(); window->activateWindow(); }
    void gotoRecord(const linaccess::NativeGoToRecordArguments& request) {
        AccessFormPreview::navigateDataRecord(preview_.db_,&preview_,request,&preview_);
    }
    void gotoRecord(int action,int offset=1) { gotoRecord({-1,{},action,offset}); }
    void gotoLastRecord() override { gotoRecord(3); }
    void gotoNextRecord() override { gotoRecord(1); }
    void gotoNewRecord() override { gotoRecord(5); }
    void requery() override {
        if(usesActiveTableContext()) {
            QWidget* owner=nullptr;
            for(auto* ancestor=preview_.parentWidget();ancestor;ancestor=ancestor->parentWidget())
                if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
            if(owner && owner->metaObject()->indexOfMethod("requeryTableDocument()")>=0) {
                QVariantMap result;
                if(!QMetaObject::invokeMethod(owner,"requeryTableDocument",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result)))
                    throw linaccess::VbaRuntimeError(3251,"Native table Requery dispatch is unavailable");
                if(result.value("handled").toBool()) {
                    if(const int error=result.value("error").toInt())
                        throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());
                    return;
                }
            }
        }
        auto& document=commandDocument();
        if (document.layout_.kind==linaccess::AccessDocumentKind::Form
            && document.requeryFocusedListControl()) return;
        (void)makePreviewFormObject(document)->member("Requery",{});
    }
    void requeryNamedControl(std::string_view name) { commandDocument().requeryControl(name); }
    std::string memberControlName(std::string_view name) override {
        requireInstance();
        return preview_.controlMemberName(QString::fromUtf8(name.data(),name.size())).toUtf8().toStdString();
    }
    void requeryControl(std::string_view name) override { requireInstance(); preview_.requeryControl(name); }

    void focusControl(std::string_view name) override {
        requireInstance();
        (void)makePreviewControlObject(preview_,QString::fromUtf8(name.data(),name.size()))->member("SetFocus",{});
    }
    void setControlVisible(std::string_view name,bool value) override {
        requireInstance();
        makePreviewControlObject(preview_,QString::fromUtf8(name.data(),name.size()))->assign("Visible",linaccess::VbaValue::logical(value));
    }
    void runMacroFunction(const std::string& expression) {
        const auto name=linaccess::nativeMacroFunctionName(QString::fromUtf8(expression));
        const auto target=name.toUtf8().toStdString();
        const auto local=preview_.property("la_bound_event_active").toBool() ? preview_.vba_.toUtf8().toStdString() : std::string{};
        const auto aliases=projectEnumAliases();auto signature=linaccess::nativeVbaProcedureSignature(local,target,&aliases);
        if(!signature) {
            QMap<QString,QString> canonical;
            (void)linaccess::standardVbaModuleSources(preview_.db_,&canonical);
            if(canonical.contains(name.toCaseFolded())) throw linaccess::VbaRuntimeError(3251,"RunCode Function name must differ from its module name");
            const auto source=moduleForProcedure(target);
            if(!source) throw linaccess::VbaRuntimeError(2517,"RunCode public Function was not found");
            signature=linaccess::nativeVbaProcedureSignature(*source,target,&aliases);
        }
        if(!signature || !signature->function) throw linaccess::VbaRuntimeError(3251,"RunCode requires a Function, not a Sub");
        const auto result=linaccess::executeVbaEventExpression(local,"="+expression,*this);
        if(result.status!=linaccess::VbaExecutionStatus::Completed)
            throw linaccess::VbaRuntimeError(result.errorNumber ? result.errorNumber : 3251,result.explanation,result.errorSource,result.errorHelpFile,result.errorHelpContext);
    }
    std::optional<std::string> moduleForProcedure(std::string_view procedure) override {
        const auto sources=linaccess::standardVbaModuleSources(preview_.db_);
        std::optional<std::string> found;
        const auto target=QString::fromUtf8(procedure.data(),procedure.size());
        for (const auto& bytes:sources) {
            const auto source=linaccess::decodeVbaSource(bytes);
            const auto code=source.toUtf8().toStdString();
            if (linaccess::isVbaClassModule(code)) continue;
            const auto analysis=linaccess::analyzeVba(linaccess::preprocessVbaConditional(code)); const auto lines=source.split('\n');
            for (const auto& item:analysis.procedures) {
                if (QString::fromStdString(item.name).compare(target,Qt::CaseInsensitive)!=0) continue;
                if (item.line>0 && item.line<=lines.size() && QRegularExpression("^Private\\b",QRegularExpression::CaseInsensitiveOption).match(lines[item.line-1].trimmed()).hasMatch()) continue;
                if (found) throw linaccess::VbaRuntimeError(5,"Ambiguous public procedure");
                found=code;
            }
        }
        return found;
    }
    std::shared_ptr<linaccess::VbaObject> applicationObject() override { return makePreviewApplicationObject(preview_); }
    std::shared_ptr<linaccess::VbaObject> currentForm() override { requireInstance(); return makePreviewFormObject(preview_); }
    std::shared_ptr<linaccess::VbaObject> reportsCollection() override { return documentCollection(true); }
    std::shared_ptr<linaccess::VbaObject> formsCollection() override { return documentCollection(false); }
    std::string mapStringCase(std::string_view text,bool upper) override {return linaccess::accessMappedCase(text,upper);}
    bool isNumericText(std::string_view text) override {return linaccess::isAccessNumericText(text);}
    std::optional<double> localizedArithmeticNumber(std::string_view text) override {return linaccess::accessLocalizedArithmeticNumber(text);}
    std::optional<std::string> localizedExplicitNumber(std::string_view text) override {return linaccess::accessLocalizedExplicitNumber(text);}
    std::optional<std::string> localizedExplicitDate(std::string_view text) override {return linaccess::accessLocalizedExplicitDate(text);}
    linaccess::VbaValue calendarName(bool month,int number,bool abbreviated,int firstDay) override {return linaccess::accessCalendarName(month,number,abbreviated,firstDay);}
    linaccess::VbaValue formatNumericValue(const linaccess::VbaValue& value,bool currency,const linaccess::VbaNumericFormatOptions& options) override {return linaccess::formatAccessNumericValue(value,currency,options);}
    linaccess::VbaValue formatValue(const linaccess::VbaValue& value,std::string_view mask,bool stringResult,int firstDay,int firstWeek) override {
        return linaccess::formatAccessValue(value,mask,stringResult,firstDay,firstWeek);
    }
    std::shared_ptr<linaccess::VbaObject> databaseEngine() override { return linaccess::makeDaoEngine(preview_.db_); }
    std::shared_ptr<linaccess::VbaObject> currentDatabase() override { return linaccess::makeDaoDatabase(preview_.db_); }
    void executeSql(std::string_view statement) override { runSql(statement,true); }
    void runSql(std::string_view statement,bool useTransaction) {
        if (!preview_.db_.isOpen()) throw linaccess::VbaRuntimeError(3420,"No open native database project");
        const auto execute=[&] {
            auto database=linaccess::makeDaoDatabase(preview_.db_);
            try { (void)database->member("Execute",{linaccess::VbaValue::string(std::string(statement))}); }
            catch(const linaccess::VbaRuntimeError& failure) {
                if(failure.number==3065) throw linaccess::VbaRuntimeError(2342,"RunSQL requires an action SQL statement");
                throw;
            }
        };
        if(!useTransaction) { execute(); return; }
        static thread_local quint64 sequence=0;
        const auto savepoint=QString("la_docmd_runsql_%1").arg(++sequence);
        QSqlQuery transaction(preview_.db_);
        const auto failure=[&] {
            const int code=transaction.lastError().nativeErrorCode().toInt() & 255;
            throw linaccess::VbaRuntimeError(code==5 || code==6 ? 3260 : 3146,"Native RunSQL transaction operation failed");
        };
        if(!transaction.exec("SAVEPOINT "+savepoint)) failure();
        try {
            execute();
            if(!transaction.exec("RELEASE "+savepoint)) failure();
        } catch(...) {
            const bool rolledBack=transaction.exec("ROLLBACK TO "+savepoint);
            const bool released=transaction.exec("RELEASE "+savepoint);
            if(!rolledBack || !released) throw linaccess::VbaRuntimeError(3146,"Native RunSQL transaction cleanup failed");
            throw;
        }
    }
    void macroKeys(const std::vector<linaccess::VbaValue>& arguments) {
        auto* active=activePreviewDocument();
        QPointer<AccessFormPreview> form=&preview_;
        if(preview_.opened_ && active && active->db_.connectionName()==preview_.db_.connectionName() &&
           active->db_.databaseName()==preview_.db_.databaseName()) form=active;
        // An asynchronous batch may follow focus inside this form, never into
        // another document, the database window, a dialog or a different app.
        const auto resolve=[form]() -> QWidget* {
            if(!form || form->closed_ || form->openCancelled_ || !form->isVisible() ||
               form->documentKind()!=linaccess::AccessDocumentKind::Form) return nullptr;
            auto* edit=qobject_cast<QLineEdit*>(QApplication::focusWidget());
            if(!edit || edit->isReadOnly() || !edit->isEnabled() || edit->window()!=form->window()) return nullptr;
            for(const auto& control:form->controls_) {
                if(!control) continue;
                if(control==edit) return edit;
                if(auto* combo=qobject_cast<QComboBox*>(control.data()); combo && combo->lineEdit()==edit) return edit;
            }
            return nullptr;
        };
        if(!resolve()) throw linaccess::VbaRuntimeError(2110,"Macro SendKeys requires a focused form editor");
        const bool wait=arguments.size()==2 && arguments[1].kind==linaccess::VbaValue::Kind::Boolean && arguments[1].boolean;
        linaccess::sendNativeKeys(form,QString::fromStdString(arguments.front().asText()),wait,
            [form](int number) {
                if(form && form->status_) form->status_->setText("SendKeys: Fehler "+QString::number(number));
            },resolve);
    }
    void sendKeys(std::string_view keys,bool wait) override {
        ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
        QPointer<QWidget> owner;
        for(auto* ancestor=preview_.parentWidget();ancestor;ancestor=ancestor->parentWidget())
            if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
        const auto tableContext=[owner]() -> QVariantMap {
            QVariantMap result;
            if(owner && owner->metaObject()->indexOfMethod("tableKeyboardContext()")>=0)
                (void)QMetaObject::invokeMethod(owner,"tableKeyboardContext",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result));
            return result;
        };
        if(usesActiveTableContext() && AccessFormPreview::databaseWindowActive() && !tableContext().value("handled").toBool())
            throw linaccess::VbaRuntimeError(3251,"Database-window SendKeys target is not implemented");
        const auto connection=preview_.db_.connectionName(),database=preview_.db_.databaseName();
        linaccess::sendNativeKeys(&preview_,QString::fromUtf8(keys.data(),keys.size()),wait,
            [preview=QPointer<AccessFormPreview>(&preview_)](int number) {
                if (preview && preview->status_) preview->status_->setText("SendKeys: Fehler "+QString::number(number));
            },[context=QPointer<AccessFormPreview>(&preview_),tableContext,connection,database]() -> QWidget* {
                if (!context || context->closed_ || context->openCancelled_) return nullptr;
                const auto table=tableContext();
                if(table.value("handled").toBool()) {
                    if(table.value("connection").toString()!=connection || table.value("database").toString()!=database) return nullptr;
                    return qobject_cast<QWidget*>(table.value("target").value<QObject*>());
                }
                if ((context->hasActivated_ || context->property("la_explicit_table_context").toBool()) && AccessFormPreview::databaseWindowActive()) return nullptr;
                auto* document=activePreviewDocument();
                if (!context->opened_ || !document || document->closed_ || document->openCancelled_
                    || document->db_.connectionName()!=connection || document->db_.databaseName()!=database) document=context;
                if(document->db_.connectionName()!=connection || document->db_.databaseName()!=database) return nullptr;
                auto* focus=QApplication::focusWidget(); auto* parent=focus;
                while(parent && parent!=document) parent=parent->parentWidget();
                return parent ? focus : nullptr;
            });
    }
    void openFormArguments(const std::vector<linaccess::VbaValue>& args) override {
        const auto request=linaccess::nativeFormOpenArguments(args);
        preview_.openOtherForm(QString::fromStdString(request.name),QString::fromStdString(request.where),request.openArgs ? std::optional<QString>(QString::fromStdString(*request.openArgs)) : std::nullopt,request.windowMode,request.dataMode,request.namedFilter,request.view);
    }
    void openForm(std::string_view name) override {
        preview_.openOtherForm(QString::fromUtf8(name.data(), name.size()));
    }
private:
    AccessFormPreview& commandDocument() {
        if (usesActiveTableContext() && AccessFormPreview::databaseWindowActive()) throw linaccess::VbaRuntimeError(2046,"Record command requires an active native document");
        auto* document=activePreviewDocument();
        if ((preview_.opened_ || usesActiveTableContext()) && document && !document->closed_ && !document->openCancelled_
            && document->db_.connectionName()==preview_.db_.connectionName() && document->db_.databaseName()==preview_.db_.databaseName()) return *document;
        if(usesActiveTableContext() && preview_.isHidden()) throw linaccess::VbaRuntimeError(2046,"Record command requires an active native document");
        return preview_;
    }
    AccessFormPreview& datasheetCommandDocument() {
        auto& document=commandDocument();
        if(auto* child=document.focusedReadOnlyDatasheetChild(QApplication::focusWidget()))return *child;
        return document;
    }
    std::shared_ptr<linaccess::VbaObject> documentCollection(bool reports) {
        // Access's global Forms/Reports collection is project-scoped. A
        // live procedure may close its own form and continue to address a
        // different open document. Keep Me and individually retained
        // closed-document wrappers invalid; do not make a new invocation
        // on an already closed host a usable project context.
        if(beganLive_ && preview_.closed_ && !preview_.openCancelled_ && !moduleScopes_.empty()) {
            if(!preview_.db_.isOpen() || preview_.db_.databaseName()!=observationDatabase_
                || preview_.db_.connectionName()!=observationConnection_
                || (hadProjectOwner_ && (!projectOwner_ || projectOwner_->property("la_project_generation").toULongLong()!=projectGeneration_)))
                throw linaccess::VbaRuntimeError(3420,"VBA project closed during document procedure");
            return nativeProjectDocuments(preview_.db_,hadProjectOwner_ ? static_cast<QObject*>(projectOwner_.data()) : &preview_,reports);
        }
        return reports ? makePreviewReportsObject(preview_) : makePreviewFormsObject(preview_);
    }
    std::vector<bool> moduleScopes_;
    bool datasheetViewProperty(const QString& key) const {
        return preview_.layout_.kind==linaccess::AccessDocumentKind::Form&&
            (key=="rowheight"||key=="currentview"||key=="defaultview"||key=="viewsallowed");
    }
    static bool windowGeometryProperty(const QString& key) {
        return key=="width"||key=="currentsectionleft"||key=="currentsectiontop"||key=="insidewidth"||key=="insideheight"||key=="windowleft"||key=="windowtop"||key=="windowwidth"||key=="windowheight";
    }
    bool recordProperty(std::string_view name) const {
        const auto key=QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        return windowGeometryProperty(key)||datasheetViewProperty(key)||key=="ondblclick" || key=="onundo" || key=="onerror" || key=="recordsource" || key=="recordsettype" || key=="page" || key=="pages" || key=="newrecord" || key=="dataentry" || key=="modal" || key=="popup" || key=="openargs" || key=="currentrecord" || key=="orderby" || key=="orderbyon";
    }
    bool instanceScope() const { return moduleScopes_.empty() || moduleScopes_.back(); }
    void requireInstance() const { if (!instanceScope()) throw linaccess::VbaRuntimeError(438,"Me is unavailable in a standard module"); }
    AccessFormPreview& preview_;
    QString observationDatabase_,observationConnection_;
    bool beganLive_{},hadProjectOwner_{};
    QPointer<QMainWindow> projectOwner_;
    qulonglong projectGeneration_{};
    std::optional<int> aggregateRow_;
};

void enterNativeUiExecution() {++nativeExecutionDepth();}
void leaveNativeUiExecution() noexcept {--nativeExecutionDepth();disposeClosedForms();}

linaccess::VbaValue invokeNativePreviewCommand(AccessFormPreview& preview,std::string_view name,const std::vector<linaccess::VbaValue>& arguments) {
    ++nativeExecutionDepth();const auto unwind=qScopeGuard([] {--nativeExecutionDepth();disposeClosedForms();});
    return makePreviewApplicationObject(preview)->member("DoCmd",{}).object->member(name,arguments);
}

void runNativeMacroKeys(AccessFormPreview& preview,const std::vector<linaccess::VbaValue>& arguments) {
    enterNativeUiExecution();
    const auto unwind=qScopeGuard([] {leaveNativeUiExecution();});
    PreviewVbaHost(preview).macroKeys(arguments);
}

void runNativeMacroSetValue(AccessFormPreview& preview,const std::vector<linaccess::VbaValue>& arguments) {
    enterNativeUiExecution();const auto unwind=qScopeGuard([] {leaveNativeUiExecution();});const QPointer<AccessFormPreview> owner=&preview;PreviewVbaHost host(preview);
    linaccess::nativeMacroSetValue(host,arguments,[owner] {if(!owner) throw linaccess::VbaRuntimeError(2450,"SetValue context is closed");(void)makePreviewFormObject(*owner)->member("Name",{});});
}

void runNativeMacroFunction(AccessFormPreview& preview,const std::string& expression) {
    ++nativeExecutionDepth();
    const auto unwind=qScopeGuard([] {--nativeExecutionDepth();disposeClosedForms();});
    PreviewVbaHost host(preview); host.runMacroFunction(expression);
}

linaccess::VbaValue runNativeApplicationProcedure(AccessFormPreview& preview,const std::vector<linaccess::VbaValue>& arguments) {
    ++nativeExecutionDepth();
    const auto unwind=qScopeGuard([] {--nativeExecutionDepth();disposeClosedForms();});
    PreviewVbaHost host(preview);
    return linaccess::runPublicStandardProcedure(host,arguments);
}

linaccess::VbaValue dispatchPreviewDocumentCommand(AccessFormPreview& preview,std::string_view command,const std::vector<linaccess::VbaValue>& actuals) {
    using linaccess::VbaRuntimeError; using linaccess::VbaValue;
    ++nativeExecutionDepth();
    const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    std::vector<VbaValue> args;
    for (const auto& actual:actuals) {
        auto value=linaccess::scalarVbaValue(actual);
        if (value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null document command argument");
        args.push_back(std::move(value));
    }
    const auto number=[](const VbaValue& value) {
        const auto result=linaccess::sqlFieldValue(value,"INTEGER").toLongLong();
        if (result<std::numeric_limits<std::int32_t>::min() || result>std::numeric_limits<std::int32_t>::max()) throw VbaRuntimeError(6,"Document command argument overflow");
        return static_cast<int>(result);
    };
    PreviewVbaHost host(preview);
    if(command=="sendkeys") {
        if(args.empty() || args.size()>2 || args[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"SendKeys argument count invalid");
        const bool wait=args.size()>1 && args[1].kind!=VbaValue::Kind::Missing ? linaccess::coerceVbaModuleValue(args[1],"boolean").boolean : false;
        host.sendKeys(args[0].asText(),wait); return {};
    }
    if(command=="save"){host.saveFormLayout(linaccess::nativeFormSaveArguments(args));return {};}
    if(command=="findnext"){if(!args.empty())throw VbaRuntimeError(450,"FindNext takes no arguments");if(!host.findTableRequest({{"repeat",true}}))host.repeatFind(true);return {};}
    if(command=="findrecord") {
        const auto request=linaccess::nativeFindRecordArguments(args);
        if(!host.findTableRecord(request.sought,request.match,request.sensitive,request.first,request.direction,request.formatted,request.all)) host.findFormRecord(request.sought,request.match,request.sensitive,request.first,request.direction,request.formatted,request.all);
        return {};
    }
    if(command=="selectobject") {
        if(args.empty() || args.size()>3 || args[0].kind==VbaValue::Kind::Empty) throw VbaRuntimeError(450,"SelectObject argument count invalid");
        const auto name=args.size()>1 && args[1].kind!=VbaValue::Kind::Empty ? QString::fromStdString(args[1].asText()) : QString{};
        const bool inDatabase=args.size()>2 && args[2].kind!=VbaValue::Kind::Empty ? linaccess::coerceVbaModuleValue(args[2],"boolean").boolean : false;
        host.selectObject(number(args[0]),name,inDatabase); return {};
    }
    if (command=="domenuitem") {
        if (args.size()<3 || args.size()>5) throw VbaRuntimeError(450,"DoMenuItem argument count invalid");
        for (std::size_t i=0;i<3;++i) if (args[i].kind==VbaValue::Kind::Empty) throw VbaRuntimeError(450,"DoMenuItem required argument omitted");
        const int version=args.size()==5 && args[4].kind!=VbaValue::Kind::Empty ? number(args[4]) : 11;
        if (version!=70 || number(args[0])!=0 || number(args[1])!=1 || (args.size()>3 && args[3].kind!=VbaValue::Kind::Empty))
            throw VbaRuntimeError(3251,"Legacy menu context unsupported");
        if (number(args[2])==8) host.selectCurrentRecord();
        else if (number(args[2])==6) host.deleteCurrentRecord();
        else if (number(args[2])==2) host.copyCurrentRecord();
        else if (number(args[2])==5) host.pasteAppendRecord();
        else throw VbaRuntimeError(3251,"Legacy menu action unsupported");
        return {};
    }
    if (command=="runsql") {
        if (args.empty() || args.size()>2) throw VbaRuntimeError(450,"RunSQL argument count invalid");
        const bool useTransaction=args.size()<2 || args[1].kind==VbaValue::Kind::Empty
            ? true : coerceVbaModuleValue(scalarVbaValue(args[1]),"boolean").boolean;
        const auto statement=scalarVbaValue(args[0]);
        if(statement.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null RunSQL statement");
        host.runSql(statement.asText(),useTransaction); return {};
    }
    if (command=="runcommand") {
        if (args.size()!=1) throw VbaRuntimeError(450,"RunCommand requires one command");
        const auto code=number(args[0]);
        if(host.tableCommand(code)) return {};
        if(code==20)host.saveFormLayout({});
        else if(code==79||code==80||code==116||code==117)host.formatFormDatasheet(code);
        else if (code==281 || code==282) host.switchFormView(code==282?2:0);
        else if (code==18) host.refreshRecords();
        else if (code==28) host.gotoRecord(5);
        else if (code==29) host.replaceRecords();
        else if (code==30) host.findRecords();
        else if (code==341) host.repeatFind();
        else if (code==179) host.zoomField();
        else if(code==163 || code==164) host.sortRecords(code==164);
        else if (code>=65 && code<=68) { const int actions[]{1,0,2,3}; host.gotoRecord(actions[code-65]); }
        else if (code==97) host.saveRecord();
        else if (code==50) host.selectCurrentRecord();
        else if (code==109) host.selectAllFormRecords();
        else if (code==223) host.deleteCurrentRecord();
        else if (code==189) host.cutSelectedText();
        else if (code==190) host.copyCurrentRecord();
        else if (code==191) host.pasteCurrentRectangle();
        else if (code==292) host.undoDatasheetRecord();
        else if (code==99||code==207||code==208||code==277||code==93||code==144) host.filterDatasheetSelection(code);
        else if (code==38) host.pasteAppendRecord();
        else throw VbaRuntimeError(3251,"RunCommand option unsupported");
        return {};
    }
    if (command=="maximize" || command=="minimize" || command=="restore") {
        if (!args.empty()) throw VbaRuntimeError(450,"Window command takes no arguments");
        if(command=="maximize") host.maximizeForm();
        else if(command=="minimize") host.minimizeForm();
        else host.restoreForm();
        return {};
    }
    if (command=="requery") {
        if (args.size()>1) throw VbaRuntimeError(450,"Requery argument count invalid");
        if (!args.empty() && args[0].kind!=VbaValue::Kind::Empty && !args[0].asText().empty()) host.requeryNamedControl(args[0].asText());
        else host.requery();
        return {};
    }
    if (command=="gotorecord") {
        host.gotoRecord(linaccess::nativeGoToRecordArguments(args));
        return {};
    }
    throw VbaRuntimeError(438,"Document command unsupported");
}

AccessFormPreview::AccessFormPreview(QString formName, const QByteArray& source,
                                     const QByteArray& vbaSource, QSqlDatabase database,
                                     QWidget* parent,bool embedded,QString whereCondition,std::optional<QString> openArgs,int windowMode,int dataMode,std::optional<QString> recordSourceOverride,std::optional<linaccess::NativeDocumentParameters> recordParameters,std::function<void()> reportParameterPromptGuard,std::optional<linaccess::NativeLinkedSubform> linkedSubform,QString namedDocumentFilter,int requestedFormView)
    : AccessFormPreview(std::move(formName),source,vbaSource,std::move(database),parent,embedded,std::move(whereCondition),std::move(openArgs),windowMode,dataMode,std::move(recordSourceOverride),std::move(recordParameters),std::move(reportParameterPromptGuard),std::move(linkedSubform),std::move(namedDocumentFilter),requestedFormView,{}) {}

AccessFormPreview::AccessFormPreview(QString formName, const QByteArray& source,
                                     const QByteArray& vbaSource, QSqlDatabase database,
                                     QWidget* parent,bool embedded,QString whereCondition,std::optional<QString> openArgs,int windowMode,int dataMode,std::optional<QString> recordSourceOverride,std::optional<linaccess::NativeDocumentParameters> recordParameters,std::function<void()> reportParameterPromptGuard,std::optional<linaccess::NativeLinkedSubform> linkedSubform,QString namedDocumentFilter,int requestedFormView,const QByteArray& nativeReportDraftProof)
    : QDialog(parent), formName_(std::move(formName)),openArgs_(std::move(openArgs)),
      vba_(linaccess::decodeVbaSource(vbaSource)),
      layout_(linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(source))),
      db_(std::move(database)),recordParameters_(std::move(recordParameters)),linkedSubform_(std::move(linkedSubform)),reportManualParameters_(bool(reportParameterPromptGuard)) {
    linaccess::VbaExecutionScope executionScope;
    // Keep source-derived portable report geometry separate from the
    // stored native layout and any later manual page setup.
    if(layout_.kind==linaccess::AccessDocumentKind::Report) {
        auto selection=linaccess::parseAccessReportPrinterSelection(linaccess::decodeVbaSource(source));
        setProperty("la_access_source_report_printer",QVariant::fromValue(selection));
        // A saved native printer choice is design metadata of this exact
        // authored object, never a name-based replacement for imported data.
        try {
            const auto native=linaccess::loadNativeStoredReport(db_,formName_);
            if(native&&native->name==formName_&&native->layout==source&&native->code==vbaSource) {
                const auto row=linaccess::report_page_store::definition(db_,formName_);
                if(row) {
                    setProperty("la_native_report_printer_revision",row->raw);
                    if(const auto configured=linaccess::report_page_store::loadPrinter(db_,formName_)) {
                        selection=*configured;setProperty("la_native_report_printer_configured",true);
                    }
                }
            }
        } catch(const std::exception&) {
            if(property("la_native_report_printer_revision").isValid())selection={};
        }
        // A portable source layout can be shown without replacing its
        // old printer settings. Only an explicit saved native selection for
        // this exact source revision can enable the imported direct route.
        const auto sourcePage=linaccess::nativeImportedReportPageLayout(selection);
        if(sourcePage)setProperty("la_access_imported_page_layout",QVariant::fromValue(*sourcePage));
        if(!property("la_native_report_printer_revision").isValid()&&linaccess::importedReportPageReplacementEligible(layout_,selection)) {
            try {
                namespace store=linaccess::imported_report_page_store;
                if(const auto identity=store::identify(db_,formName_,source,vbaSource)) {
                    setProperty("la_imported_report_identity",QVariant::fromValue(*identity));
                    setProperty("la_imported_report_layout_source",source);
                    setProperty("la_imported_report_code_source",vbaSource);
                    if(const auto setting=store::load(db_,*identity)) {
                        setProperty("la_imported_report_page_revision",setting->raw);
                        setProperty("la_imported_report_chosen_layout",QVariant::fromValue(setting->layout));
                        selection=setting->printer;
                        setProperty("la_native_report_printer_configured",true);
                    }
                }
            } catch(const std::exception&) {
                setProperty("la_imported_report_page_error",true);
                selection={};
            }
        }
        // Retain the selected printer state of the opened report. Later
        // PrintOut must not re-read a changed same-named source definition.
        setProperty("la_access_opened_report_printer",QVariant::fromValue(selection));
    }
    if(requestedFormView!=-1&&(layout_.kind!=linaccess::AccessDocumentKind::Form||embedded||(requestedFormView!=0&&requestedFormView!=3)))
        throw linaccess::VbaRuntimeError(3251,"Unsupported runtime form opening view");
    openingFormView_=requestedFormView<0?layout_.defaultView:requestedFormView==3?2:layout_.defaultView==1?1:0;
    explicitDatasheetView_=requestedFormView==3;
    if(source.contains(linaccess::nativeConditionalDesignMarker)){
        // A native marker carries no executable rules by itself. Only
        // the exact saved native catalog revision can supply these rules.
        if(embedded||recordSourceOverride||linkedSubform_||layout_.kind!=linaccess::AccessDocumentKind::Form||openingFormView_!=0)
            throw linaccess::VbaRuntimeError(3251,"Native conditional design requires a standalone Form View");
        const auto revision=linaccess::findNativeDocument(db_,"form",formName_);
        if(!revision||revision->name!=formName_)throw linaccess::VbaRuntimeError(3420,"Native conditional design revision unavailable");
        const auto decoded=QJsonDocument::fromJson(revision->definition.toUtf8());
        if(!decoded.isObject())throw linaccess::VbaRuntimeError(3251,"Invalid native conditional design revision");
        const auto definition=decoded.object();
        const auto stored=linaccess::nativeStoredForm(revision->name,definition,db_);
        if(stored.layout!=source||stored.code!=vbaSource||linaccess::nativeConditionalDesign(definition.value("conditional_formats"),layout_).isEmpty())
            throw linaccess::VbaRuntimeError(3420,"Native conditional design revision changed");
        setProperty("la_native_conditional_rules",QJsonDocument(definition.value("conditional_formats").toObject()).toJson(QJsonDocument::Compact));
    }

    if(source.contains(linaccess::nativeReportConditionalDesignMarker)){
        if(embedded||linkedSubform_||layout_.kind!=linaccess::AccessDocumentKind::Report||!recordSourceOverride)
            throw linaccess::VbaRuntimeError(3251,"Native report conditional design requires exact saved report source");
        QByteArray definitionBytes=nativeReportDraftProof;
        if(definitionBytes.isEmpty()){
            const auto revision=linaccess::findNativeDocument(db_,"report",formName_);
            if(!revision||revision->name!=formName_)throw linaccess::VbaRuntimeError(3420,"Native report conditional design revision unavailable");
            definitionBytes=revision->definition.toUtf8();
        }else if(!reportParameterPromptGuard)throw linaccess::VbaRuntimeError(3251,"Native report draft requires designer revision guard");
        if(definitionBytes.size()>16*1024*1024)throw linaccess::VbaRuntimeError(3251,"Native report conditional design exceeds bound");
        const auto decoded=QJsonDocument::fromJson(definitionBytes);if(!decoded.isObject())throw linaccess::VbaRuntimeError(3251,"Invalid native report conditional design");
        const auto definition=decoded.object();const auto stored=linaccess::nativeStoredReport(formName_,definition,db_);
        if(stored.layout!=source||stored.code!=vbaSource||stored.recordSource!=*recordSourceOverride||linaccess::nativeConditionalDesign(definition.value("conditional_formats"),layout_,true).isEmpty())
            throw linaccess::VbaRuntimeError(3420,"Native report conditional revision or source changed");
        setProperty("la_native_report_conditional_rules",QJsonDocument(definition.value("conditional_formats").toObject()).toJson(QJsonDocument::Compact));
    }else if(!nativeReportDraftProof.isEmpty())throw linaccess::VbaRuntimeError(3251,"Unexpected native report draft proof");

    // A runtime layout may be saved only back to the exact native design
    // used to open this standalone, non-eventful, physical-table form.
    // Imported sources and other previews have no such save capability.
    if(!embedded&&!recordSourceOverride&&windowMode==0&&!layout_.popup&&!layout_.modal&&layout_.kind==linaccess::AccessDocumentKind::Form&&layout_.nativeAuthoredDatasheet&&layout_.events.isEmpty()&&
       db_.isOpen()&&db_.tables().contains("_la_objects",Qt::CaseInsensitive))try {
        const auto revision=linaccess::findNativeDocument(db_,"form",formName_);
        if(revision&&revision->name==formName_) {
            const auto definition=QJsonDocument::fromJson(revision->definition.toUtf8()).object();
            if(linaccess::nativeFormWritableTable(db_,definition.value("table").toString())&&linaccess::nativeFormLookupPhysicalSource(db_,definition.value("table").toString())) {
                const auto stored=linaccess::nativeStoredForm(revision->name,definition,db_);
                if(stored.layout==source&&stored.code==vbaSource) {
                    const auto baseline=nativeFormLayoutSnapshot(layout_,definition);
                    setProperty("la_native_layout_revision",revision->definition);
                    setProperty("la_native_layout_baseline",QJsonDocument(baseline).toJson(QJsonDocument::Compact));
                    setProperty("la_native_layout_db",db_.databaseName());
                }
            }
        }
    }catch(const std::exception&){/* The preview can still run without an independently proven design save. */}
    if (!recordSourceOverride) (void)linaccess::recoverReportGroupMetadata(layout_,db_,formName_,source);
    // A reference is bound to the exact imported source; a different
    // RecordSource or linked projection is not an independently proven view.
    if(!recordSourceOverride&&!linkedSubform_&&layout_.kind==linaccess::AccessDocumentKind::Form&&
       std::any_of(layout_.controls.cbegin(),layout_.controls.cend(),[](const auto& c){return c.conditionalFormatSeen;})) {
        if(linaccess::nativeConditionalReferenceFromProject(db_,source,"form",formName_)) {
            setProperty("la_conditional_reference_matched",true);
            if(requestedFormView==3)throw linaccess::VbaRuntimeError(3251,"Referenced conditional rules require supported Form View");
        }
    }
    if(!recordSourceOverride&&layout_.kind==linaccess::AccessDocumentKind::Report&&
       std::any_of(layout_.controls.cbegin(),layout_.controls.cend(),[](const auto& c){return c.conditionalFormatSeen;})) {
        if(linaccess::nativeConditionalReferenceFromProject(db_,source,"report",formName_))
            setProperty("la_conditional_report_source",source);
    }
    if (recordSourceOverride) layout_.recordSource=std::move(*recordSourceOverride);
    if(linkedSubform_) {
        if(!embedded || dataMode!=2 || layout_.kind!=linaccess::AccessDocumentKind::Form || layout_.recordSource.trimmed()!=linkedSubform_->childTable || recordParameters_ || layout_.nativeQueryUpdateOnly)throw linaccess::VbaRuntimeError(3251,"Invalid linked subform");
        if(linkedSubform_->editExisting) {
            if(!layout_.allowEdits || (linkedSubform_->addNew && !layout_.allowAdditions) || (linkedSubform_->deleteExisting && !layout_.allowDeletions) || layout_.recordsetType!=0 || linkedSubform_->querySource.isEmpty())throw linaccess::VbaRuntimeError(3251,"Linked child does not permit existing row editing");
            // The existing checked single-table query path already enforces
            // exact parameter membership and transactional old-row guards.
            layout_.recordSource=linkedSubform_->querySource;layout_.nativeQueryUpdateOnly=true;layout_.nativeQueryFullWrites=false;
            const auto plan=linaccess::compileAccessQuery(layout_.recordSource);
            QMap<QString,QVariant> parameters;for(const auto& pair:linkedSubform_->pairs)parameters.insert(pair.parameter,QVariant{});
            recordParameters_=linaccess::NativeDocumentParameters{plan.source,parameters};
        } else layout_.recordsetType=2;
        layout_.dataEntry=false;
    }
    if(reportParameterPromptGuard && (layout_.kind!=linaccess::AccessDocumentKind::Report || recordParameters_))
        throw linaccess::VbaRuntimeError(3251,"Deferred manual parameters require an unbound report prompt");
    const auto stopped=[&] {
        if(!linaccess::vbaExecutionStopRequested()) return false;
        openCancelled_=true; return true;
    };
    if(stopped()) return;
    if(windowMode<0 || windowMode>3) throw linaccess::VbaRuntimeError(3251,"Native window mode is not implemented");
    if(dataMode<-1 || dataMode>2) throw linaccess::VbaRuntimeError(3251,"Native data mode is not implemented");
    if(dataMode!=-1 && layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(3251,"DataMode requires a form");
    if(dataMode==0) { layout_.dataEntry=true; layout_.allowAdditions=true; }
    if(dataMode==1 || dataMode==2) {
        if(layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(3251,"DataMode requires a form");
        if(dataMode==1) layout_.dataEntry=false;
        layout_.allowEdits=dataMode==1; layout_.allowAdditions=dataMode==1; layout_.allowDeletions=dataMode==1;
    }
    if(linkedSubform_) {layout_.allowEdits=linkedSubform_->editExisting;layout_.allowAdditions=false;layout_.allowDeletions=false;layout_.dataEntry=false;}
    if(!linkedSubform_&&!recordSourceOverride&&!recordParameters_&&whereCondition.trimmed().isEmpty()&&
       namedDocumentFilter.trimmed().isEmpty()&&dataMode!=0&&!layout_.nativeQueryUpdateOnly&&
       layout_.kind==linaccess::AccessDocumentKind::Form&&(layout_.defaultView==2||openingFormView_==2)&&layout_.recordsetType==0&&
       (layout_.allowEdits||layout_.allowAdditions||layout_.allowDeletions)&&
       !layout_.dataEntry&&!layout_.filterOnLoad&&!layout_.orderByOnLoad&&vbaSource.trimmed().isEmpty()&&
       layout_.recordSource.trimmed().startsWith("SELECT",Qt::CaseInsensitive)) {
        try {
            const auto proof=linaccess::nativeFormQueryWriteProof(db_,layout_.recordSource.trimmed());
            if(partialDatasheetProjection(db_,proof)) {
                const auto types=linaccess::sqliteColumnTypes(db_,proof.table);
                const auto generated=linaccess::generatedAccessColumns(db_,proof.table);
                if(formDatasheetColumns(layout_,proof.visibleFields,types,{},false,false,true,generated,true,2,false,formDatasheetDecimalShapes(db_,proof.table,types,true))) {
                    partialDatasheetQuery_=true;
                    layout_.nativeQueryUpdateOnly=true;
                }
            }
        } catch(const std::exception&) {} // retain the established non-writing path
    }
    if(layout_.nativeQueryFullWrites && !layout_.nativeQueryUpdateOnly) throw linaccess::VbaRuntimeError(3251,"Missing native query edit proof");
    if(layout_.nativeQueryUpdateOnly && !layout_.nativeQueryFullWrites && !partialDatasheetQuery_ && (layout_.allowAdditions || layout_.allowDeletions || layout_.dataEntry))
        throw linaccess::VbaRuntimeError(3251,"Native query form supports existing-row updates only");
    if(layout_.dataEntry && layout_.recordsetType==2) throw linaccess::VbaRuntimeError(3251,"Snapshot does not support DataEntry");
    if(layout_.dataEntry && layout_.allowAdditions && !layout_.recordSource.trimmed().isEmpty()
        && (layout_.kind!=linaccess::AccessDocumentKind::Form || (!layout_.nativeQueryFullWrites && !linaccess::nativeFormWritableTable(db_,layout_.recordSource.trimmed()))))
        throw linaccess::VbaRuntimeError(3251,"Native DataEntry requires a direct table source");
    nativeDialog_=windowMode==3;
    if(nativeDialog_) { layout_.modal=true; layout_.popup=true; }
    static quint64 nextWindowSequence=0;
    windowSequence_=++nextWindowSequence;
    static thread_local QStringList constructionStack;
    const auto identity=db_.connectionName()+QChar(0x1f)+formName_.toCaseFolded();
    if (constructionStack.contains(identity) || constructionStack.size()>=16)
        throw linaccess::VbaRuntimeError(2455,"Recursive subform source");
    QScopedValueRollback<QStringList> constructionGuard(constructionStack);
    constructionStack.append(identity);
    if (embedded) setWindowFlags(Qt::Widget);
    else {
        // Access's saved chrome is independent of Modal/PopUp, explicit
        // DoCmd.Close, and programmatic window movement. Qt exposes the
        // requested system decorations; the compositor controls their
        // exact rendering (including hidden vs. disabled Close).
        auto flags=windowFlags();
        flags|=Qt::CustomizeWindowHint;
        flags.setFlag(Qt::FramelessWindowHint,layout_.windowBorderStyle==0);
        const bool title=layout_.windowBorderStyle!=0;
        const bool box=title&&layout_.controlBox;
        const bool minmax=box&&layout_.windowBorderStyle!=3;
        flags.setFlag(Qt::WindowTitleHint,title);
        flags.setFlag(Qt::WindowSystemMenuHint,box);
        flags.setFlag(Qt::WindowCloseButtonHint,box&&layout_.closeButton);
        flags.setFlag(Qt::WindowMinimizeButtonHint,minmax&&(layout_.minMaxButtons&1));
        flags.setFlag(Qt::WindowMaximizeButtonHint,minmax&&(layout_.minMaxButtons&2));
        flags.setFlag(Qt::WindowContextHelpButtonHint,false);
        setWindowFlags(flags);
        if(layout_.modal)setWindowModality(Qt::ApplicationModal);
    }
    filter_=whereCondition.trimmed().isEmpty() ? layout_.filter : whereCondition;
    filterOn_=whereCondition.trimmed().isEmpty() ? layout_.filterOnLoad && !filter_.trimmed().isEmpty() : true;
    orderBy_=layout_.orderBy; orderByOn_=layout_.orderByOnLoad && !orderBy_.trimmed().isEmpty();
    // A named Current macro can target its own window (MoveSize). For a
    // normal project window, wait for the same activation boundary used
    // by OnActivate. The caller must not remain the active document here.
    const auto currentBinding=layout_.events.value("oncurrent").trimmed();
    const bool currentMacro=windowMode==0 && qobject_cast<QMainWindow*>(parentWidget())
        && !currentBinding.isEmpty() && !eventProcedure(currentBinding) && !currentBinding.startsWith('=');
    initialCurrentDeferred_=(!embedded && windowMode!=1 && (currentMacro || !layout_.events.value("onactivate").trimmed().isEmpty())) || (linkedSubform_ && linkedSubform_->currentEvent);
    if (db_.isOpen()) connectPreviewSqlObjects(db_);
    if(!namedDocumentFilter.trimmed().isEmpty()) {
        if(embedded || reportParameterPromptGuard || recordParameters_ || linkedSubform_)
            throw linaccess::VbaRuntimeError(3251,"Caller-named filters require a fresh unparameterized document");
        auto proof=prepareDocumentNamedFilter(namedDocumentFilter,whereCondition.trimmed(),true);
        filter_=proof.filter;filterOn_=true;pendingNamedFilter_=std::move(proof);
    }
    static qlonglong openingSequence = 0;
    setProperty("la_form_open_order",++openingSequence);
    const bool queryViewsReady = linaccess::installAccessQueryViews(db_) >= 0;
    setWindowTitle((layout_.caption.isEmpty() ? formName_ : layout_.caption) + " — LinAccess");
    setProperty("la_access_tag",layout_.tag);
    resize(950, 720);
    // AutoResize=False uses a previously saved size. Only a complete,
    // positive explicit SaveAsText window rectangle can supply this
    // opening size; omitted coordinates are not treated as zero.
    if(!embedded&&!layout_.autoResize&&layout_.windowLeft&&layout_.windowTop&&layout_.windowRight&&layout_.windowBottom) {
        const auto w=qint64(*layout_.windowRight)-*layout_.windowLeft;
        const auto h=qint64(*layout_.windowBottom)-*layout_.windowTop;
        if(w>0&&h>0&&w<=32767&&h<=32767)resize(pixels(static_cast<int>(w)),pixels(static_cast<int>(h)));
    }
    // Access 2003 AutoCenter is opening geometry, not an ongoing
    // constraint. Only a known application/project window establishes the
    // coordinate reference; embedded forms keep their parent's layout.
    // Apply before original Open/Load/Current code can explicitly move it.
    if(!embedded && layout_.autoCenter) {
        for(auto* ancestor=parentWidget();ancestor;ancestor=ancestor->parentWidget()) {
            if(auto* project=qobject_cast<QMainWindow*>(ancestor)) {
                const auto center=project->mapToGlobal(project->rect().center());
                move(center-QPoint(width()/2,height()/2));break;
            }
        }
    }
    auto* outer = new QVBoxLayout(this);
    if (layout_.kind==linaccess::AccessDocumentKind::Report) buildPrintToolbar(outer);
    auto* controls = new QHBoxLayout();
    auto* recordLabel=new QLabel("Datensatz",this);
    recordLabel->setObjectName("access-record-selector-label");controls->addWidget(recordLabel);
    recordSelector_ = new QComboBox(this);
    recordSelector_->setObjectName("access-record-selector");
    recordSelector_->installEventFilter(this);
    controls->addWidget(recordSelector_, 1);
    // Keep the record navigator compact without hiding filter controls or
    // forcing a narrow Access form to exceed its requested window width.
    recordSelector_->setAccessibleName("Datensatz auswählen");
    auto* filters = new QHBoxLayout();
    filterEditor_=new QLineEdit(this); filterEditor_->setObjectName("access-filter");
    filterEditor_->setPlaceholderText("Bedingung eingeben"); filterEditor_->setAccessibleName("Filterbedingung"); filterEditor_->setText(filter_);
    filters->addWidget(filterEditor_,1);
    filterToggle_=new QCheckBox("Filter aktiv",this); filterToggle_->setObjectName("access-filter-on"); filterToggle_->setChecked(filterOn_);
    filters->addWidget(filterToggle_);
    applyUserFilterPolicy();
    auto* save = new QPushButton("Datensatz speichern", this);
    save->setObjectName("access-save-record");
    controls->addWidget(save);
    if(layout_.kind==linaccess::AccessDocumentKind::Form && !embedded) {
        auto* refresh=new QToolButton(this);refresh->setObjectName("access-refresh-records");
        refresh->setIcon(style()->standardIcon(QStyle::SP_BrowserReload));
        refresh->setAccessibleName("Aktuelle Datensätze aktualisieren");
        refresh->setToolTip("Aktuelle Datensätze aktualisieren (ohne neue Datensätze)");
        refresh->setFocusPolicy(Qt::NoFocus);refresh->setEnabled(false);controls->addWidget(refresh);
        connect(refresh,&QToolButton::clicked,this,[this]{
            ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
            try{refreshExistingRecords();if(status_&&!closed_&&!openCancelled_)status_->setText("Aktuelle Datensätze aktualisiert.");}
            catch(const linaccess::VbaRuntimeError& error){
                if(!status_)return;
                const auto message=error.number==2501?QString("Zuerst den Datensatz speichern oder Änderungen rückgängig machen."):
                    (error.number==3167||error.number==3420)?QString("Datenquelle geändert. Abfrage erneut laden (Requery)."):
                    QString("Aktualisierung nicht durchgeführt (%1).").arg(error.number);
                status_->setText(message);
            }
            catch(const std::exception&){if(status_)status_->setText("Aktualisierung nicht durchgeführt.");}
        });
    }
    if(linkedSubform_ && linkedSubform_->deleteExisting) {
        auto* remove=new QPushButton("Datensatz löschen",this);remove->setObjectName("access-linked-delete-record");remove->setEnabled(false);controls->addWidget(remove);
        connect(remove,&QPushButton::clicked,this,[this]{try{deleteCurrentRecord();}catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText("Löschen nicht durchgeführt ("+QString::number(error.number)+").");}});
    }
    outer->addLayout(controls);
    outer->addLayout(filters);

    auto* scroll = new QScrollArea(this);
    scroll->setObjectName("access-form-scroll-area");
    scroll->setWidgetResizable(false);
    QVector<QPair<QRect,QColor>> sectionBackgrounds;
    for (auto it=layout_.sectionBackColors.cbegin();it!=layout_.sectionBackColors.cend();++it) {
        if (!layout_.sectionOffsets.contains(it.key()) || layout_.sectionHeights.value(it.key())<=0) continue;
        const int top=qRound(layout_.sectionOffsets.value(it.key())/15.0);
        const int bottom=qRound((layout_.sectionOffsets.value(it.key())+layout_.sectionHeights.value(it.key()))/15.0);
        sectionBackgrounds.append({QRect(0,top,0,bottom-top),resolveOleColor(it.value())});
    }
    auto* canvas = new AccessSectionCanvas(pixels(layout_.width),std::move(sectionBackgrounds),scroll);
    canvas->setObjectName("access-form-canvas");
    if(layout_.kind==linaccess::AccessDocumentKind::Form)canvas->installEventFilter(this);
    canvas->setAutoFillBackground(true);
    canvas->setBackgroundRole(QPalette::Window);
    if (layout_.kind==linaccess::AccessDocumentKind::Report) {
        auto canvasPalette=canvas->palette();
        canvasPalette.setColor(QPalette::Window,Qt::white);
        canvas->setPalette(canvasPalette);
    }
    canvas->setFixedSize(qBound(400, pixels(layout_.width) + 70, 3500),
                         qBound(250, pixels(layout_.height) + 90, 3500));
    buildControls(canvas);
    scroll->setWidget(canvas);
    if(layout_.kind==linaccess::AccessDocumentKind::Form) {
        auto* body=new QHBoxLayout;body->setSpacing(2);body->setObjectName("access-form-body");
        auto* marker=new QToolButton(this);marker->setObjectName("access-current-record-marker");
        marker->setAccessibleName("Aktuellen Datensatz markieren");marker->setFixedWidth(24);
        marker->setFocusPolicy(Qt::ClickFocus);marker->installEventFilter(this);
        body->addWidget(marker,0,Qt::AlignTop);body->addWidget(scroll,1);
        if(openingFormView_==2) buildFormDatasheet(body);
        if(openingFormView_==1) buildContinuousForm(body);
        outer->addLayout(body,1);
        connect(marker,&QToolButton::clicked,this,[this] {
            ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
            try{selectCurrentRecordForCommand();}catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText(QString("Datensatz nicht markiert (%1).").arg(error.number));}
        });
    }else outer->addWidget(scroll, 1);
    applyFormNavigationChrome();

    status_ = new QLabel(this);
    status_->setObjectName("access-record-status");status_->setTextFormat(Qt::PlainText);status_->setWordWrap(true);
    const auto applyFilter=[this] {
        if(linkedSubform_ || (layout_.kind==linaccess::AccessDocumentKind::Form && !layout_.allowFilters)) {
            const QSignalBlocker textBlocked(filterEditor_),toggleBlocked(filterToggle_);
            filterEditor_->setText(filter_);filterToggle_->setChecked(filterOn_);return;
        }
        try { setFilterState(filterEditor_->text(),filterToggle_->isChecked()); }
        catch(const linaccess::VbaRuntimeError& error) {
            const QSignalBlocker blocked(filterToggle_); filterToggle_->setChecked(filterOn_);
            status_->setText("Filter nicht angewendet ("+QString::number(error.number)+")");
        }
    };
    connect(filterToggle_,&QCheckBox::toggled,this,[applyFilter](bool) { applyFilter(); });
    connect(filterEditor_,&QLineEdit::editingFinished,this,applyFilter);
    outer->addWidget(status_);
    connect(recordSelector_, QOverload<int>::of(&QComboBox::currentIndexChanged),
            this, [this](int index) { selectRecord(index); });
    connect(save, &QPushButton::clicked, this, [this] { (void)saveRecord(); });
    if (layout_.kind==linaccess::AccessDocumentKind::Form) {
        formTimer_=new QTimer(this); formTimer_->setObjectName("access-form-timer");formTimer_->setTimerType(Qt::PreciseTimer);
        connect(formTimer_,&QTimer::timeout,this,[this] {
            if (!opened_ || closed_ || closing_ || openCancelled_ || timerDispatching_ || loading_
                || saving_ || navigating_ || recordCommandRunning_ || insertionEventRunning_) return;
            ++nativeExecutionDepth();
            const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
            QScopedValueRollback<bool> dispatching(timerDispatching_,true);
            (void)formEvent("OnTimer","Form_Timer");
        });
    }
    if (!queryViewsReady) {
        if(explicitDatasheetView_) throw linaccess::VbaRuntimeError(3251,"Requested Datasheet view source is unavailable");
        status_->setText("Abfrageansichten werden noch verwendet; andere Ansichten schließen und Formular erneut öffnen.");
        canvas->setEnabled(false); save->setEnabled(false); return;
    }
    const bool report = layout_.kind==linaccess::AccessDocumentKind::Report;
    if (!report) {
        loadRecords();
        if(property("la_conditional_reference_matched").toBool())recoverNativeConditionalFormats(source);
        if(property("la_native_conditional_rules").isValid())recoverAuthoredConditionalFormats();
        // An explicitly requested unsupported datasheet must not silently
        // open a normal form or execute its Open event in the wrong view.
        if(explicitDatasheetView_&&!property("la_form_datasheet_active").toBool())
            throw linaccess::VbaRuntimeError(dataSourceAvailable_?3251:(dataSourceErrorNumber_?dataSourceErrorNumber_:3251),"Requested Datasheet view is unavailable");
        if(openingFormView_==1&&!property("la_form_continuous_active").toBool()&&layout_.nativeAuthoredDatasheet)
            throw linaccess::VbaRuntimeError(dataSourceAvailable_?3251:(dataSourceErrorNumber_?dataSourceErrorNumber_:3251),"Requested native Continuous Forms view is unavailable");
        if((pendingNamedFilter_ || recordParameters_) && !dataSourceAvailable_)
            throw linaccess::VbaRuntimeError(dataSourceErrorNumber_ ? dataSourceErrorNumber_ : 3146,"Opening form source unavailable");
        verifyPendingNamedFilter();
        if(pendingNamedFilter_ && layout_.dataEntry && !dataEntryRecordsetSourceEligible())
            throw linaccess::VbaRuntimeError(3251,"Opening DataEntry named filter lacks a physical session proof");
    }
    for(const auto& control:layout_.controls)
        if(auto* list=dynamic_cast<AccessListBox*>(controls_.value(control.name.toCaseFolded()).data())) {
            if(linaccess::nativeRowSourceCallbackType(control.rowSourceType))continue;
            try { requeryControl(control.name.toUtf8().toStdString()); }
            catch(const std::exception& error) {
                const auto* typed=dynamic_cast<const linaccess::VbaRuntimeError*>(&error);
                const int number=typed ? typed->number : 5;
                list->setProperty("la_rows_error",number);
                list->setProperty("la_list_source_tooltip",list->toolTip());
                list->setToolTip("Listendaten nicht verfügbar ("+QString::number(number)+")");
                status_->setText(list->toolTip());
            }
        }
    if(stopped()) return;
    if(!report)verifyPendingNamedFilter();
    const auto outcome = formEvent("OnOpen","Form_Open");
    if(stopped()) return;
    if (outcome.cancelled) { openCancelled_ = true; return; }
    if(!report && pendingNamedFilter_) {
        if(failed(outcome))throw linaccess::VbaRuntimeError(outcome.errorNumber?outcome.errorNumber:3251,
            "Form_Open failed before named selection completed: "+outcome.explanation,outcome.errorSource,outcome.errorHelpFile,outcome.errorHelpContext);
        verifyPendingNamedFilter();
        if(!dataSourceAvailable_)throw linaccess::VbaRuntimeError(dataSourceErrorNumber_?dataSourceErrorNumber_:3146,"Opening form source unavailable");
        if(layout_.dataEntry && !dataEntryRecordsetSourceEligible())
            throw linaccess::VbaRuntimeError(3251,"Opening DataEntry named filter lost its physical session proof");
        pendingNamedFilter_.reset();
    }
    if (report) {
        // Access loads the report query after Report_Open. Resolve the final
        // source only now; Open can choose another query or cancel altogether.
        if(reportParameterPromptGuard) {
            if(failed(outcome)) throw linaccess::VbaRuntimeError(outcome.errorNumber?outcome.errorNumber:3251,"Report_Open failed before source loading");
            reportParameterPromptGuard();
            const auto finalSource=layout_.recordSource.trimmed();
            if(!finalSource.isEmpty()) {
                auto input=linaccess::promptNativeDocumentParameters(db_,finalSource,parentWidget(),reportParameterPromptGuard);
                if(input.cancelled || stopped()) {openCancelled_=true;return;}
                recordParameters_=std::move(input.parameters);
            }
            reportManualParameters_=false;
        }
        // A named filter applied by Report_Open is still just a prepared
        // physical predicate until the final record source is loaded.
        // Reconfirm after all user code and any manual parameter dialog.
        const bool namedOpeningFilter=pendingNamedFilter_.has_value();
        if(namedOpeningFilter) {
            if(failed(outcome)) throw linaccess::VbaRuntimeError(outcome.errorNumber?outcome.errorNumber:3251,"Report_Open failed before named filter loading");
            verifyPendingNamedFilter();
        }
        loadRecords();
        if((namedOpeningFilter || recordParameters_ || (reportParameterPromptGuard && !layout_.recordSource.trimmed().isEmpty())) && !dataSourceAvailable_)
            throw linaccess::VbaRuntimeError(dataSourceErrorNumber_ ? dataSourceErrorNumber_ : 3146,"Manual report source unavailable");
        pendingNamedFilter_.reset();
        if (dataSourceAvailable_ && recordRows_.isEmpty()) {
            const auto noData = formEvent("OnNoData","Report_NoData");
            if (noData.cancelled) { openCancelled_ = true; return; }
        }
    }
    (void)formEvent("OnLoad","Form_Load");
    if(stopped()) return;
    opened_ = true;
    if(!report)for(const auto& control:layout_.controls)
        if(linaccess::nativeRowSourceCallbackType(control.rowSourceType)&&dynamic_cast<AccessListBox*>(controls_.value(control.name.toCaseFolded()).data())){
            try{requeryControl(control.name.toStdString());}
            catch(const std::exception& error){if(status_)status_->setText(QString::fromUtf8(error.what()));}
        }
    if (!report && layout_.events.contains("onresize")) {
        dispatchFormResize();
        if (closed_ || stopped()) return;
    }
    if (nativeActivationPending_) activateDocument();
    if (!initialCurrentDeferred_) initialCurrent();
    if(stopped()) return;
    if (!report) setTimerInterval(layout_.timerInterval);
    else buildReportPageView(outer,scroll);
}

AccessFormPreview* AccessFormPreview::showDocument(linaccess::AccessDocumentKind kind,QString name,
    const QByteArray& source,const QByteArray& vba,QSqlDatabase database,QWidget* projectOwner,std::optional<QString> recordSourceOverride,std::function<void()> parameterPromptGuard) {
    if (closingProjects().contains(projectKey(database))) throw linaccess::VbaRuntimeError(2501,"Project is closing");
    ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    QPointer<AccessFormPreview> existing;
    for(auto* widget:QApplication::topLevelWidgets()) {
        auto* document=dynamic_cast<AccessFormPreview*>(widget);
        if(!document || !document->opened_ || document->closed_ || document->openCancelled_ || document->layout_.kind!=kind
            || document->db_.connectionName()!=database.connectionName() || document->db_.databaseName()!=database.databaseName()
            || document->formName_.compare(name,Qt::CaseInsensitive)!=0) continue;
        if(existing) throw linaccess::VbaRuntimeError(5,"Document target instance is ambiguous");
        existing=document;
    }
    if(existing) {
        if(existing->closing_) throw linaccess::VbaRuntimeError(2501,"Document is closing");
        existing->show(); existing->raise(); existing->activateWindow(); existing->activateDocument();
        return existing && !existing->closed_ ? existing.data() : nullptr;
    }
    const auto parsed=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(source));
    if(parsed.kind!=kind)
        throw linaccess::VbaRuntimeError(kind==linaccess::AccessDocumentKind::Report ? 2103 : 2102,"Document target kind mismatch");
    QWidget* owner=nullptr;
    for(auto* ancestor=projectOwner;ancestor;ancestor=ancestor->parentWidget())
        if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
    std::optional<linaccess::NativeDocumentParameters> parameters;
    if(parameterPromptGuard && kind==linaccess::AccessDocumentKind::Form) {
        parameterPromptGuard();
        const auto recordSource=recordSourceOverride.value_or(parsed.recordSource).trimmed();
        if(!recordSource.isEmpty() && (kind==linaccess::AccessDocumentKind::Report || !database.tables(QSql::Tables).contains(recordSource,Qt::CaseInsensitive))) {
            const auto result=linaccess::promptNativeDocumentParameters(database,recordSource,owner,parameterPromptGuard,parsed.nativeQueryUpdateOnly);
            if(result.cancelled)return nullptr;
            if(result.parameters && projectObjectLoaded(database,kind,name)) throw linaccess::VbaRuntimeError(3420,"Dokument wurde während der Parametereingabe geöffnet.");
            parameters=result.parameters;
        }
    }
    std::function<void()> deferredReportPrompt;
    if(parameterPromptGuard && kind==linaccess::AccessDocumentKind::Report) {
        deferredReportPrompt=[parameterPromptGuard,database,kind,name] {
            parameterPromptGuard();
            if(projectObjectLoaded(database,kind,name)) throw linaccess::VbaRuntimeError(3420,"Bericht wurde während des Öffnens bereits geöffnet.");
        };
        deferredReportPrompt();
    }
    auto document=std::make_unique<AccessFormPreview>(std::move(name),source,vba,std::move(database),owner,false,QString{},std::nullopt,0,-1,std::move(recordSourceOverride),std::move(parameters),std::move(deferredReportPrompt));
    if(document->openCancelled_ || document->closed_) return nullptr;
    document->show(); document->activateWindow(); document->activateDocument();
    if(document->openCancelled_ || document->closed_) return nullptr;
    QObject::connect(document.get(),&QDialog::finished,document.get(),[form=document.get()] { deferFormDisposal(form); });
    return document.release();
}

void AccessFormPreview::setTimerInterval(int interval) {
    if (layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"Timer requires a form");
    if (interval<0) throw linaccess::VbaRuntimeError(5,"Invalid TimerInterval");
    layout_.timerInterval=interval;
    if (!formTimer_) return;
    if (interval && opened_ && !closed_ && !openCancelled_) formTimer_->start(interval);
    else formTimer_->stop();
}

void AccessFormPreview::initialCurrent() {
    if (initialCurrentDispatched_ || closed_ || openCancelled_) return;
    initialCurrentDispatched_=true;
    const QPointer<AccessFormPreview> self=this;
    setProperty("la_initial_current",true);
    const auto restore=qScopeGuard([self]{if(self) self->setProperty("la_initial_current",QVariant{});});
    (void)formEvent("OnCurrent","Form_Current");
}

bool AccessFormPreview::event(QEvent* event) {
    const auto type=event->type();
    const auto result=QDialog::event(event);
    if (type==QEvent::Resize && layout_.events.contains("onresize")) dispatchFormResize();
    if(type==QEvent::Hide && isWindow() && isHidden() && opened_ && !closed_ && !closing_ && !openCancelled_ && activeDocument()==this) {
        ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
        activeDocument().clear();
        (void)formEvent("OnDeactivate","Form_Deactivate");
    }
    if (type==QEvent::WindowActivate && isWindow()) {
        nativeActivationPending_=true;
        if (opened_) activateDocument();
    }
    return result;
}

void AccessFormPreview::dispatchFormResize() {
    if (!opened_ || closing_ || closed_ || openCancelled_ || size()==lastFormResizeSize_) return;
    // Qt can deliver the opening geometry again when the form first becomes visible.
    lastFormResizeSize_=size();
    ++nativeExecutionDepth();
    const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    (void)formEvent("OnResize","Form_Resize");
}

bool AccessFormPreview::databaseWindowActive(QWidget* window) { return databaseWindowContext().window && (!window || databaseWindowContext().window==window); }

void AccessFormPreview::navigateDataRecord(QSqlDatabase database,QWidget* context,
    const linaccess::NativeGoToRecordArguments& request,AccessFormPreview* caller) {
    using linaccess::VbaRuntimeError;
    if(!database.isOpen()) throw VbaRuntimeError(3420,"GoToRecord project is closed");
    if(caller && (caller->closed_ || caller->openCancelled_)) throw VbaRuntimeError(2450,"GoToRecord caller is closed");
    if(closingProjects().contains(projectKey(database)) || (caller && caller->closing_))
        throw VbaRuntimeError(2501,"GoToRecord project or caller is closing");
    ++nativeExecutionDepth();
    const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    const QPointer<AccessFormPreview> invokingForm=caller;
    const bool projectContext=!caller || caller->hasActivated_ || caller->property("la_explicit_table_context").toBool();
    const auto& [type,name,action,offset]=request;
    if(type==0 || type==1 || (type==-1 && projectContext)) {
        auto* owner=context;
        while(owner && !qobject_cast<QMainWindow*>(owner)) owner=owner->parentWidget();
        QVariantMap result;
        bool invoked=false;
        const auto projectConnection=database.connectionName();
        if(type==1 && owner && owner->metaObject()->indexOfMethod("navigateQueryDocument(QString,int,int,QString)")>=0) {
            invoked=QMetaObject::invokeMethod(owner,"navigateQueryDocument",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),
                Q_ARG(QString,name),Q_ARG(int,action),Q_ARG(int,offset),Q_ARG(QString,projectConnection));
        } else if(type!=1 && owner && owner->metaObject()->indexOfMethod("navigateTableDocument(QString,int,int,bool,QString)")>=0) {
            const bool explicitTable=type==0;
            invoked=QMetaObject::invokeMethod(owner,"navigateTableDocument",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),
                Q_ARG(QString,name),Q_ARG(int,action),Q_ARG(int,offset),Q_ARG(bool,explicitTable),Q_ARG(QString,projectConnection));
        }
        if(const int error=result.value("error").toInt())
            throw VbaRuntimeError(error,result.value("description").toString().toStdString());
        if(invoked && result.value("handled").toBool()) {
            if(invokingForm && !invokingForm->closed_) invokingForm->setProperty("la_explicit_table_context",true);
            return;
        }
        if(type!=-1) throw VbaRuntimeError(3251,"Requested datasheet navigation is unavailable");
    }

    QPointer<AccessFormPreview> selected;
    if(!name.isEmpty()) {
        for(const auto& document:nativeLoadedProjectDocuments(database,context)) {
            if(!document || document->layout_.kind!=linaccess::AccessDocumentKind::Form
                || document->formName_.compare(name,Qt::CaseInsensitive)!=0) continue;
            if(selected) throw VbaRuntimeError(5,"GoToRecord form target is ambiguous");
            selected=document;
        }
        if(!selected) throw VbaRuntimeError(2450,"GoToRecord form is not open");
    } else {
        const auto active=activeDocument();
        if(active && !active->closed_ && !active->closing_ && !active->openCancelled_ && !active->isHidden()
            && projectKey(active->db_)==projectKey(database) && (!caller || caller->opened_ || projectContext)) {
            selected=active;
            // Only default acActiveDataObject navigation follows the
            // actual focused, proved read-only embedded datasheet. An
            // explicitly named form or acDataForm target keeps its scope.
            if(type==-1)if(auto* child=active->focusedReadOnlyDatasheetChild(QApplication::focusWidget()))selected=child;
        } else if(caller && !projectContext && (type==-1 || !caller->opened_)) {
            // Form initialization can issue a default command before the form takes focus.
            selected=invokingForm;
        }
        if(!selected || (type==2 && selected->layout_.kind!=linaccess::AccessDocumentKind::Form))
            throw VbaRuntimeError(2046,"GoToRecord requires an active data document of the requested type");
    }
    selected->navigateFormRecord(action,offset);
}

bool AccessFormPreview::projectObjectLoaded(const QSqlDatabase& database,linaccess::AccessDocumentKind kind,const QString& name) {
    if(!database.isOpen()) return false;
    const auto key=projectKey(database);
    for(auto* widget:QApplication::allWidgets()) {
        auto* document=dynamic_cast<AccessFormPreview*>(widget);
        if(document && document->opened_ && !document->closed_ && !document->openCancelled_
            && document->layout_.kind==kind && document->formName_.compare(name,Qt::CaseInsensitive)==0 && projectKey(document->db_)==key) {
            bool liveOwner=true;
            for(auto* parent=document->parentWidget();parent;parent=parent->parentWidget())
                if(auto* ancestor=dynamic_cast<AccessFormPreview*>(parent);ancestor && (ancestor->closed_ || ancestor->openCancelled_)) { liveOwner=false; break; }
            if(liveOwner) return true;
        }
    }
    return false;
}

QVector<QPointer<AccessFormPreview>> AccessFormPreview::projectDocuments(const QSqlDatabase& database) {
    QVector<QPointer<AccessFormPreview>> documents;
    if(!database.isOpen()) return documents;
    const auto key=projectKey(database);
    for(auto* widget:QApplication::topLevelWidgets()) {
        auto* candidate=dynamic_cast<AccessFormPreview*>(widget);
        if(candidate && candidate->opened_ && !candidate->closed_ && !candidate->closing_ && !candidate->openCancelled_
            && candidate->isVisible() && !candidate->isModal() && projectKey(candidate->db_)==key)
            documents.append(candidate);
    }
    std::sort(documents.begin(),documents.end(),[](const auto& left,const auto& right) { return left->windowSequence_<right->windowSequence_; });
    return documents;
}

bool AccessFormPreview::activateProjectDocument(QSqlDatabase database,QWidget* projectWindow,AccessFormPreview* target) {
    if(!database.isOpen() || !projectWindow || QApplication::activeModalWidget()) return false;
    const auto key=projectKey(database);
    if(closingProjects().contains(key)) return false;
    const QPointer<AccessFormPreview> source=activeDocument(),selected=target;
    const QPointer<QWidget> owner=projectWindow;
    const bool databaseTarget=target==nullptr;
    if(source && (projectKey(source->db_)!=key || source->closed_ || source->closing_)) return false;
    if(selected && !projectDocuments(database).contains(selected)) return false;
    ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    if(source && (!source->commitControls() || source->closed_ || activeDocument()!=source)) return false;
    if(!owner || !database.isOpen() || projectKey(database)!=key || closingProjects().contains(key) || QApplication::activeModalWidget()) return false;
    if(databaseTarget) {
        (void)QMetaObject::invokeMethod(owner,"focusDatabaseWindow",Qt::DirectConnection);
        return databaseWindowActive(owner);
    }
    if(!selected || !projectDocuments(database).contains(selected)) return false;
    if(selected->isMinimized()) selected->showNormal();
    selected->raise(); selected->activateWindow(); selected->activateDocument();
    if(!selected || activeDocument()!=selected || selected->closed_) return false;
    if(auto* focus=selected->focusWidget(); focus && focus->isEnabled()) focus->setFocus(Qt::ShortcutFocusReason);
    return true;
}

void AccessFormPreview::cycleProjectDocuments(QSqlDatabase database,QWidget* projectWindow,bool backwards,AccessFormPreview* current) {
    if(!database.isOpen() || !projectWindow || QApplication::activeModalWidget()) return;
    const auto key=projectKey(database);
    if(closingProjects().contains(key)) return;
    if(current && (projectKey(current->db_)!=key || current->closed_ || current->closing_ || activeDocument()!=current)) return;
    if(projectWindow->metaObject()->indexOfMethod("cycleDocument(bool)")>=0
        && QMetaObject::invokeMethod(projectWindow,"cycleDocument",Qt::DirectConnection,Q_ARG(bool,backwards))) return;
    auto documents=projectDocuments(database);
    documents.prepend(nullptr); // Database window, then native documents in creation order.
    const int index=current ? documents.indexOf(current) : 0;
    if(index<0) return;
    const auto targetIndex=(index+(backwards ? documents.size()-1 : 1))%documents.size();
    (void)activateProjectDocument(database,projectWindow,documents[targetIndex]);
}

void AccessFormPreview::activateDatabaseWindow(QSqlDatabase database,QWidget* window) {
    if (!window || !database.isOpen() || QApplication::activeModalWidget()) return;
    auto& context=databaseWindowContext();
    if(context.window==window && context.project==projectKey(database)) return;
    ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    context={window,projectKey(database)};
    const auto previous=activeDocument(); activeDocument().clear();
    if(previous && previous->opened_ && !previous->closed_ && !previous->openCancelled_)
        (void)previous->formEvent("OnDeactivate","Form_Deactivate");
}

void AccessFormPreview::activateDocument() {
    if (!opened_ || closed_ || closing_ || openCancelled_ || !isWindow() || isHidden()) return;
    hasActivated_=true;
    databaseWindowContext()={};
    auto& active=activeDocument();
    if (active==this) return;
    const auto previous=active;
    active=this;
    // Only an actual transition between Access documents deactivates the
    // preceding one. Qt WindowDeactivate also covers external applications
    // and message boxes; those do not constitute this Access event.
    if (previous && previous->opened_ && !previous->closed_ && !previous->openCancelled_)
        (void)previous->formEvent("OnDeactivate","Form_Deactivate");
    if (active!=this || closed_) return;
    (void)formEvent("OnActivate","Form_Activate");
    if (active==this && !closed_) initialCurrent();
}

bool AccessFormPreview::supportsControlFont(const linaccess::AccessVisualControl& control) {
    return (!control.locked || linaccess::nativeFormLockableControl(control.type,control.optionGroupIndex)) &&
        (control.type=="TextBox" || control.type=="Label" || control.type=="CommandButton"
         || control.type=="ComboBox" || control.type=="ListBox" || control.type=="CheckBox"
         || control.type=="OptionButton" || control.type=="ToggleButton");
}
void AccessFormPreview::applyControlFont(QWidget* widget,const linaccess::AccessVisualControl& control) {
    if (!supportsControlFont(control)) return;
    auto font=widget->font();
    font.setStyleName(QString{}); // Resolve the requested weight/italic rather than a retained named regular face.
    if (control.font.name) font.setFamily(*control.font.name);
    font.setPointSize(control.font.size.value_or(control.type=="CommandButton" ? 10 : 8));
    const auto weight=control.font.weight.value_or(400);
    font.setWeight(static_cast<QFont::Weight>(weight ? weight : QFont::Normal));
    font.setItalic(control.font.italic.value_or(false));
    font.setUnderline(control.font.underline.value_or(false));
    widget->setFont(font);
    // Qt's editable combo editor keeps its own explicit default font.
    if (auto* combo=qobject_cast<QComboBox*>(widget)) {
        if (combo->lineEdit()) combo->lineEdit()->setFont(font);
        combo->view()->setFont(font);
    }
}

QColor AccessFormPreview::resolveOleColor(qint32 color) {
    const auto bits=static_cast<quint32>(color);
    if (bits<=0x00ffffffU) return QColor(bits&255U,(bits>>8)&255U,(bits>>16)&255U);
    // These source system-color intents cover the original foreground and
    // background values. Resolve from the application palette, never
    // from a previously overridden instance palette.
    const auto native=QApplication::palette();
    if (bits==0x80000008U) return native.color(QPalette::Active,QPalette::Text);
    if (bits==0x80000012U) return native.color(QPalette::Active,QPalette::ButtonText);
    if (bits==0x80000005U) return native.color(QPalette::Active,QPalette::Base);
    if (bits==0x8000000fU) return native.color(QPalette::Active,QPalette::Button);
    throw linaccess::VbaRuntimeError(3251,"OLE color adapter is not implemented for this encoding");
}

void AccessFormPreview::applyForeColor(QWidget* widget,const linaccess::AccessVisualControl& control) {
    const bool formTextbox=(widget->property("la_access_form_textbox").toBool()&&control.type=="TextBox")||(widget->property("la_access_form_combobox").toBool()&&control.type=="ComboBox");
    if (!supportsControlFont(control) || (!control.foreColor&&!formTextbox)) return;
    const auto native=QApplication::palette();
    const auto color=control.foreColor?resolveOleColor(*control.foreColor):native.color(QPalette::Active,QPalette::Text);
    const auto apply=[&](QWidget* target) {
        target->ensurePolished();
        auto palette=target->palette();
        if(control.foreColor)for (const auto group:{QPalette::Active,QPalette::Inactive})
            for (const auto role:{QPalette::Text,QPalette::WindowText,QPalette::ButtonText}) palette.setColor(group,role,color);
        // Access 2003's Enabled=No, Locked=Yes textbox cannot receive
        // focus but retains normal text appearance. Qt otherwise dims it.
        if(formTextbox)for(const auto role:{QPalette::Text,QPalette::WindowText,QPalette::ButtonText})
            palette.setColor(QPalette::Disabled,role,!control.enabled&&control.locked?color:native.color(QPalette::Disabled,role));
        target->setPalette(palette);
    };
    apply(widget);
    if (auto* combo=qobject_cast<QComboBox*>(widget)) {
        if (combo->lineEdit()) apply(combo->lineEdit());
        if (combo->view()) apply(combo->view());
    }
}

void AccessFormPreview::applyControlBackground(QWidget* widget,const linaccess::AccessVisualControl& control) {
    if(control.type=="ComboBox"&&widget->property("la_access_form_combobox").toBool()){
        if(auto* combo=qobject_cast<QComboBox*>(widget)){
            const auto background=control.backColor?resolveOleColor(*control.backColor):QApplication::palette().color(QPalette::Active,QPalette::Base);
            const auto apply=[&](QWidget* target){if(!target)return;target->ensurePolished();auto palette=target->palette();
                for(const auto group:{QPalette::Active,QPalette::Inactive})palette.setColor(group,QPalette::Base,background);
                palette.setColor(QPalette::Disabled,QPalette::Base,!control.enabled&&control.locked?background:QApplication::palette().color(QPalette::Disabled,QPalette::Base));target->setPalette(palette);};
            apply(combo);apply(combo->lineEdit());return;
        }
    }
    if (!supportsTextAlignment(control)) return;
    widget->ensurePolished();
    const auto role=control.type=="TextBox" ? QPalette::Base : QPalette::Window;
    const auto background=control.backColor ? resolveOleColor(*control.backColor) : QApplication::palette().color(QPalette::Active,role);
    auto palette=widget->palette();
    for(const auto group:{QPalette::Active,QPalette::Inactive}) palette.setColor(group,role,control.backStyle==0 ? QColor(Qt::transparent) : background);
    if(widget->property("la_access_form_textbox").toBool()&&control.type=="TextBox")
        palette.setColor(QPalette::Disabled,role,!control.enabled&&control.locked?(control.backStyle==0?QColor(Qt::transparent):background):QApplication::palette().color(QPalette::Disabled,role));
    widget->setPalette(palette);
    if (auto* label=qobject_cast<QLabel*>(widget)) label->setAutoFillBackground(control.backStyle==1);
}

bool AccessFormPreview::supportsTextAlignment(const linaccess::AccessVisualControl& control) {
    return control.type=="TextBox" || (control.type=="Label" && !control.locked);
}

void AccessFormPreview::applyTextAlignment(QWidget* widget,const linaccess::AccessVisualControl& control) {
    if (!supportsTextAlignment(control)) return;
    if (control.textAlign==4) throw linaccess::VbaRuntimeError(3251,"Distributed text alignment is not implemented");
    Qt::Alignment horizontal=Qt::AlignLeft;
    if (control.textAlign==2) horizontal=Qt::AlignHCenter;
    else if (control.textAlign==3) horizontal=Qt::AlignRight;
    else if (control.textAlign==0 && control.type=="TextBox") {
        // Use retained value/field types, never guess from numeric-looking text
        // or evaluate expressions merely to choose a visual alignment.
        const auto type=widget->property("la_sql_type").toString().toUpper();
        const auto kind=static_cast<linaccess::VbaValue::Kind>(widget->property("la_vba_kind").toInt());
        const bool numericField=type.contains("INT") || type.contains("REAL") || type.contains("FLOA")
            || type.contains("DOUB") || type.contains("NUM") || type.contains("DEC") || type.contains("DATE");
        if ((!type.isEmpty() && numericField) || (type.isEmpty() && (kind==linaccess::VbaValue::Kind::Number || kind==linaccess::VbaValue::Kind::Currency || kind==linaccess::VbaValue::Kind::Decimal)))
            horizontal=Qt::AlignRight;
    }
    if (auto* editor=qobject_cast<QLineEdit*>(widget)) editor->setAlignment(horizontal|(editor->alignment()&Qt::AlignVertical_Mask)|Qt::AlignAbsolute);
    else if (auto* label=qobject_cast<QLabel*>(widget)) label->setAlignment(horizontal|(label->alignment()&Qt::AlignVertical_Mask)|Qt::AlignAbsolute);
}

namespace linaccess {
class NativeConditionalStore final:public QObject {
public:
    using QObject::QObject;
    QMap<QString,std::shared_ptr<NativeConditionalCollection>> collections;
};
}
linaccess::NativeConditionalStore* AccessFormPreview::conditionalStore(bool create) const {
    // Owned by this actual document, not a process-global cache. No store
    // is created merely because a normal form's value is refreshed.
    for(auto* child:children())if(auto* store=dynamic_cast<linaccess::NativeConditionalStore*>(child))return store;
    if(!create)return nullptr;
    auto* preview=const_cast<AccessFormPreview*>(this);
    auto* store=new linaccess::NativeConditionalStore(preview);
    QObject::connect(qApp,&QApplication::focusChanged,preview,[preview]{
        // Refresh after the focus transition has completed. Ignore the
        // previous/current raw pointers: a widget may have been destroyed.
        // No source expression, VBA callback or record write.
        const auto* owned=preview->conditionalStore(false);if(!owned)return;
        for(auto at=owned->collections.cbegin();at!=owned->collections.cend();++at)
            if(std::any_of(at.value()->rules.cbegin(),at.value()->rules.cend(),[](const auto& rule){return rule->type==2;})){
                preview->refreshConditionalFormats();break;
            }
    },Qt::QueuedConnection);
    return store;
}
linaccess::NativeConditionalStyle AccessFormPreview::nativeConditionalBaseStyle(const QString& name) const {
    using namespace linaccess;
    const auto key=name.toCaseFolded();const auto* widget=controls_.value(key).data();
    const auto found=std::find_if(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& item){return item.name.toCaseFolded()==key;});
    if(!widget||found==layout_.controls.cend())throw VbaRuntimeError(2465,"Conditional control unavailable");
    const auto rgb=[](const QColor& c)->qint32{return c.red()|(c.green()<<8)|(c.blue()<<16);};
    const auto* store=conditionalStore(false);const auto prior=store?store->collections.value(key):nullptr;
    return {found->font.weight.value_or(400)>=700,found->font.italic.value_or(false),found->font.underline.value_or(false),
        found->foreColor.value_or(prior?prior->original.foreColor:rgb(widget->palette().color(QPalette::Active,QPalette::Text))),
        found->backColor.value_or(prior?prior->original.backColor:rgb(widget->palette().color(QPalette::Active,QPalette::Base)))};
}
std::shared_ptr<linaccess::NativeConditionalCollection> AccessFormPreview::makeConditionalCollection(
    const QString& key,const std::vector<linaccess::NativeConditionalRule>& rules) const {
    using namespace linaccess;
    auto collection=std::make_shared<NativeConditionalCollection>();
    collection->original=nativeConditionalBaseStyle(key);
    (void)resolveOleColor(collection->original.foreColor);(void)resolveOleColor(collection->original.backColor);
    // Each caller independently proves the list's source. Never skip
    // an unsupported rule to obtain a different first-match order.
    for(const auto& rule:rules){
        const auto reference=rule.type==1?QString::fromUtf8(rule.expressionControl).toCaseFolded():key;
        auto* operandWidget=controls_.value(reference).data();
        const auto operand=std::find_if(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& c){return c.name.toCaseFolded()==reference;});
        if(!operandWidget||operand==layout_.controls.cend())
            throw VbaRuntimeError(3251,"Conditional reference unavailable");
        const auto comboOperand=operand->type=="ComboBox"&&qobject_cast<QComboBox*>(operandWidget)
            &&columnIndex(operand->controlSource,dataColumns_)>=0;
        if(!comboOperand&&(operand->type!="TextBox"||!qobject_cast<QLineEdit*>(operandWidget)))
            throw VbaRuntimeError(3251,"Conditional reference requires a supported textbox or bound lookup operand");
        (void)resolveOleColor(rule.style.foreColor);(void)resolveOleColor(rule.style.backColor);
        collection->rules.push_back(std::make_shared<NativeConditionalRule>(rule));
    }
    return collection;
}
void AccessFormPreview::recoverAuthoredConditionalFormats() {
    using namespace linaccess;
    if((!dataSourceAvailable_&&!layout_.recordSource.trimmed().isEmpty())||openingFormView_!=0)throw VbaRuntimeError(3251,"Native conditional design source unavailable");
    const auto decoded=QJsonDocument::fromJson(property("la_native_conditional_rules").toByteArray());
    if(!decoded.isObject())throw VbaRuntimeError(3251,"Invalid authored conditional rules");
    const auto design=nativeConditionalDesign(decoded.object(),layout_);
    if(design.isEmpty())throw VbaRuntimeError(3251,"Native conditional design unavailable");
    for(auto at=design.cbegin();at!=design.cend();++at){
        auto* widget=controls_.value(at.key()).data();
        const auto target=std::find_if(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& c){return c.name.toCaseFolded()==at.key();});
        if(!widget||target==layout_.controls.cend()||(!qobject_cast<QLineEdit*>(widget)&&!(target->type=="ComboBox"&&qobject_cast<QComboBox*>(widget)&&columnIndex(target->controlSource,dataColumns_)>=0)))
            throw VbaRuntimeError(3251,"Native conditional design target unavailable");
        conditionalStore(true)->collections.insert(at.key(),makeConditionalCollection(at.key(),at.value()));
        widget->setProperty("la_conditional_design_live",true);
    }
    refreshConditionalFormats();
}

void AccessFormPreview::recoverNativeConditionalFormats(const QByteArray& source) {
    using namespace linaccess;
    // Only the supported real single-form renderer may make a design
    // sidecar live. Keep the stream and metadata immutable in the project.
    if(layout_.defaultView!=0||openingFormView_!=0||layout_.viewsAllowed==2||(!dataSourceAvailable_&&!layout_.recordSource.trimmed().isEmpty()))return;
    const auto evidence=nativeConditionalReferenceFromProject(db_,source,"form",formName_);
    if(!evidence)return;
    for(const auto& item:layout_.controls){
        if(!item.conditionalFormatSeen)continue;
        const auto key=item.name.toCaseFolded();auto* widget=controls_.value(key).data();
        if(!widget)continue;
        widget->setProperty("la_conditional_reference_live",false);
        const bool textbox=item.type=="TextBox"&&qobject_cast<QLineEdit*>(widget);
        const bool combo=item.type=="ComboBox"&&qobject_cast<QComboBox*>(widget)&&columnIndex(item.controlSource,dataColumns_)>=0;
        if(item.conditionalFormatInvalid||(!textbox&&!combo)||item.backStyle!=1)continue;
        const auto rules=evidence->supported.constFind(key);
        if(rules==evidence->supported.cend()||rules->empty())continue;
        try {
            conditionalStore(true)->collections.insert(key,makeConditionalCollection(key,*rules));
            widget->setProperty("la_conditional_reference_live",true);
        }catch(const VbaRuntimeError& error){widget->setProperty("la_conditional_error",error.number);}
    }
    refreshConditionalFormats();
}

std::shared_ptr<linaccess::NativeConditionalCollection> AccessFormPreview::nativeConditionalCollection(const QString& name) {
    using namespace linaccess;
    const auto key=name.toCaseFolded();auto* widget=controls_.value(key).data();
    const auto found=std::find_if(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& item){return item.name.toCaseFolded()==key;});
    if(!widget||found==layout_.controls.cend())throw VbaRuntimeError(2465,"Conditional control unavailable");
    const bool textbox=found->type=="TextBox"&&qobject_cast<QLineEdit*>(widget);
    const bool combo=found->type=="ComboBox"&&qobject_cast<QComboBox*>(widget)&&columnIndex(found->controlSource,dataColumns_)>=0;
    if(layout_.kind!=AccessDocumentKind::Form||layout_.defaultView!=0||openingFormView_!=0||layout_.viewsAllowed==2||
       closed_||closing_||(!dataSourceAvailable_&&!layout_.recordSource.trimmed().isEmpty())||(!textbox&&!combo)||found->backStyle!=1)
        throw VbaRuntimeError(3251,"Conditional formatting requires a supported single-form textbox or bound lookup");
    if(auto* store=conditionalStore(false))if(auto existing=store->collections.value(key))return existing;
    if(found->conditionalFormatSeen||layout_.viewsAllowed!=1)
        throw VbaRuntimeError(3251,"No complete supported conditional rule reference");
    auto collection=std::make_shared<NativeConditionalCollection>();collection->original=nativeConditionalBaseStyle(name);
    (void)resolveOleColor(collection->original.foreColor);(void)resolveOleColor(collection->original.backColor);
    conditionalStore(true)->collections.insert(key,collection);return collection;
}
linaccess::VbaValue AccessFormPreview::nativeConditionalOperand(const QString& target,const linaccess::NativeConditionalRule& rule) const {
    using namespace linaccess;
    // acFieldValue uses the target; acExpression can reference a different
    // directly bound or ordinarily calculated textbox in this same form.
    // The style pass never evaluates its expression or calls VBA again.
    const auto name=rule.type==1?QString::fromUtf8(rule.expressionControl):target;
    const auto key=name.toCaseFolded();const auto* widget=controls_.value(key).data();
    const auto found=std::find_if(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& item){return item.name.toCaseFolded()==key;});
    if(!widget||found==layout_.controls.cend())throw VbaRuntimeError(2465,"Conditional reference unavailable");
    const auto source=found->controlSource.trimmed();
    const auto* combo=qobject_cast<const QComboBox*>(widget);
    const bool comboOperand=found->type=="ComboBox"&&combo&&columnIndex(source,dataColumns_)>=0;
    if(!comboOperand&&(found->type!="TextBox"||!qobject_cast<const QLineEdit*>(widget)))throw VbaRuntimeError(3251,"Conditional reference requires a supported textbox or bound lookup operand");
    if(rule.type==2){const auto* focus=QApplication::focusWidget();return VbaValue::logical(focus&&(focus==widget||(comboOperand&&widget->isAncestorOf(focus))));}
    const auto type=widget->property("la_sql_type").toString().toUpper();
    std::optional<VbaValue> comboFallback;
    if(comboOperand&&(!combo->property("la_rows_loaded").toBool()||
        (!combo->property("la_null").toBool()&&(combo->currentIndex()<0||combo->currentText()!=combo->itemText(combo->currentIndex()))))) {
        // A lazy lookup must not trigger a row-source fetch or treat its
        // displayed caption/editor text as a key. On a stable bound
        // record, read the already loaded physical form value instead.
        if(!dataSourceAvailable_||formRecordsetDeletedOrdinal_||pendingControls_.contains(found->name)||bufferedTextControls_.contains(found->name))
            throw VbaRuntimeError(3251,"Conditional lookup requires a stable bound value");
        const auto column=columnIndex(source,dataColumns_);
        const auto canonical=dataColumns_.at(column).toCaseFolded();const auto declared=dataTypes_.value(canonical);
        if(recordFieldEdits_.contains(canonical))comboFallback=qtFieldValue(recordFieldEdits_.value(canonical),declared);
        else if(currentRecordIndex_>0&&currentRecordIndex_<=recordRows_.size())comboFallback=qtFieldValue(recordRows_.at(currentRecordIndex_-1).at(column),declared);
        else if(currentRecordIndex_==0&&tableLiteralDefaults_.contains(canonical))comboFallback=qtFieldValue(tableLiteralDefaults_.value(canonical),declared);
        else if(combo->property("la_null").toBool())comboFallback=VbaValue{};
        else throw VbaRuntimeError(3251,"Conditional lookup bound value unavailable");
    }
    const auto read=[&]{return comboFallback?*comboFallback:getFieldValue(key.toUtf8().toStdString());};
    if(source.startsWith('=')){
        // Consume only an already evaluated calculated textbox result.
        // Match applies the exact same typed numeric/text rules as for
        // physical fields; never convert a displayed number back to data.
        const auto cached=calculatedValues_.value(key);
        if(!cached||!calculatingControls_.isEmpty()||widget->property("la_calculation_error").toInt())
            throw VbaRuntimeError(3251,"Calculated conditional value is not available");
        return *cached;
    }
    if(rule.textComparison()||(rule.nullTest()&&!source.isEmpty()&&QSet<QString>{"TEXT","MEMO","LONGTEXT","CHAR","VARCHAR"}.contains(type))){
        if(!source.isEmpty()&&(columnIndex(source,dataColumns_)<0||
           !QSet<QString>{"TEXT","MEMO","LONGTEXT","CHAR","VARCHAR"}.contains(type)))
            throw VbaRuntimeError(3251,"Conditional text reference requires a text textbox");
        return read();
    }
    if(columnIndex(source,dataColumns_)<0)
        throw VbaRuntimeError(3251,"Conditional reference requires a directly bound numeric textbox");
    const bool typedNull=rule.nullTest()&&QSet<QString>{"REAL","SINGLE_REAL","DOUBLE","DATETIME","DATE"}.contains(type);
    if(!typedNull&&!QSet<QString>{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","CURRENCY_TICKS","DECIMAL_EXACT"}.contains(type))
        throw VbaRuntimeError(3251,"Conditional reference requires exact numeric data");
    return read();
}
void AccessFormPreview::refreshConditionalFormats() {refreshConditionalFormats(true);}
void AccessFormPreview::refreshConditionalFormats(bool allowCalculated) {
    using namespace linaccess;
    auto* store=conditionalStore(false);
    if(closed_||closing_||!store||store->collections.isEmpty()||!calculatingControls_.isEmpty())return;
    for(auto at=store->collections.cbegin();at!=store->collections.cend();++at){
        const auto key=at.key();auto* widget=controls_.value(key).data();
        const auto found=std::find_if(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& item){return item.name.toCaseFolded()==key;});
        if(!widget||found==layout_.controls.cend()||(at.value()->rules.empty()&&!at.value()->applied))continue;
        if(!allowCalculated&&std::any_of(at.value()->rules.cbegin(),at.value()->rules.cend(),[&](const auto& rule){
            if(rule->type==2)return false;
            const auto reference=rule->type==1?QString::fromUtf8(rule->expressionControl):key;
            return std::any_of(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& item){
                return item.name.compare(reference,Qt::CaseInsensitive)==0&&item.controlSource.trimmed().startsWith('=');
            });
        }))continue; // wait until the complete ordinary calculation pass

        auto style=nativeConditionalBaseStyle(key);widget->setProperty("la_conditional_error",0);bool matched=false;
        try{
            if(const auto* rule=at.value()->firstMatch([&](const NativeConditionalRule& candidate){return nativeConditionalOperand(key,candidate);})){style=rule->style;matched=true;}
        }catch(const VbaRuntimeError& error){widget->setProperty("la_conditional_error",error.number);}
        auto effective=*found;
        if(matched){effective.font.weight=style.bold?700:400;effective.font.italic=style.italic;effective.font.underline=style.underline;}
        effective.foreColor=style.foreColor;effective.backColor=style.backColor;
        at.value()->matchedAppearance=matched?std::optional<NativeConditionalStyle>(style):std::nullopt;
        applyControlFont(widget,effective);applyForeColor(widget,effective);applyControlBackground(widget,effective);
        at.value()->applied=!at.value()->rules.empty();
    }
}
void AccessFormPreview::refreshTextAlignments() {refreshTextAlignments(false);}
void AccessFormPreview::refreshTextAlignments(bool completedCalculation) {
    for (const auto& control:layout_.controls)
        if (auto* widget=controls_.value(control.name.toCaseFolded()).data()) applyTextAlignment(widget,control);
    refreshConditionalFormats(completedCalculation);
}

void AccessFormPreview::applyControlTipText(QWidget* widget,const QString& text) {
    // Qt can interpret tooltip strings as rich text. Access ControlTipText
    // is a literal String, so escape possible markup while retaining the
    // original value separately in the imported control definition.
    const auto rendered=text.contains('<') ? "<qt>"+text.toHtmlEscaped().replace("\n","<br>")+"</qt>" : text;
    const auto previous=widget->property("la_access_tip_display");
    bool diagnostic=false;
    for(const auto* key:{"la_default_tooltip","la_mask_original_tooltip","la_list_source_tooltip"}) {
        const auto backup=widget->property(key);
        if(!backup.isValid())continue;
        diagnostic=true;
        if(!previous.isValid()||backup==previous)widget->setProperty(key,rendered);
    }
    // Preserve temporary diagnostics, which already restore their saved
    // tooltip once their own error is cleared.
    if(!diagnostic)widget->setToolTip(rendered);
    widget->setProperty("la_access_tip_display",rendered);
}
void AccessFormPreview::buildControls(QWidget* canvas) {
    for (const auto& control : layout_.controls) {

        QWidget* widget = nullptr;
        if(control.type=="Page") {
            const auto& owner=layout_.controls[control.tabOwnerIndex];auto* tabs=qobject_cast<QTabWidget*>(controls_.value(owner.name.toCaseFolded()).data());
            if(!tabs)throw linaccess::VbaRuntimeError(3251,"Tab page parent is unavailable");
            auto* page=new QWidget(tabs);page->setObjectName("access-control-"+control.name);page->setProperty("la_access_tag",control.tag);
            const int index=tabs->addTab(page,control.caption.isEmpty()?control.name:control.caption);
            tabs->setTabEnabled(index,control.enabled);tabs->setTabVisible(index,control.visible);controls_.insert(control.name.toCaseFolded(),page);continue;
        }
        if(control.type=="Tab") {
            auto* tabs=new linaccess::NativeTabWidget(canvas);linaccess::applyNativeTabStyle(*tabs,control.tabStyle);tabs->setFocusPolicy(Qt::StrongFocus);tabs->setProperty("la_last_tab_index",-1);widget=tabs;
            connect(tabs,&QTabWidget::currentChanged,this,[this,tabs,name=control.name,binding=control.onChange](int index) {
                const int previous=tabs->property("la_last_tab_index").toInt();
                if(!opened_ || closed_ || openCancelled_ || loading_ || index<0){tabs->setProperty("la_last_tab_index",index);return;}
                if(previous==index)return;
                ++nativeExecutionDepth();const auto execution=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                const QPointer<QTabWidget> alive=tabs;
                if(!commitControls()) {
                    if(alive && previous>=0 && previous<tabs->count() && tabs->isTabVisible(previous)) {const QSignalBlocker blocked(tabs);tabs->setCurrentIndex(previous);tabs->setProperty("la_last_tab_index",previous);}
                    return;
                }
                if(!alive || closed_ || openCancelled_ || tabs->currentIndex()!=index)return;
                tabs->setProperty("la_last_tab_index",index);
                // The tab itself is unbound: user page selection is Change,
                // not an update to a physical record or a programmatic Value.
                if(!binding.isEmpty())(void)runControlBinding(name,"Change",binding);
            });
        } else if (control.locked && control.type!="TextBox" &&
                   !(layout_.kind==linaccess::AccessDocumentKind::Form &&
                     (linaccess::nativeFormLockableControl(control.type,control.optionGroupIndex) ||
                      (control.type=="Subform" && !control.linkMasterFields.isEmpty() && !control.linkChildFields.isEmpty())))) {
            auto* unavailable=new QLabel("Steuerelement-Sperre nicht unterstützt (3251)",canvas); unavailable->setWordWrap(true); widget=unavailable;
            if (control.type=="Subform") subformErrors_.insert(control.name.toCaseFolded(),3251);
        } else if (control.type=="OptionGroup") {
            auto* group=new QGroupBox(canvas); group->setFocusPolicy(Qt::StrongFocus);
            auto* buttons=new QButtonGroup(group); buttons->setObjectName("access-options");
            widget=group;
        } else if (control.type == "Label") {
            auto* label = new QLabel(control.caption, canvas);
            label->setTextFormat(Qt::PlainText);
            label->setWordWrap(true);
            widget = label;
        } else if (control.type=="CustomControl" && (control.className.compare("MSCAL.Calendar.7",Qt::CaseInsensitive)==0 || control.className.compare("MSCAL.Kalender-Steuerelement.7",Qt::CaseInsensitive)==0)) {
            auto* calendar=new QCalendarWidget(canvas);
            calendar->setDateRange(QDate(100,1,1),QDate(9999,12,31));
            calendar->setMinimumSize(0,0); widget=calendar;
            calendar->setProperty("la_calendar_bound",!control.controlSource.isEmpty());
            if (!control.controlSource.isEmpty()) { calendar->setEnabled(false); calendar->setToolTip("Kalender-Datenbindung wird noch nicht unterstützt."); }
            auto clickBinding=control.onClick;
            // MSCAL's source-interface Click event is stored in CodeBehind,
            // without a SaveAsText OnClick property in the original export.
            const auto enumAliases=linaccess::projectVbaEnumAliases(db_);
            if (clickBinding.isEmpty() && linaccess::validateVbaProcedure(vba_.toUtf8().toStdString(),(controlEventPrefix(control.name)+"_Click").toStdString(),&enumAliases).status!=linaccess::VbaExecutionStatus::ProcedureMissing)
                clickBinding="[Event Procedure]";
            if (!clickBinding.isEmpty()) connect(calendar,&QCalendarWidget::clicked,this,[this,name=control.name,binding=clickBinding,calendar](const QDate&) {
                calendar->setProperty("la_null",false); markDirty(name,true);
                (void)runControlBinding(name,"Click",binding);
            });
        } else if (control.type == "TextBox") {
            auto* edit = layout_.kind==linaccess::AccessDocumentKind::Report
                ? static_cast<AccessTextBox*>(new AccessReportTextBox(canvas)) : new AccessTextBox(canvas);
            // QLineEdit defaults to 32767 UTF-16 units. A bound Memo may be
            // longer, and saving any field writes the bound control values.
            edit->setMaxLength(std::numeric_limits<int>::max());
            edit->setReadOnly(control.controlSource.startsWith('='));
            if(!control.onClick.isEmpty()) edit->clicked=[this,name=control.name,binding=control.onClick] {
                if(closed_ || openCancelled_ || loading_ || layout_.kind!=linaccess::AccessDocumentKind::Form) return;
                ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
                (void)runControlBinding(name,"Click",binding);
            };
            widget = edit;
        } else if(control.type=="ListBox") {
            widget=new AccessListBox(canvas,control.multiSelect);
        } else if (control.type == "ComboBox") {
            auto* combo = new AccessComboBox(canvas);
            combo->setEditable(true);
            combo->setInsertPolicy(QComboBox::NoInsert);
            configureComboAutoExpand(combo,control.autoExpand);
            combo->setMaxVisibleItems(control.listRows);
            combo->setProperty("la_access_list_width_twips",control.listWidthTwips);
            combo->preparePopup=[this,combo,name=control.name] {
                try {
                    if (!combo->property("la_rows_loaded").toBool()) requeryControl(name.toStdString());
                    return true;
                } catch (const std::exception& error) {
                    const auto* typed=dynamic_cast<const linaccess::VbaRuntimeError*>(&error);
                    combo->setProperty("la_rows_error",typed ? typed->number : 5);
                    if (status_) status_->setText("Listendaten nicht verfügbar: "+QString::fromUtf8(error.what()));
                    return false;
                }
            };
            widget = combo;
        } else if (control.type=="OptionButton" && control.optionGroupIndex>=0) {
            widget=new AccessRadioButton(control.caption,canvas);
        } else if (control.type == "CheckBox" || control.type == "OptionButton") {
            auto* box=new AccessCheckBox(control.caption,canvas);
            box->setTristate(control.type=="CheckBox"&&control.tripleState&&control.optionGroupIndex<0);
            widget=box;
        } else if (control.type == "CommandButton" || control.type == "ToggleButton") {
            auto* button = new AccessPushButton(control.caption.isEmpty() ? control.name : control.caption, canvas);
            widget = button;
            if (control.optionGroupIndex<0 && !control.onClick.isEmpty()) connect(button,&QPushButton::clicked,this,[this,name=control.name,binding=control.onClick] {
                (void)runControlBinding(name,"Click",binding);
            });
        } else if (control.type == "Subform") {
            try {
                const bool linked=!control.linkMasterFields.isEmpty() || !control.linkChildFields.isEmpty();
                auto name=control.sourceObject;
                if (name.startsWith("Form.",Qt::CaseInsensitive)) name=name.mid(5);
                if (name.isEmpty()) throw linaccess::VbaRuntimeError(2455,"Subform source unavailable");
                int depth=0;for(QWidget* ancestor=this;ancestor;ancestor=ancestor->parentWidget())if(auto* form=dynamic_cast<AccessFormPreview*>(ancestor)) {
                    if(++depth>8 || form->documentName().compare(name,Qt::CaseInsensitive)==0)throw linaccess::VbaRuntimeError(2455,"Recursive or excessively nested subform");
                }
                QByteArray definition,code;bool nativeChild=false,childActions=false,childCurrent=false;
                if(const auto owned=linaccess::loadNativeStoredForm(db_,name)) {
                    nativeChild=true;childActions=owned->authoredActions;childCurrent=owned->linkedCurrentOnly;
                    if(owned->parameterized) throw linaccess::VbaRuntimeError(3061,"Parameterized subform requires manual opening");
                    name=owned->name; definition=owned->layout; code=owned->code;
                } else {
                    QSqlQuery source(db_);
                    source.prepare("SELECT source_bytes FROM main._la_access_artifacts WHERE kind='form' AND name=? COLLATE NOCASE ORDER BY id DESC LIMIT 1");
                    source.addBindValue(name);
                    if (!source.exec() || !source.next()) throw linaccess::VbaRuntimeError(2455,"Subform source unavailable");
                    definition=source.value(0).toByteArray(); source.finish();
                    source.prepare("SELECT source_bytes FROM main._la_access_artifacts WHERE kind='vba' AND name=? COLLATE NOCASE ORDER BY id DESC LIMIT 1");
                    source.addBindValue("Form_"+name);
                    if(source.exec() && source.next()) code=source.value(0).toByteArray();
                }
                const auto childLayout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(definition));
                if(childLayout.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(2455,"Subform source is not a form");
                std::optional<linaccess::NativeLinkedSubform> link;
                if(linked) {
                    if((childActions && (!childCurrent || control.nativeLinkedAddNew || control.nativeLinkedDeleteExisting)) || childLayout.nativeQueryUpdateOnly || childLayout.dataEntry || childLayout.filterOnLoad || childLayout.orderByOnLoad ||
                        (!childLayout.events.isEmpty() && (!childCurrent || childLayout.events.size()!=1 || !childLayout.events.contains("oncurrent"))) || std::any_of(childLayout.controls.cbegin(),childLayout.controls.cend(),[](const auto& member){return member.type=="Subform";}))throw linaccess::VbaRuntimeError(3251,"Linked child must be a flat form with bounded events");
                    if(!nativeChild) {
                        if(control.nativeLinkedEditExisting || control.nativeLinkedAddNew || control.nativeLinkedDeleteExisting || !childLayout.events.isEmpty())throw linaccess::VbaRuntimeError(3251,"Imported linked child is read-only in this scope");
                        for(const auto& item:childLayout.controls)if(!item.onClick.isEmpty() || !item.onDblClick.isEmpty() || !item.onChange.isEmpty() || !item.onGotFocus.isEmpty() || !item.onLostFocus.isEmpty() || !item.onExit.isEmpty() || !item.onEnter.isEmpty() || !item.onDirty.isEmpty() || !item.onUndo.isEmpty() || !item.onKeyDown.isEmpty() || !item.onKeyPress.isEmpty() || !item.onKeyUp.isEmpty() || !item.onMouseDown.isEmpty() || !item.onMouseUp.isEmpty() || !item.onMouseMove.isEmpty())throw linaccess::VbaRuntimeError(3251,"Imported linked child has active input events");
                        const auto source=linaccess::decodeVbaSource(code).toUtf8();const auto analysis=linaccess::analyzeVba(std::string_view(source.constData(),static_cast<size_t>(source.size())));
                        for(const auto& procedure:analysis.procedures){const auto name=QString::fromStdString(procedure.name).toCaseFolded();if(!name.endsWith("_afterupdate") && !name.endsWith("_beforeupdate"))throw linaccess::VbaRuntimeError(3251,"Imported linked child procedure is outside browsing scope");}
                    }
                    const auto masters=linaccess::nativeLinkedSubformFields(control.linkMasterFields);int unboundText=0,matching=0;
                    if(masters.size()==1)for(const auto& item:layout_.controls)if(item.name.compare(masters[0],Qt::CaseInsensitive)==0){++matching;if(item.type=="TextBox"&&item.controlSource.trimmed().isEmpty())++unboundText;}
                    const bool dynamicText=matching==1&&unboundText==1;
                    if(dynamicText) {
                        if(control.nativeLinkedEditExisting||control.nativeLinkedAddNew||control.nativeLinkedDeleteExisting||childActions||!childLayout.events.isEmpty())throw linaccess::VbaRuntimeError(3251,"Unbound text linked child is read-only and has no active events");
                        link=linaccess::checkedNativeUnboundTextSubform(db_,layout_.recordSource.trimmed(),control.linkMasterFields,childLayout.recordSource.trimmed(),control.linkChildFields);
                    }else link=linaccess::checkedNativeLinkedSubform(db_,layout_.recordSource.trimmed(),control.linkMasterFields,childLayout.recordSource.trimmed(),control.linkChildFields,control.nativeLinkedEditExisting,control.nativeLinkedAddNew,control.nativeLinkedDeleteExisting);
                    // Preserve the saved write-policy proof before opening
                    // a separate read-only linked snapshot when Locked.
                    // Never start an editable child and merely gray its UI.
                    if(control.locked&&!dynamicText)
                        link=linaccess::checkedNativeLinkedSubform(db_,layout_.recordSource.trimmed(),control.linkMasterFields,childLayout.recordSource.trimmed(),control.linkChildFields);
                    link->currentEvent=childCurrent;
                }
                auto* child=new AccessFormPreview(name,definition,code,db_,canvas,true,{}, {},0,linked?2:-1,{}, {},{},link);
                if (child->cancelledByOpen()) { delete child; throw linaccess::VbaRuntimeError(2501,"Subform opening cancelled"); }
                subforms_.insert(control.name.toCaseFolded(),child); widget=child;
            } catch (const std::exception& error) {
                const auto* typed=dynamic_cast<const linaccess::VbaRuntimeError*>(&error);
                const int number=typed ? typed->number : 5;
                subformErrors_.insert(control.name.toCaseFolded(),number);
                auto* label=new QLabel("Unterformular nicht verfügbar ("+QString::number(number)+")",canvas);
                label->setWordWrap(true); widget=label;
            }
        } else if(control.type=="Image" && layout_.kind==linaccess::AccessDocumentKind::Report) {
            const auto image=linaccess::decodeNativeReportEmbeddedRaster(control);
            if(!image.isNull())widget=new AccessReportRaster(image,canvas);
            else {auto* unavailable=new QLabel("Eingebettetes Bild nicht verfügbar",canvas);unavailable->setWordWrap(true);widget=unavailable;}
        } else if(control.type=="Line" && layout_.kind==linaccess::AccessDocumentKind::Report && linaccess::nativeReportControlGeometry(layout_,control)) {
            widget=new AccessReportHorizontalLine(resolveOleColor(control.lineBorderColor),control.lineBorderStyle==1,canvas);
        } else if (control.type == "Rectangle" || control.type == "Line") {
            auto* shape = new QLabel(canvas);
            shape->setFrameShape(control.type == "Rectangle" ? QFrame::Box : QFrame::HLine);
            widget = shape;
        }
        if (!widget) continue;
        if(layout_.kind==linaccess::AccessDocumentKind::Form&&control.type=="TextBox")widget->setProperty("la_access_form_textbox",true);
        if(layout_.kind==linaccess::AccessDocumentKind::Form&&control.type=="ComboBox")widget->setProperty("la_access_form_combobox",true);
        applyControlFont(widget,control);
        applyForeColor(widget,control);
        applyControlBackground(widget,control);
        applyTextAlignment(widget,control);
        widget->setObjectName("access-control-" + control.name);
        widget->setProperty("la_access_tag",control.tag);
        if(layout_.kind==linaccess::AccessDocumentKind::Form&&linaccess::nativeFormControlTipSupported(control.type)&&!control.controlTipText.isEmpty())
            applyControlTipText(widget,control.controlTipText);
        auto* mouseEditor=dynamic_cast<AccessTextBox*>(widget);
        auto* mouseButton=dynamic_cast<AccessPushButton*>(widget);
        auto* mouseCheck=dynamic_cast<AccessCheckBox*>(widget);
        auto* mouseRadio=dynamic_cast<AccessRadioButton*>(widget);
        // Install live dispatch on supported native controls even if the
        // current binding is empty; Access OnMouse* can change in Form view.
        // A genuine option member has its own MouseDown/Up/Move even
        // though its Click belongs to the group. Prove the existing parent
        // before installing the member hook; never dispatch it via Click.
        const bool mouseOptionMember=control.optionGroupIndex>=0 && control.optionGroupIndex<layout_.controls.size()
            && (control.type=="OptionButton"||control.type=="CheckBox"||control.type=="ToggleButton")
            && (mouseButton||mouseCheck||mouseRadio)
            && layout_.controls[control.optionGroupIndex].type=="OptionGroup"
            && qobject_cast<QGroupBox*>(controls_.value(layout_.controls[control.optionGroupIndex].name.toCaseFolded()).data());
        if(layout_.kind==linaccess::AccessDocumentKind::Form && (control.optionGroupIndex<0||mouseOptionMember)
            && (mouseEditor || mouseButton || mouseCheck || mouseRadio)) {
            widget->setProperty("la_access_mouse_supported",true);
            widget->setProperty("la_access_mousedown",control.onMouseDown);
            widget->setProperty("la_access_mouseup",control.onMouseUp);
            widget->setProperty("la_access_mousemove",control.onMouseMove);
            widget->setProperty("la_access_mouse_tracking_default",widget->hasMouseTracking());
            if(!control.onMouseMove.isEmpty()) widget->setMouseTracking(true);
            const QPointer<QWidget> receiver(widget);
            NativeMouseHandler handler=[this,name=control.name,receiver](QMouseEvent* event,NativeMousePhase phase) {
                    if(!receiver) return false;
                    const bool moving=phase==NativeMousePhase::Move;
                    const bool pressed=phase==NativeMousePhase::Down;
                    // Read a fresh binding exactly once, before running VBA;
                    // changes during a handler affect later events only.
                    const auto binding=receiver->property(moving ? "la_access_mousemove" : pressed ? "la_access_mousedown" : "la_access_mouseup").toString();
                    if(binding.isEmpty()) return true;
                    if(!opened_ || closed_ || openCancelled_ || loading_ || layout_.kind!=linaccess::AccessDocumentKind::Form) return false;
                    ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
                    const QString suffix=moving ? "MouseMove" : pressed ? "MouseDown" : "MouseUp";
                    linaccess::VbaExecutionResult result;
                    if(eventProcedure(binding)) {
                        const auto buttons=moving ? event->buttons() : Qt::MouseButtons(event->button());
                        constexpr auto supported=Qt::LeftButton|Qt::RightButton|Qt::MiddleButton;
                        const int button=(buttons.testFlag(Qt::LeftButton) ? 1 : 0)
                            | (buttons.testFlag(Qt::RightButton) ? 2 : 0) | (buttons.testFlag(Qt::MiddleButton) ? 4 : 0);
                        const int shift=(event->modifiers().testFlag(Qt::ShiftModifier) ? 1 : 0)
                            | (event->modifiers().testFlag(Qt::ControlModifier) ? 2 : 0) | (event->modifiers().testFlag(Qt::AltModifier) ? 4 : 0);
                        if((buttons & ~supported) || (!moving && !button)) {
                            result.status=linaccess::VbaExecutionStatus::Unsupported; result.errorNumber=3251;
                            result.explanation="Mouse button mapping is unsupported";
                        } else {
                            std::vector<linaccess::VbaValue> arguments{linaccess::VbaValue::integer(button),linaccess::VbaValue::integer(shift),
                                linaccess::VbaValue::single(static_cast<float>(event->position().x()*15.0)),
                                linaccess::VbaValue::single(static_cast<float>(event->position().y()*15.0))};
                            result=executeProcedure(controlEventPrefix(name)+"_"+suffix,arguments);
                        }
                        eventResults_.insert(("control:"+name+":"+suffix).toCaseFolded(),result);
                        if(failed(result) && status_) status_->setText("Mausereignisfehler "+QString::number(result.errorNumber)+" (Zeile "+QString::number(result.line)+")");
                    } else result=runControlBinding(name,suffix,binding);
                    return !failed(result) && !closed_ && !openCancelled_;
                };
            if(mouseEditor) mouseEditor->mouse=std::move(handler);
            else if(mouseButton) mouseButton->mouse=std::move(handler);
            else if(mouseCheck) mouseCheck->mouse=std::move(handler);
            else if(mouseRadio) mouseRadio->mouse=std::move(handler);
        }
        if (!dynamic_cast<AccessFormPreview*>(widget)) widget->installEventFilter(this);
        if (auto* combo=qobject_cast<QComboBox*>(widget); combo && combo->isEditable()) combo->lineEdit()->installEventFilter(this);
        if (auto* button=qobject_cast<QPushButton*>(widget)) { button->setAutoDefault(false); button->setDefault(control.type=="CommandButton" && control.defaultButton); }
        const QRect interactiveGeometry(pixels(control.left),pixels(control.top),qMax(12,pixels(control.width)),qMax(14,pixels(control.height)));
        const auto reportGeometry=linaccess::nativeReportControlGeometry(layout_,control);
        const int reportTop=qRound(layout_.sectionOffsets.value(control.section)/15.0),reportBottom=qRound((qint64(layout_.sectionOffsets.value(control.section))+layout_.sectionHeights.value(control.section))/15.0);
        const bool exceedsReport=interactiveGeometry.x()<0||interactiveGeometry.right()>=qRound(layout_.width/15.0)||interactiveGeometry.y()<reportTop||interactiveGeometry.bottom()>=reportBottom;
        if(reportGeometry&&(control.type=="Line"||control.type=="Image"||control.left<0||exceedsReport))widget->setGeometry(*reportGeometry);
        else widget->setGeometry(interactiveGeometry);
        if(control.tabPageIndex>=0 && control.optionGroupIndex<0) {
            const auto& page=layout_.controls[control.tabPageIndex];auto* pageWidget=controls_.value(page.name.toCaseFolded()).data();if(!pageWidget)throw linaccess::VbaRuntimeError(3251,"Tab page is unavailable");
            const auto geometry=widget->geometry();widget->setParent(pageWidget);widget->setGeometry(geometry.translated(-pixels(page.left),-pixels(page.top)));
        }
        if (control.optionGroupIndex>=0) {
            const auto& parent=layout_.controls[control.optionGroupIndex];
            if (auto* group=qobject_cast<QGroupBox*>(controls_.value(parent.name.toCaseFolded()).data())) {
                const auto geometry=widget->geometry(); widget->setParent(group);
                widget->setGeometry(geometry.translated(-pixels(parent.left),-pixels(parent.top)));
                if (auto* button=qobject_cast<QAbstractButton*>(widget)) {
                    button->setCheckable(true); button->setProperty("la_option_value",control.optionValue);
                    button->setProperty("la_option_group_name",parent.name);
                    group->findChild<QButtonGroup*>("access-options")->addButton(button);
                    connect(button,&QAbstractButton::clicked,this,[this,group,button,parent] {
                        if (closed_ || openCancelled_ || loading_ || layout_.kind!=linaccess::AccessDocumentKind::Form) return;
                        ++nativeExecutionDepth(); const auto executing=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
                        if (!group->property("la_access_input_readonly").toBool()) {
                            bool validBefore=false,validAfter=false;
                            const auto before=group->property("la_option_value").toLongLong(&validBefore);
                            const auto after=button->property("la_option_value").toLongLong(&validAfter);
                            const bool acceptedSame=validBefore && validAfter && before==after && !group->property("la_null").toBool() &&
                                !group->property("la_default_error").toInt() && !pendingControls_.contains(parent.name);
                            // Access update events describe changed data, not
                            // a second activation of an accepted choice. A
                            // pending candidate after canceled validation must
                            // still run the ordinary validation/commit path.
                            if(!acceptedSame) {
                                clearDefaultError(group); group->setProperty("la_option_value",button->property("la_option_value"));
                                group->setProperty("la_null",false); group->setProperty("la_vba_kind",static_cast<int>(linaccess::VbaValue::Kind::Number));
                                markDirty(parent.name,true); if (closed_ || openCancelled_ || group->property("la_insert_rejected").toBool()) return;
                                refreshCalculatedControls(); pendingControls_.insert(parent.name);
                                if (!commitControl(parent.name)) return;
                            }
                        }
                        // Access dispatches Click to the option group, not its members.
                        if (!closed_ && !openCancelled_) (void)runControlBinding(parent.name,"Click",parent.onClick);
                    });
                }
            }
        }
        widget->setVisible(control.visible);
        if (!control.name.isEmpty()) controls_.insert(control.name.toCaseFolded(), widget);
        const auto name = control.name;
        widget->setProperty("la_null",!qobject_cast<QCalendarWidget*>(widget));
        if (!control.onDblClick.isEmpty()) {
            widget->setProperty("la_access_dblclick",control.onDblClick);
            widget->setProperty("la_access_control_name",control.name); widget->installEventFilter(this);
            if(auto* list=dynamic_cast<AccessListBox*>(widget)) {
                list->viewport()->setProperty("la_access_dblclick",control.onDblClick);
                list->viewport()->setProperty("la_access_control_name",control.name);
                list->viewport()->installEventFilter(this);
            }
        }
        widget->setProperty("la_vba_kind",static_cast<int>(linaccess::VbaValue::Kind::Null));
        if (auto* line = qobject_cast<QLineEdit*>(widget)) {
            connect(line,&QLineEdit::textChanged,this,[this,name,widget,binding=control.onChange] {
                formattedControlValues_.remove(name.toCaseFolded());widget->setProperty("la_format_error",0);
                if (loading_) return;
                // This is the actual user-edit signal of a current-row
                // continuous TextBox, not a second or untyped editor.
                const bool continuousTyped=property("la_form_continuous_editable").toBool()&&widget->property("la_continuous_home").isValid()&&continuousTypedNumeric(widget->property("la_sql_type").toString());
                widget->setProperty("la_grid_numeric_edit",continuousTyped);
                clearDefaultError(widget); widget->setProperty("la_null",false); widget->setProperty("la_vba_kind",static_cast<int>(linaccess::VbaValue::Kind::Text));
                ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
                markDirty(name,true);
                if (closed_ || openCancelled_ || widget->property("la_insert_rejected").toBool()) return;
                if (!dispatchBufferedTextDirty(name,widget)) return;
                refreshCalculatedControls();
                if (!widget->property("la_insert_rejected").toBool() && !binding.isEmpty()) {
                    const auto outcome=runControlBinding(name,"Change",binding);
                    if(failed(outcome)||closed_||openCancelled_)return;
                }
                auto* editor=qobject_cast<QLineEdit*>(widget);
                const auto capacity=editor->property("la_digit_mask_capacity").toInt();
                const bool dateMask=editor->property("la_short_date_mask").toBool();
                const QLocale locale;
                const auto complete=[capacity,dateMask,locale](const QString& text) {
                    if(!dateMask)return capacity>0&&text.size()==capacity&&linaccess::nativeAsciiMaskDigits(text);
                    const auto layout=linaccess::numericShortDateLayout(locale);
                    if(!layout||!layout->yearLast())return false;
                    const auto parts=text.split(layout->separator);
                    if(parts.size()!=3)return false;
                    for(const auto& part:parts)if(part.size()!=2||!linaccess::nativeAsciiMaskDigits(part))return false;
                    return linaccess::numericShortDateEntry(text,locale,true).has_value();
                };
                if(!editor->hasFocus()||editor->isReadOnly()||!editor->property("la_access_auto_tab").toBool()||
                   !editor->property("la_digit_mask_user_edit").toBool()||!pendingControls_.contains(name)||
                   !complete(editor->text()))return;
                const QPointer<QLineEdit> guarded(editor);const auto expected=editor->text();
                // Wait until the current Change/key event has unwound; a
                // handler may change the control, cancel, close, or move focus.
                QTimer::singleShot(0,this,[this,name,guarded,expected,capacity,dateMask,locale,complete] {
                    if(!guarded||closed_||openCancelled_||loading_||cyclingFocus_||recordCommandRunning_||!updatingControl_.isEmpty()||
                       !guarded->hasFocus()||guarded->isReadOnly()||!guarded->isEnabled()||
                       !guarded->property("la_access_auto_tab").toBool()||
                       !guarded->property("la_digit_mask_user_edit").toBool()||
                       guarded->property("la_digit_mask_capacity").toInt()!=capacity||
                       guarded->property("la_short_date_mask").toBool()!=dateMask||
                       (dateMask&&QLocale()!=locale)||guarded->text()!=expected||!complete(guarded->text())||
                       !pendingControls_.contains(name))return;
                    (void)advanceTabFocus(true);
                });
            });
            connect(line,&QLineEdit::textEdited,this,[this,name,widget] {
                if (!loading_) { bufferedTextControls_.insert(name); pendingControls_.insert(name); widget->setProperty("la_vba_kind",static_cast<int>(linaccess::VbaValue::Kind::Text));
                    widget->setProperty("la_digit_mask_user_edit",!widget->property("la_digit_mask_programmatic").toBool()); }
            });
            connect(line,&QLineEdit::editingFinished,this,[this,name,line] { if (!loading_ && !line->property("la_native_zoom_open").toBool()) (void)commitControl(name); });
        } else if(auto* list=dynamic_cast<AccessListBox*>(widget)) {
            list->selectionEdited=[this,name,list] {
                if(closed_ || openCancelled_ || loading_ || list->property("la_access_input_readonly").toBool()) return;
                ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
                clearDefaultError(list); list->setProperty("la_null",list->multiSelectMode()!=0);
                if(!list->multiSelectMode()) markDirty(name,true);
                if(closed_ || openCancelled_ || list->property("la_insert_rejected").toBool()) return;
                refreshCalculatedControls(); pendingControls_.insert(name); (void)commitControl(name);
            };
            connect(list,&QTreeView::clicked,this,[this,name,list,binding=control.onClick] {
                if(closed_ || openCancelled_ || loading_ || layout_.kind!=linaccess::AccessDocumentKind::Form) return;
                ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
                if(!commitControl(name) || closed_ || openCancelled_) return;
                (void)runControlBinding(name,"Click",binding);
            });
        } else if (auto* combo = dynamic_cast<AccessComboBox*>(widget)) {
            if (auto* editor=combo->lineEdit()) {
                connect(editor,&QLineEdit::textEdited,this,[this,name,combo] {
                    if (!loading_) { combo->setProperty("la_not_in_list_attempt",QVariant{});bufferedTextControls_.insert(name); pendingControls_.insert(name); }
                });
                connect(editor,&QLineEdit::editingFinished,this,[this,name] { if (!loading_) (void)commitControl(name); });
            }
            connect(combo,&QComboBox::currentTextChanged,this,[this,name,widget,binding=control.onChange] {
                if (loading_) return;
                clearDefaultError(widget); widget->setProperty("la_null",false); widget->setProperty("la_vba_kind",static_cast<int>(linaccess::VbaValue::Kind::Text));
                ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
                markDirty(name,true);
                if (closed_ || openCancelled_ || widget->property("la_insert_rejected").toBool() || !dispatchBufferedTextDirty(name,widget)) return;
                refreshCalculatedControls();
                if (!widget->property("la_insert_rejected").toBool() && !binding.isEmpty()) (void)runControlBinding(name,"Change",binding);
            });
            connect(combo,QOverload<int>::of(&QComboBox::activated),this,[this,name,combo,binding=control.onClick](int row) {
                if (loading_ || closed_ || openCancelled_ || layout_.kind!=linaccess::AccessDocumentKind::Form
                    || combo->property("la_access_input_readonly").toBool()) return;
                ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
                const bool repeated=combo->reselectedPopupRow(row);
                if (combo->property("la_insert_rejected").toBool()) { combo->setProperty("la_insert_rejected",false); return; }
                if (!repeated || pendingControls_.contains(name)) {
                    combo->setProperty("la_null",false);
                    markDirty(name,true);
                    if (closed_ || openCancelled_) return;
                    if (combo->property("la_insert_rejected").toBool()) { combo->setProperty("la_insert_rejected",false); return; }
                    refreshCalculatedControls(); pendingControls_.insert(name);
                    if (!commitControl(name)) return;
                }
                if (!closed_ && !openCancelled_) (void)runControlBinding(name,"Click",binding);
            });
        } else if (auto* box = qobject_cast<QCheckBox*>(widget);box && control.optionGroupIndex<0) {
            connect(box,&QCheckBox::stateChanged,this,[this,name,widget](int state) {
                if (closed_ || openCancelled_ || loading_) return;
                ++nativeExecutionDepth(); const auto executing=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
                // A partially checked box is a genuine Null, not Yes.
                // This signal covers the partial-to-checked transition as
                // well, even when Qt's Boolean toggled signal does not.
                clearDefaultError(widget); widget->setProperty("la_null",state==Qt::PartiallyChecked);
                markDirty(name,true);
                if (!closed_ && !openCancelled_) refreshCalculatedControls();
            });
            connect(box,&QCheckBox::clicked,this,[this,name,widget,binding=control.onClick] {
                if (closed_ || openCancelled_ || loading_ || layout_.kind!=linaccess::AccessDocumentKind::Form) return;
                ++nativeExecutionDepth(); const auto executing=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
                if (!widget->property("la_access_input_readonly").toBool()) {
                    if (widget->property("la_insert_rejected").toBool()) { widget->setProperty("la_insert_rejected",false); return; }
                    pendingControls_.insert(name); if (!commitControl(name)) return;
                }
                if (!closed_ && !openCancelled_) (void)runControlBinding(name,"Click",binding);
            });
        }
        ++renderedControls_;
    }
    QPointer<QPushButton> cancelButton;
    for (const auto& control:layout_.controls) {
        if(control.type=="CommandButton") {
            if(auto* button=qobject_cast<QPushButton*>(controls_.value(control.name.toCaseFolded()).data())) {
                button->setProperty("la_access_cancel",control.cancelButton);
                if(control.cancelButton) {
                    if(cancelButton) cancelButton->setProperty("la_access_cancel",false);
                    cancelButton=button;
                }
            }
        }
        if (control.type!="Label" || control.attachedControlIndex<0 || control.attachedControlIndex>=layout_.controls.size()) continue;
        const auto& target=layout_.controls[control.attachedControlIndex];
        if (target.type!="TextBox" && target.type!="ComboBox" && target.type!="ListBox") continue;
        auto* label=qobject_cast<QLabel*>(controls_.value(control.name.toCaseFolded()).data());
        auto* buddy=controls_.value(target.name.toCaseFolded()).data();
        if (label && buddy) label->setBuddy(buddy);
    }
    connect(qApp,&QApplication::focusChanged,this,[this](QWidget* old,QWidget* now) {
        if(!initialized_ || loading_ || closed_ || openCancelled_ || closing_ || reportAggregateCaching_) return;
        ++nativeExecutionDepth();const auto execution=qScopeGuard([] {--nativeExecutionDepth();disposeClosedForms();});
        for(const auto& control:layout_.controls) if(controls_.value(control.name.toCaseFolded()).data()==old && control.type=="TextBox") {
            refreshFormattedControl(control.name);break;
        }
        dispatchControlFocusTransition(old,now);
    });
    initializeControlDefaults(true);
    applyControlStates();
}

void AccessFormPreview::configureComboAutoExpand(QComboBox* combo,bool enabled) {
    if(!combo||!combo->isEditable())return;
    if(!enabled) {
        QPointer<QCompleter> previous=combo->completer();
        combo->setCompleter(nullptr);
        if(previous&&previous->parent()==combo)previous->deleteLater();
        return;
    }
    auto* completer=combo->completer();
    if(!completer){completer=new QCompleter(combo);combo->setCompleter(completer);}
    completer->setModel(combo->model());
    completer->setCompletionColumn(combo->modelColumn());
    completer->setCompletionMode(QCompleter::InlineCompletion);
    completer->setCaseSensitivity(Qt::CaseInsensitive);
    completer->setFilterMode(Qt::MatchStartsWith);
    completer->setModelSorting(QCompleter::UnsortedModel);
}

bool AccessFormPreview::prepareComboAutoExpandInput(QObject* watched,const QKeyEvent* key) {
    if(!key||loading_||!opened_||closed_||openCancelled_||closing_||layout_.kind!=linaccess::AccessDocumentKind::Form)return true;
    if(key->text().isEmpty()||(key->modifiers()&(Qt::ControlModifier|Qt::AltModifier|Qt::MetaModifier)))return true;
    for(const QChar ch:key->text())if(!ch.isPrint())return true;
    for(const auto& control:layout_.controls) {
        if(control.type!="ComboBox"||!control.autoExpand||control.rowSource.trimmed().isEmpty())continue;
        auto* combo=dynamic_cast<AccessComboBox*>(controls_.value(control.name.toCaseFolded()).data());
        if(!combo||!combo->isEditable()||!combo->lineEdit()||(watched!=combo&&watched!=combo->lineEdit())||
            combo->property("la_rows_loaded").toBool()||combo->view()->isVisible()||combo->lineEdit()->isReadOnly())continue;
        QPointer<AccessComboBox> alive=combo;QPointer<QLineEdit> line=combo->lineEdit();
        const auto text=line->text();const int cursor=line->cursorPosition(),start=line->selectionStart();const auto length=line->selectedText().size();
        const bool allSelected=start==0&&length==text.size()&&!text.isEmpty(),modified=line->isModified();
        ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
        if(combo->preparePopup&&!combo->preparePopup())return !closed_&&!openCancelled_;
        if(!alive||!line||closed_||openCancelled_)return false;
        // Loading may replace a physical key with its display caption.
        // Preserve the actual user's existing selected range/draft rather
        // than silently substituting text before the next typed character.
        const QSignalBlocker blocked(alive),editorBlocked(line);
        if(allSelected)line->selectAll();
        else {
            if(line->text()!=text)line->setText(text);
            if(start>=0&&length>0)line->setSelection(start,static_cast<int>(length));
            else line->setCursorPosition(qBound(0,cursor,static_cast<int>(line->text().size())));
        }
        line->setModified(modified);return true;
    }
    return true;
}

bool AccessFormPreview::supportsControlFocusEvents(const linaccess::AccessVisualControl& control) {
    return control.optionGroupIndex<0 && QStringList{"TextBox","ComboBox","ListBox","CommandButton","CheckBox","ToggleButton","OptionButton"}.contains(control.type);
}

QString AccessFormPreview::controlFocusOwner(QWidget* widget) const {
    if(!widget)return {};
    for(const auto& control:layout_.controls) {
        if(!supportsControlFocusEvents(control))continue;
        auto* candidate=controls_.value(control.name.toCaseFolded()).data();
        if(candidate && (candidate==widget || candidate->isAncestorOf(widget)))return control.name;
    }
    return {};
}

bool AccessFormPreview::permitControlExit(QWidget* oldWidget,QWidget* targetWidget) {
    if(layout_.kind!=linaccess::AccessDocumentKind::Form || linkedSubform_ || !oldWidget || !targetWidget)return true;
    const auto oldName=controlFocusOwner(oldWidget),targetName=controlFocusOwner(targetWidget);
    if(oldName.isEmpty()||targetName.isEmpty()||oldName==targetName)return true;
    // Do not reenter a pre-transition event and bypass its eventual Cancel.
    if(dispatchingControlExit_)return false;
    QString binding;
    for(const auto& definition:layout_.controls)if(definition.name==oldName){binding=definition.onExit;break;}
    if(binding.trimmed().isEmpty())return true;
    if(loading_||closing_||closed_||openCancelled_||recordCommandRunning_||
        controlFocusOwner(QApplication::focusWidget())!=oldName || pendingControls_.contains(oldName))return false;
    const QPointer<QWidget> old=oldWidget,target=targetWidget;
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    QScopedValueRollback<bool> guard(dispatchingControlExit_,true);
    const auto outcome=runControlBinding(oldName,"Exit",binding);
    if(outcome.cancelled||failed(outcome)||closed_||openCancelled_||closing_)return false;
    return old&&target&&target->isVisible()&&target->isEnabled()&&
        controlFocusOwner(QApplication::focusWidget())==oldName&&controlFocusOwner(target)==targetName;
}

bool AccessFormPreview::focusControlWithEvents(QWidget* oldWidget,QWidget* targetWidget,Qt::FocusReason reason) {
    if(controlledFocusTransferRunning_||!targetWidget)return false;
    const QPointer<QWidget> old=oldWidget,target=targetWidget;
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    if(!permitControlExit(old,target)||!target||closed_||openCancelled_||closing_)return false;
    const auto oldName=controlFocusOwner(old),newName=controlFocusOwner(target);
    const auto binding=[&](const QString& name,const QString& event){
        for(const auto& item:layout_.controls)if(item.name==name)
            return event=="Enter"?item.onEnter:event=="LostFocus"?item.onLostFocus:item.onGotFocus;
        return QString{};
    };
    const auto enter=binding(newName,"Enter");
    if(layout_.kind!=linaccess::AccessDocumentKind::Form||linkedSubform_||oldName.isEmpty()||newName.isEmpty()||oldName==newName||enter.trimmed().isEmpty()) {
        target->setFocus(reason);return true;
    }
    if(!old||loading_||recordCommandRunning_||dispatchingControlFocusEvents_||controlFocusOwner(QApplication::focusWidget())!=oldName||
        pendingControls_.contains(oldName)||!target->isVisible()||!target->isEnabled())return false;
    // Execute Enter before the target really receives focus; when a LostFocus
    // binding exists it must precede Enter. Suppress the ordinary post-signal
    // pair while performing this explicit, guarded native handoff.
    QScopedValueRollback<bool> transferring(controlledFocusTransferRunning_,true);
    QScopedValueRollback<bool> dispatching(dispatchingControlFocusEvents_,true);
    const auto restore=[&]{
        // A handler may have activated a different actual widget/document.
        // Never steal that focus back merely because this transfer stopped.
        if(!QApplication::focusWidget()&&old&&!closed_&&!openCancelled_&&!closing_&&old->isVisible()&&old->isEnabled())old->setFocus(reason);
        return false;
    };
    if(auto* focused=QApplication::focusWidget())focused->clearFocus();
    if(QApplication::focusWidget())return restore();
    const auto lost=binding(oldName,"LostFocus");
    if(!lost.trimmed().isEmpty()) {
        const auto result=runControlBinding(oldName,"LostFocus",lost);
        if(failed(result)||closed_||openCancelled_||closing_||QApplication::focusWidget())return restore();
    }
    if(!target||!target->isVisible()||!target->isEnabled())return restore();
    const auto result=runControlBinding(newName,"Enter",binding(newName,"Enter"));
    if(failed(result)||closed_||openCancelled_||closing_||QApplication::focusWidget()||!target||!target->isVisible()||!target->isEnabled())return restore();
    target->setFocus(reason);
    if(controlFocusOwner(QApplication::focusWidget())!=newName)return restore();
    const auto got=binding(newName,"GotFocus");
    if(!got.trimmed().isEmpty())(void)runControlBinding(newName,"GotFocus",got);
    return !closed_&&!openCancelled_;
}

void AccessFormPreview::dispatchControlFocusTransition(QWidget* oldWidget,QWidget* newWidget) {
    if (layout_.kind!=linaccess::AccessDocumentKind::Form || linkedSubform_ || dispatchingControlFocusEvents_ ||
        recordCommandRunning_ || loading_ || closed_ || openCancelled_ || closing_ || !oldWidget || !newWidget) return;
    const auto oldName=controlFocusOwner(oldWidget),newName=controlFocusOwner(newWidget);
    if(oldName.isEmpty() || newName.isEmpty() || oldName==newName ||
        controlFocusOwner(QApplication::focusWidget())!=newName || pendingControls_.contains(oldName)) return;
    QScopedValueRollback<bool> dispatching(dispatchingControlFocusEvents_,true);
    const auto binding=[&](const QString& name,bool received) {
        for(const auto& control:layout_.controls)if(control.name==name)return received?control.onGotFocus:control.onLostFocus;
        return QString{};
    };
    // These are post-transition notifications between two real controls in
    // the same document. No events are invented for a popup, modal dialog,
    // a different document or a control that never acquired focus.
    const auto lost=binding(oldName,false);
    if(!lost.trimmed().isEmpty()) {
        const auto result=runControlBinding(oldName,"LostFocus",lost);
        if(failed(result) || closed_ || openCancelled_ || controlFocusOwner(QApplication::focusWidget())!=newName)return;
    }
    const auto got=binding(newName,true);
    if(!got.trimmed().isEmpty())(void)runControlBinding(newName,"GotFocus",got);
}

bool AccessFormPreview::supportsControlDefault(const linaccess::AccessVisualControl& control) {
    return control.optionGroupIndex<0 && !control.multiSelect && (!control.locked || linaccess::nativeFormLockableControl(control.type,control.optionGroupIndex)) &&
        (control.type=="TextBox" || control.type=="ComboBox" || control.type=="ListBox" || control.type=="CheckBox" || control.type=="OptionButton" || control.type=="OptionGroup");
}
void AccessFormPreview::initializeControlDefaults(bool unbound) {
    if(layout_.kind!=linaccess::AccessDocumentKind::Form || (!unbound && (currentRecordIndex_!=0 || !directTable_ || !dataSourceAvailable_ || !layout_.allowAdditions))) return;
    QScopedValueRollback<bool> loading(loading_,true);
    QSet<int> initialized; QSet<QString> generated;
    const auto failed=[&](const linaccess::AccessVisualControl& control,int number) {
        auto* widget=controls_.value(control.name.toCaseFolded()).data(); if(!widget) return;
        widget->setProperty("la_default_error",number);
        auto* editor=qobject_cast<QLineEdit*>(widget); if(auto* combo=qobject_cast<QComboBox*>(widget)) editor=combo->lineEdit();
        if(editor) {
            if(!editor->property("la_default_placeholder").isValid()) editor->setProperty("la_default_placeholder",editor->placeholderText());
            editor->setPlaceholderText("#Fehler ("+QString::number(number)+")");
        } else {
            if(!widget->property("la_default_tooltip").isValid()) widget->setProperty("la_default_tooltip",widget->toolTip());
            widget->setToolTip("Standardwert nicht verfügbar ("+QString::number(number)+")");
        }
        if(status_) status_->setText("Standardwert nicht verfügbar ("+QString::number(number)+")");
    };
    bool generatedLoaded=false;
    QVector<int> order;for(int i=0;i<layout_.controls.size();++i)order.append(i);
    std::stable_sort(order.begin(),order.end(),[&](int a,int b){
        const auto& left=layout_.controls[a];const auto& right=layout_.controls[b];
        return left.section!=right.section?left.section<right.section:left.tabIndex<right.tabIndex;
    });
    for(const int at:order) {
        const auto& control=layout_.controls[at];
        if(control.defaultValue.isEmpty() || !supportsControlDefault(control) || control.controlSource.isEmpty()!=unbound || control.controlSource.startsWith('=')) continue;
        const int column=unbound ? -1 : columnIndex(control.controlSource,dataColumns_);
        if(!unbound && column<0) { failed(control,2465); continue; }
        if(!unbound && initialized.contains(column)) continue;
        try {
            if(!unbound) {
                if(!generatedLoaded) { generated=protectedFormFields(); generatedLoaded=true; }
                if(generated.contains(dataColumns_[column].toCaseFolded())) continue;
                initialized.insert(column);
                for(const auto& other:layout_.controls) if(columnIndex(other.controlSource,dataColumns_)==column && !other.defaultValue.isEmpty() && other.defaultValue!=control.defaultValue)
                    throw linaccess::VbaRuntimeError(3251,"Conflicting defaults for one field unsupported");
            }
            bool referencedDefault=false;
            const auto resolve=[&](const QString& name)->std::optional<linaccess::VbaValue> {
                if(!linaccess::nativeScalarDefaultReferenceControl(control.type)||control.tabPageIndex>=0||control.optionGroupIndex>=0)return {};
                const linaccess::AccessVisualControl* ref=nullptr;
                for(const auto& candidate:layout_.controls)if(candidate.name.compare(name,Qt::CaseInsensitive)==0){
                    if(ref)return {};ref=&candidate;
                }
                if(!ref||ref==&control||!linaccess::nativeScalarDefaultReferenceControl(ref->type)||ref->section!=control.section||
                   ref->tabPageIndex>=0||ref->optionGroupIndex>=0||ref->tabIndex>=control.tabIndex||
                   ref->controlSource.isEmpty()!=unbound||ref->controlSource.startsWith('='))return {};
                if(!unbound){
                    const int sourceColumn=columnIndex(ref->controlSource,dataColumns_);
                    if(sourceColumn<0||sourceColumn==column)return {};
                }
                const auto widget=controls_.value(ref->name.toCaseFolded());
                if(!widget||widget->property("la_default_error").toInt()!=0)return {};
                referencedDefault=true;
                return getFieldValue(ref->name.toUtf8().toStdString());
            };
            const auto external=[&](const QString& form,const QString& name)->std::optional<linaccess::VbaValue> {
                if(!linaccess::nativeScalarDefaultReferenceControl(control.type)||control.tabPageIndex>=0||control.optionGroupIndex>=0)return {};
                QPointer<AccessFormPreview> document;
                for(const auto& candidate:projectDocuments(db_)) {
                    if(!candidate||candidate.data()==this||candidate->layout_.kind!=linaccess::AccessDocumentKind::Form||
                        candidate->formName_.compare(form,Qt::CaseInsensitive)!=0)continue;
                    if(document)return {};document=candidate;
                }
                if(!document||document->loading_||document->changingRecordSource_||document->changingDataEntry_||!document->initialized_)return {};
                const linaccess::AccessVisualControl* ref=nullptr;
                for(const auto& candidate:document->layout_.controls)
                    if(candidate.name.compare(name,Qt::CaseInsensitive)==0){if(ref)return {};ref=&candidate;}
                if(!ref||!linaccess::nativeScalarDefaultReferenceControl(ref->type)||ref->tabPageIndex>=0||
                   ref->optionGroupIndex>=0||ref->controlSource.startsWith('='))return {};
                const auto widget=document->controls_.value(ref->name.toCaseFolded());
                if(!widget||widget->property("la_default_error").toInt()!=0)return {};
                const auto value=document->getFieldValue(ref->name.toUtf8().toStdString());
                if(!document||document->closed_||document->closing_||!projectDocuments(db_).contains(document))return {};
                referencedDefault=true;return value;
            };
            const auto value=linaccess::nativeControlDefaultLiteral(control.defaultValue,resolve,formName_,external);
            if(referencedDefault&&control.type=="OptionGroup"&&value.kind!=linaccess::VbaValue::Kind::Null) {
                if(value.kind!=linaccess::VbaValue::Kind::Number||!std::isfinite(value.number)||std::floor(value.number)!=value.number||
                   value.number<std::numeric_limits<qint32>::min()||value.number>std::numeric_limits<qint32>::max())
                    throw linaccess::VbaRuntimeError(5,"OptionGroup default must be an option value or Null");
                int matches=0;
                for(const auto& option:layout_.controls)
                    if(option.optionGroupIndex==at&&option.optionValue==static_cast<qint32>(value.number))++matches;
                if(matches!=1)throw linaccess::VbaRuntimeError(5,"OptionGroup default does not identify a unique option");
            }
            if(unbound) setFieldValue(control.name.toUtf8().toStdString(),value,true);
            else for(const auto& other:layout_.controls) if(columnIndex(other.controlSource,dataColumns_)==column && supportsControlDefault(other))
                setFieldValue(other.name.toUtf8().toStdString(),value,true);
        } catch(const std::exception& error) {
            const auto* typed=dynamic_cast<const linaccess::VbaRuntimeError*>(&error); const int number=typed ? typed->number : 3251;
            if(unbound) failed(control,number);
            else for(const auto& other:layout_.controls) if(columnIndex(other.controlSource,dataColumns_)==column) failed(other,number);
        }
    }
}

void AccessFormPreview::applyControlStates() {
    QSet<QString> generators;bool generatorMetadataFailed=false;
    if(directTable_ && dataSourceAvailable_) {
        try {generators=protectedFormFields();}
        catch(const linaccess::VbaRuntimeError&) {generatorMetadataFailed=true;}
    }
    const auto* store=conditionalStore(false);
    QVector<int> tabOrder;
    for (int index=0;index<layout_.controls.size();++index) {
        const auto& control=layout_.controls[index]; auto* widget=controls_.value(control.name.toCaseFolded()).data();
        if (!widget) continue;
        if(control.type=="Page") {auto* tabs=qobject_cast<QTabWidget*>(controls_.value(layout_.controls[control.tabOwnerIndex].name.toCaseFolded()).data());if(tabs){const int page=tabs->indexOf(widget);if(page>=0){const QSignalBlocker blocked(tabs);tabs->setTabEnabled(page,control.enabled);tabs->setTabVisible(page,control.visible);tabs->setProperty("la_last_tab_index",tabs->currentIndex());}}continue;}
        widget->setVisible(control.visible); widget->setEnabled(control.enabled && !(linkedSubform_ && (control.type=="CommandButton" || control.type=="ToggleButton")));
        const bool bound=!control.controlSource.isEmpty();
        const auto boundColumn=columnIndex(control.controlSource,dataColumns_);
        const bool generated=boundColumn>=0 && generators.contains(dataColumns_[boundColumn].toCaseFolded());
        const bool parentReadOnly=control.optionGroupIndex>=0 && controls_.value(layout_.controls[control.optionGroupIndex].name.toCaseFolded()) && controls_.value(layout_.controls[control.optionGroupIndex].name.toCaseFolded())->property("la_access_input_readonly").toBool();
        const bool readOnly=(linkedSubform_ && !linkedSubform_->editExisting) || parentReadOnly || generated || (bound && generatorMetadataFailed) || layout_.kind==linaccess::AccessDocumentKind::Report || control.locked || control.controlSource.startsWith('=') || (bound && (!directTable_ || formRecordsetDeletedOrdinal_ || (currentRecordIndex_==0 && !layout_.allowAdditions) || (currentRecordIndex_>0 && !layout_.allowEdits && !dirty_)));
        widget->setProperty("la_access_input_readonly",readOnly);
        if (auto* line=qobject_cast<QLineEdit*>(widget)) {
            const bool password=control.inputMask.compare("Password",Qt::CaseInsensitive)==0;
            const int requiredDigits=linaccess::nativeRequiredDigitMask(control.inputMask);
            const auto sqlType=line->property("la_sql_type").toString().toUpper();
            const bool textBinding=!bound||sqlType.contains("TEXT")||sqlType.contains("CHAR");
            const bool digitMask=requiredDigits>0&&control.type=="TextBox"&&layout_.kind==linaccess::AccessDocumentKind::Form&&control.format.isEmpty()&&textBinding;
            const auto dateLayout=linaccess::numericShortDateLayout(QLocale());
            const bool dateMask=control.inputMask=="99/99/00;0"&&control.type=="TextBox"&&
                layout_.kind==linaccess::AccessDocumentKind::Form&&boundColumn>=0&&sqlType.contains("DATE")&&
                dateLayout&&dateLayout->yearLast();
            const bool previouslyDateMask=line->property("la_short_date_mask").toBool();
            const bool unsupportedMask=!control.inputMask.isEmpty()&&!password&&!digitMask&&!dateMask;
            auto* previousDate=dynamic_cast<const RegionalDateMaskValidator*>(line->validator());
            if(previousDate&&(!dateMask||previousDate->locale()!=QLocale())) {
                line->setValidator(nullptr);const_cast<RegionalDateMaskValidator*>(previousDate)->deleteLater();previousDate=nullptr;
            }
            auto* previous=dynamic_cast<const RequiredDigitMaskValidator*>(line->validator());
            const int capacity=digitMask?static_cast<int>(control.inputMask.size()):0;
            if(previous&&(!digitMask||previous->digits()!=requiredDigits||previous->capacity()!=capacity)) {
                line->setValidator(nullptr);const_cast<RequiredDigitMaskValidator*>(previous)->deleteLater();previous=nullptr;
            }
            if(digitMask&&!previous)line->setValidator(new RequiredDigitMaskValidator(line,requiredDigits,capacity));
            if(dateMask&&!previousDate)line->setValidator(new RegionalDateMaskValidator(line,*dateLayout));
            line->setProperty("la_short_date_mask",dateMask);
            if(previouslyDateMask&&!dateMask&&!pendingControls_.contains(control.name)&&
               !line->property("la_format_owned_value").toBool()) {
                if(const auto prior=formattedControlValues_.take(control.name.toCaseFolded())) {
                    const QSignalBlocker blocked(line);setText(line,line->property("la_format_raw_text").toString(),prior->kind==linaccess::VbaValue::Kind::Null);
                }
                line->setProperty("la_short_date_edit_text",QVariant{});
            }
            if(dateMask&&!pendingControls_.contains(control.name)&&!formattedControlValues_.contains(control.name.toCaseFolded())) {
                try {const auto actual=getFieldValue(control.name.toStdString());displayFormattedControl(line,control.name,actual,textOf(line));}
                catch(const linaccess::VbaRuntimeError& error){line->setProperty("la_format_error",error.number);}
            }
            line->setProperty("la_required_digit_count",digitMask?requiredDigits:0);
            line->setProperty("la_digit_mask_capacity",capacity);
            line->setProperty("la_access_auto_tab",control.autoTab);
            line->setReadOnly(readOnly || unsupportedMask);
            // Password is an echo policy, not a transformation of the stored value.
            const bool passwordDisplay=password || control.inputMask.section(';',0,0).compare("Password",Qt::CaseInsensitive)==0;
            line->setEchoMode(passwordDisplay ? QLineEdit::Password : QLineEdit::Normal);
            if (passwordDisplay) {
                if (!line->property("la_password_original_style").isValid()) line->setProperty("la_password_original_style",line->styleSheet());
                const auto passwordStyle=line->property("la_password_original_style").toString()+"\nQLineEdit { lineedit-password-character: 42; lineedit-password-mask-delay: 0; }";
                if (line->styleSheet()!=passwordStyle) line->setStyleSheet(passwordStyle);
            } else if (line->property("la_password_original_style").isValid()) {
                line->setStyleSheet(line->property("la_password_original_style").toString()); line->setProperty("la_password_original_style",QVariant{});
            }
            if (unsupportedMask) {
                if (!line->property("la_mask_original_tooltip").isValid()) line->setProperty("la_mask_original_tooltip",line->toolTip());
                line->setToolTip("Access-Eingabemaske nicht unterstützt (3251); Benutzereingabe gesperrt.");
            } else if (line->property("la_mask_original_tooltip").isValid()) {
                line->setToolTip(line->property("la_mask_original_tooltip").toString()); line->setProperty("la_mask_original_tooltip",QVariant{});
            }
        }
        else if (auto* combo=qobject_cast<QComboBox*>(widget);combo && combo->lineEdit()) combo->lineEdit()->setReadOnly(readOnly);
        else if (auto* group=qobject_cast<QGroupBox*>(widget))
            for (auto* button:group->findChildren<QAbstractButton*>()) button->setProperty("la_access_input_readonly",readOnly);
        else if (auto* calendar=qobject_cast<QCalendarWidget*>(widget)) calendar->setEnabled(control.enabled && !calendar->property("la_calendar_bound").toBool());
        if(const auto owned=formattedControlValues_.value(control.name.toCaseFolded());owned && qobject_cast<QLineEdit*>(widget)) displayFormattedControl(widget,control.name,*owned,widget->property("la_format_raw_text").toString());
        // State-only refreshes may follow a completed calculation (e.g.
        // an original unbound register navigating its embedded basket).
        // Keep the last actually matched appearance, with the current
        // Enabled/Locked palette state. No expression is reevaluated here.
        const auto conditional=store?store->collections.value(control.name.toCaseFolded()):nullptr;
        if(conditional&&conditional->matchedAppearance){
            auto effective=control;const auto& style=*conditional->matchedAppearance;
            effective.foreColor=style.foreColor;effective.backColor=style.backColor;
            applyForeColor(widget,effective);applyControlBackground(widget,effective);
        }else{
            applyForeColor(widget,control);applyControlBackground(widget,control);
        }
        const bool focusable=!qobject_cast<QLabel*>(widget) && control.type!="Image" && control.type!="Rectangle" && control.type!="Line";
        if (focusable) {
            widget->setFocusPolicy(control.tabStop ? Qt::StrongFocus : Qt::ClickFocus);
            if (auto* combo=qobject_cast<QComboBox*>(widget);combo && combo->lineEdit()) combo->lineEdit()->setFocusPolicy(control.tabStop ? Qt::StrongFocus : Qt::ClickFocus);
            tabOrder.append(index);
        }
    }
    const auto section=[](const QString& name) { return name=="FormHeader" ? 0 : name=="FormFooter" ? 2 : 1; };
    std::stable_sort(tabOrder.begin(),tabOrder.end(),[&](int a,int b) {
        const auto& left=layout_.controls[a]; const auto& right=layout_.controls[b];
        const auto first=section(left.section),second=section(right.section);
        return first!=second ? first<second : left.tabIndex<right.tabIndex;
    });
    for (int index=1;index<tabOrder.size();++index)
        QWidget::setTabOrder(controls_.value(layout_.controls[tabOrder[index-1]].name.toCaseFolded()).data(),controls_.value(layout_.controls[tabOrder[index]].name.toCaseFolded()).data());
    updateRecordMarker();
    refreshFormDatasheet();
    refreshContinuousForm();
}

bool AccessFormPreview::continuousFormEditableCurrent() const {
    if(layout_.dataEntry&&layout_.allowAdditions) {
        // DataEntry membership comes from the same existing form query and
        // physical insert identities. Only the complete unfiltered,
        // unordered session rowset is admitted to this presentation.
        if(filterOn_||orderByOn_||rowIds_.size()!=dataEntryRows_.size())return false;
        QSet<qlonglong> seen;
        for(const auto& id:rowIds_) {
            bool valid=false;const auto physical=id.toLongLong(&valid);
            if(!valid||!dataEntryRows_.contains(physical)||seen.contains(physical))return false;
            seen.insert(physical);
        }
    }
    // The existing linked-edit path has a checked parameterized physical
    // projection and uses its ordinary master-membership guards on save.
    // The continuous view does not create its own writable recordset.
    const bool linkedEdit=linkedSubform_&&linkedSubform_->editExisting&&
        !linkedSubform_->currentEvent&&layout_.nativeQueryUpdateOnly&&
        !layout_.nativeQueryFullWrites&&recordParameters_&&
        layout_.recordSource==linkedSubform_->querySource&&physicalFormTable_==linkedSubform_->childTable&&
        !queryWritePredicate_.isEmpty()&&!recordIdentity_.isEmpty()&&
        queryWritePhysicalFields_==queryWriteVisibleFields_&&dataColumns_==queryWriteVisibleFields_&&
        (linkedValue_.has_value()||recordRows_.isEmpty())&&
        layout_.allowAdditions==(linkedSubform_->addNew&&linkedValue_.has_value())&&
        layout_.allowDeletions==(linkedSubform_->deleteExisting&&linkedValue_.has_value());
    const bool directSource=!layout_.nativeQueryUpdateOnly&&!linkedSubform_&&
        layout_.recordSource.trimmed().compare(physicalFormTable_,Qt::CaseInsensitive)==0;
    return layout_.defaultView==1&&layout_.recordsetType==0&&(layout_.allowEdits||layout_.allowAdditions)&&
        directTable_&&!dataTruncated_&&(directSource||linkedEdit)&&
        rowIds_.size()==recordRows_.size()&&!formRecordsetDeletedOrdinal_&&recordFieldEdits_.isEmpty()&&
        ((currentRecordIndex_==0&&(layout_.allowAdditions||recordRows_.isEmpty()))||(currentRecordIndex_>0&&currentRecordIndex_<=rowIds_.size()));
}
bool AccessFormPreview::canRenderContinuousForm() const {
    if(!dataSourceAvailable_||dataTruncated_||!subforms_.isEmpty()||closed_||openCancelled_||formRecordsetEditor_)return false;
    const bool editable=continuousFormEditableCurrent();
    // A linked child consumes its already verified rowset only: either a
    // read-only snapshot or the bounded existing-row edit path above.
    if(linkedSubform_) {
        if(linkedSubform_->currentEvent)return false;
        if(linkedSubform_->editExisting) {if(!editable)return false;}
        else if(linkedSubform_->addNew||linkedSubform_->deleteExisting||layout_.recordsetType!=2||
                layout_.allowEdits||layout_.allowAdditions||layout_.allowDeletions)return false;
    }
    if(insertionStarted_&&(!editable||!layout_.allowAdditions||currentRecordIndex_!=0))return false;
    if(!editable&&(dirty_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()))return false;
    try {
        const auto generated=editable?protectedFormFields():QSet<QString>{};
        return continuousFormPresentation(layout_,dataColumns_,dataTypes_,dataColumnTypes_,recordRows_,controls_,[](qint32 c){return resolveOleColor(c);},editable,generated,db_,formDatasheetDecimalShapes(db_,physicalFormTable_,dataTypes_,editable&&!layout_.nativeQueryUpdateOnly&&!linkedSubform_)).has_value();
    }catch(const std::exception&){return false;}
}

void AccessFormPreview::positionContinuousEditors() {
    auto* list=findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);
    if(!list||list->property("la_continuous_positioning").toBool())return;
    list->setProperty("la_continuous_positioning",true);
    const auto release=qScopeGuard([list]{list->setProperty("la_continuous_positioning",false);});
    const auto* delegate=dynamic_cast<const ContinuousFormDelegate*>(list->itemDelegate());
    auto* canvas=findChild<QWidget*>("access-form-canvas");if(!canvas)return;
    const auto* model=dynamic_cast<const FormDatasheetModel*>(list->model());
    const int row=currentRecordIndex_==0&&model&&model->isNewRow(recordRows_.size())?static_cast<int>(recordRows_.size()):currentRecordIndex_-1;
    const bool active=delegate&&property("la_form_continuous_editable").toBool()&&property("la_form_continuous_active").toBool()&&model&&row>=0&&row<model->rowCount();
    const auto rect=active?list->visualRect(model->index(row,0)):QRect{};
    if(active&&!rect.isValid())return; // Transient item layout is not a view switch.
    const QScopedValueRollback<bool> loading(loading_,true);
    for(const auto& control:layout_.controls) {
        auto* widget=controls_.value(control.name.toCaseFolded()).data();
        if(!widget||(!qobject_cast<QLineEdit*>(widget)&&!qobject_cast<QCheckBox*>(widget)&&!qobject_cast<QComboBox*>(widget)))continue;
        const ContinuousFormPart* part=nullptr;
        if(active&&rect.isValid())for(const auto& item:delegate->presentation.parts)if(item.controlName==control.name){part=&item;break;}
        if(!part) {
            if(widget->parentWidget()==list->viewport()&&widget->property("la_continuous_home").isValid()) {
                const auto home=widget->property("la_continuous_home").toRect();
                widget->setParent(canvas);widget->setGeometry(home);widget->setProperty("la_continuous_home",QVariant{});
                widget->setVisible(control.visible);
            }
            continue;
        }
        if(widget->parentWidget()!=list->viewport()) {
            if(widget->parentWidget()!=canvas)continue;
            widget->setProperty("la_continuous_home",widget->geometry());
            widget->setParent(list->viewport());widget->show();
        }
        const auto target=part->rectangle.translated(rect.topLeft()+QPoint(delegate->presentation.markerWidth,0));
        if(widget->geometry()!=target)widget->setGeometry(target);
        if(widget->isHidden())widget->show();
        widget->raise();
    }
}

void AccessFormPreview::buildContinuousForm(QHBoxLayout* body) {
    if(!body||findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly))return;
    auto* list=new ContinuousFormView(this);list->setObjectName("access-form-continuous");list->setAccessibleName("Endlosformular");
    auto* model=new FormDatasheetModel(list);list->setModel(model);list->setModelColumn(0);
    list->setItemDelegate(new ContinuousFormDelegate(list));list->setEditTriggers(QAbstractItemView::NoEditTriggers);
    list->setSelectionMode(QAbstractItemView::SingleSelection);list->setUniformItemSizes(true);
    list->setMovement(QListView::Static);list->setResizeMode(QListView::Adjust);list->setWrapping(false);
    list->setVerticalScrollMode(QAbstractItemView::ScrollPerPixel);list->setHorizontalScrollMode(QAbstractItemView::ScrollPerPixel);
    list->viewport()->setObjectName("access-form-continuous-viewport");
    list->installEventFilter(this);list->viewport()->installEventFilter(this);
    list->positionEditors=[this]{positionContinuousEditors();};
    list->clickEditor=[this,list](const QPoint& point) {
        if(!property("la_form_continuous_active").toBool()||loading_||navigating_||closed_||openCancelled_)return;
        const auto index=list->indexAt(point);const auto* delegate=dynamic_cast<const ContinuousFormDelegate*>(list->itemDelegate());
        const auto* model=dynamic_cast<const FormDatasheetModel*>(list->model());
        if(!delegate||!model||!index.isValid()||(model->isNewRow(index.row())?0:index.row()+1)!=currentRecordIndex_)return;
        const auto rowRect=list->visualRect(index);
        const int markerWidth=delegate->presentation.markerWidth;
        if(markerWidth>0&&QRect(rowRect.left(),rowRect.top(),markerWidth,rowRect.height()).contains(point)) {
            if(currentRecordIndex_>0&&!model->isNewRow(index.row())) {
                ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                try{selectCurrentRecordForCommand();}
                catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText("Datensatz nicht markiert ("+QString::number(error.number)+").");}
                catch(const std::exception&){if(status_)status_->setText("Datensatz nicht markiert.");}
            }
            return;
        }
        if(!property("la_form_continuous_editable").toBool())return;
        const auto origin=rowRect.topLeft()+QPoint(markerWidth,0);
        for(const auto& part:delegate->presentation.parts)if(!part.controlName.isEmpty()&&part.rectangle.translated(origin).contains(point)) {
            auto* widget=controls_.value(part.controlName.toCaseFolded()).data();
            if(widget&&widget->isVisible()&&widget->isEnabled()&&widget->parentWidget()==list->viewport()) {
                if(auto* field=qobject_cast<QLineEdit*>(widget)) {
                    field->setFocus(Qt::MouseFocusReason);field->setCursorPosition(field->cursorPositionAt(field->mapFrom(list->viewport(),point)));
                } else if(auto* combo=dynamic_cast<AccessComboBox*>(widget);combo&&part.combo) {
                    const bool arrow=combo->acceptsRepeatedPopup(combo->mapFrom(list->viewport(),point));
                    combo->setFocus(Qt::MouseFocusReason);
                    if(arrow&&!combo->property("la_access_input_readonly").toBool())combo->showPopup();
                } else if(auto* box=dynamic_cast<AccessCheckBox*>(widget);box&&part.checkbox) {
                    // A passive-row click first selects the actual record.
                    // Only the real checkbox's hit area toggles its bound
                    // control, through the ordinary signal/save pipeline.
                    if(box->acceptsRepeatedClick(box->mapFrom(list->viewport(),point))) {
                        box->setFocus(Qt::MouseFocusReason);
                        if(!box->property("la_access_input_readonly").toBool())box->click();
                    }
                }
            }
            break;
        }
    };
    auto* column=new QVBoxLayout;column->setSpacing(0);
    auto* header=new ContinuousFormBand(list,this);header->setObjectName("access-form-continuous-header");
    auto* footer=new ContinuousFormBand(list,this);footer->setObjectName("access-form-continuous-footer");
    header->hide();footer->hide();list->hide();
    column->addWidget(header);column->addWidget(list,1);column->addWidget(footer);body->addLayout(column,1);
    connect(list->selectionModel(),&QItemSelectionModel::currentChanged,this,[this,model](const QModelIndex& now,const QModelIndex&) {
        if(!property("la_form_continuous_active").toBool()||!now.isValid()||loading_||navigating_||closed_||openCancelled_)return;
        const int target=model->isNewRow(now.row())?0:now.row()+1;
        if(target!=currentRecordIndex_)selectRecord(target);
        syncContinuousFormSelection();
    });
}

void AccessFormPreview::syncContinuousFormSelection() {
    if(!property("la_form_continuous_active").toBool())return;
    auto* list=findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);if(!list||!list->model()||!list->selectionModel())return;
    const QSignalBlocker blocked(list->selectionModel());
    const auto* model=dynamic_cast<const FormDatasheetModel*>(list->model());
    const int row=currentRecordIndex_==0&&model&&model->isNewRow(recordRows_.size())?static_cast<int>(recordRows_.size()):currentRecordIndex_-1;
    if(row<0||row>=list->model()->rowCount()){list->selectionModel()->clear();return;}
    const auto index=list->model()->index(row,0);
    if(list->currentIndex()!=index){list->selectionModel()->setCurrentIndex(index,QItemSelectionModel::ClearAndSelect);list->scrollTo(index,QAbstractItemView::EnsureVisible);}
}

void AccessFormPreview::refreshContinuousForm() {
    auto* list=findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);if(!list)return;
    auto* model=dynamic_cast<FormDatasheetModel*>(list->model());
    auto* delegate=dynamic_cast<ContinuousFormDelegate*>(list->itemDelegate());if(!model||!delegate)return;
    auto* scroll=findChild<QScrollArea*>("access-form-scroll-area",Qt::FindDirectChildrenOnly);
    auto* header=dynamic_cast<ContinuousFormBand*>(findChild<QWidget*>("access-form-continuous-header",Qt::FindDirectChildrenOnly));
    auto* footer=dynamic_cast<ContinuousFormBand*>(findChild<QWidget*>("access-form-continuous-footer",Qt::FindDirectChildrenOnly));
    const QSignalBlocker blocked(list->selectionModel());
    const auto fallback=[&] {
        setProperty("la_form_continuous_active",false);setProperty("la_form_continuous_editable",false);positionContinuousEditors();
        list->hide();model->replace({},{});
        if(header)header->hide();if(footer)footer->hide();
        if(scroll&&!property("la_form_datasheet_active").toBool())scroll->show();
        updateRecordMarker();
    };
    // Combo choices normally load on dropdown; continuous passive rows
    // already need their captions. Load only proved static lookups into
    // the same actual controls used by the current record.
    if(openingFormView_==1&&layout_.defaultView==1&&dataSourceAvailable_&&
       (layout_.recordsetType==2||(!layout_.allowEdits&&!layout_.allowAdditions)||continuousFormEditableCurrent())&&layout_.events.isEmpty()&&!closed_&&!openCancelled_) {
        for(const auto& control:layout_.controls)if(control.type=="ComboBox"&&control.visible&&control.displayWhen!=1) {
            auto* combo=qobject_cast<QComboBox*>(controls_.value(control.name.toCaseFolded()).data());
            if(combo&&!combo->property("la_rows_loaded").toBool()) {
                try {
                    if(continuousFormEditableCurrent()) {
                        const int field=columnIndex(control.controlSource,dataColumns_);
                        if(field<0||!linaccess::nativeEditableContinuousComboShape(control,dataTypes_.value(dataColumns_[field].toCaseFolded(),dataColumnTypes_.value(field)).toUpper()))
                            {fallback();return;}
                    }
                    (void)continuousComboProof(db_,control,dataColumns_,dataTypes_,dataColumnTypes_,recordRows_);
                    requeryControl(control.name.toStdString());
                }catch(const std::exception&){fallback();return;}
            }
        }
    }
    if(openingFormView_!=1||!canRenderContinuousForm()){fallback();return;}
    const bool editable=continuousFormEditableCurrent();
    const auto generated=editable?protectedFormFields():QSet<QString>{};
    auto projection=continuousFormPresentation(layout_,dataColumns_,dataTypes_,dataColumnTypes_,recordRows_,controls_,[](qint32 c){return resolveOleColor(c);},editable,generated,db_,formDatasheetDecimalShapes(db_,physicalFormTable_,dataTypes_,editable&&!layout_.nativeQueryUpdateOnly&&!linkedSubform_));
    if(!projection){fallback();return;}
    const bool sizeChanged=delegate->presentation.rowSize!=projection->rowSize;
    projection->dirty=dirty_;projection->recordSelected=recordSelected_;
    delegate->presentation=*projection;
    const bool changed=model->replace(recordRows_,projection->columns,false,projection->editable&&layout_.allowAdditions);
    if(changed||sizeChanged)list->doItemsLayout();
    list->setHorizontalScrollBarPolicy(layout_.scrollBars&1?Qt::ScrollBarAsNeeded:Qt::ScrollBarAlwaysOff);
    list->setVerticalScrollBarPolicy(layout_.scrollBars&2?Qt::ScrollBarAsNeeded:Qt::ScrollBarAlwaysOff);
    setProperty("la_form_continuous_editable",projection->editable);
    setProperty("la_form_continuous_active",true);if(scroll)scroll->hide();list->show();
    if(header)header->apply(projection->header,projection->markerWidth,projection->rowSize.width());
    if(footer)footer->apply(projection->footer,projection->markerWidth,projection->rowSize.width());
    syncContinuousFormSelection();positionContinuousEditors();updateRecordMarker();list->viewport()->update();
}

void AccessFormPreview::positionFormDatasheetLookupEditor() {
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    if(!grid||grid->property("la_sheet_lookup_positioning").toBool())return;
    auto* canvas=findChild<QWidget*>("access-form-canvas");if(!canvas)return;
    grid->setProperty("la_sheet_lookup_positioning",true);
    const auto release=qScopeGuard([grid]{grid->setProperty("la_sheet_lookup_positioning",false);});
    const auto* model=dynamic_cast<const FormDatasheetModel*>(grid->model());
    const auto index=grid->currentIndex();
    const bool active=model&&property("la_form_datasheet_active").toBool()&&property("la_form_datasheet_editable").toBool()&&
        !recordSelected_&&model->lookupEditor(index)&&(model->isNewRow(index.row())?0:index.row()+1)==currentRecordIndex_;
    const auto selected=active?model->columnNames().value(index.column()):QString{};
    const auto rect=active?grid->visualRect(index):QRect{};
    if(active&&!rect.isValid())return;
    const QScopedValueRollback<bool> loading(loading_,true);
    // Restore every inactive editor before moving the currently selected
    // real control. A view switch must leave its original design geometry.
    for(const auto& control:layout_.controls)if(control.type=="ComboBox") {
        auto* combo=dynamic_cast<AccessComboBox*>(controls_.value(control.name.toCaseFolded()).data());if(!combo)continue;
        if(control.name!=selected) {
            if(combo->parentWidget()==grid->viewport()&&combo->property("la_sheet_lookup_home").isValid()) {
                const auto home=combo->property("la_sheet_lookup_home").toRect();
                combo->setParent(canvas);combo->setGeometry(home);combo->setProperty("la_sheet_lookup_home",QVariant{});combo->setVisible(control.visible);
            }
            continue;
        }
        if(combo->parentWidget()!=grid->viewport()) {
            if(combo->parentWidget()!=canvas)continue;
            combo->setProperty("la_sheet_lookup_home",combo->geometry());combo->setParent(grid->viewport());
        }
        if(combo->geometry()!=rect)combo->setGeometry(rect);
        if(combo->isHidden())combo->show();combo->raise();
    }
}

void AccessFormPreview::buildFormDatasheet(QHBoxLayout* body) {
    if(!body||findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly))return;
    auto* grid=new FormDatasheetView(this);grid->setObjectName("access-form-datasheet");grid->setAccessibleName("Formulardatenblatt");
    auto* datasheetModel=new FormDatasheetModel(grid);grid->setModel(datasheetModel);
    auto* datasheetDelegate=new FormDatasheetDelegate(grid);
    datasheetDelegate->documentKeyRequested=[this](QKeyEvent* event){return handleDocumentKey(event);};
    datasheetDelegate->newlineOnEnter=[this,grid,datasheetModel](const QPersistentModelIndex& cell){
        if(!property("la_form_datasheet_active").toBool()||closed_||closing_||openCancelled_||loading_||navigating_||
           grid->model()!=datasheetModel||!cell.isValid()||cell.model()!=datasheetModel||cell!=grid->currentIndex()||
           (datasheetModel->isNewRow(cell.row())?0:cell.row()+1)!=currentRecordIndex_)return false;
        const auto name=datasheetModel->columnNames().value(cell.column());
        for(const auto& control:layout_.controls)if(control.type=="TextBox"&&control.name==name)return control.enterKeyBehavior;
        return false;
    };
    datasheetDelegate->fieldShortcut=[this,grid,datasheetModel](const QPersistentModelIndex& cell,bool fieldDefault) {
        if(!property("la_form_datasheet_active").toBool()||closed_||closing_||openCancelled_||loading_||navigating_||recordSelected_||
           grid->model()!=datasheetModel||!cell.isValid()||cell.model()!=datasheetModel||cell!=grid->currentIndex()||!(cell.flags()&Qt::ItemIsEditable)||
           (datasheetModel->isNewRow(cell.row())?0:cell.row()+1)!=currentRecordIndex_)return false;
        const auto name=datasheetModel->columnNames().value(cell.column());
        auto* line=qobject_cast<QLineEdit*>(controls_.value(name.toCaseFolded()).data());
        try{return applyFormFieldShortcut(line,fieldDefault,true,true);}
        catch(const std::exception& error){if(status_)status_->setText(QString::fromUtf8(error.what()));return false;}
    };
    datasheetDelegate->undoPendingField=[this,grid,datasheetModel](const QPersistentModelIndex& target)->int {
        if(!property("la_form_datasheet_active").toBool()||closed_||closing_||openCancelled_||loading_||navigating_||
           grid->model()!=datasheetModel||target!=grid->currentIndex()||!target.isValid()||target.model()!=datasheetModel||
           (datasheetModel->isNewRow(target.row())?0:target.row()+1)!=currentRecordIndex_)return -1;
        const auto name=datasheetModel->columnNames().value(target.column());
        if(name.isEmpty()||!pendingControls_.contains(name))return 0;
        if(!editOriginals_.contains(name))return -1;
        if(!undoControlEdit(name)||pendingControls_.contains(name))return -1;
        refreshFormDatasheet();return 1;
    };
    grid->setItemDelegate(datasheetDelegate);grid->setEditTriggers(QAbstractItemView::NoEditTriggers);
    datasheetModel->editCell=[this](int row,const FormDatasheetModel::Column& column,const QVariant& value) {
        const bool newCell=layout_.allowAdditions&&currentRecordIndex_==0&&row==recordRows_.size();
        const bool existingCell=layout_.allowEdits&&row>=0&&row<rowIds_.size()&&row==currentRecordIndex_-1;
        if(!property("la_form_datasheet_editable").toBool()||!directTable_||!dataSourceAvailable_||(!newCell&&!existingCell)||
           loading_||navigating_||closed_||closing_||openCancelled_||recordCommandRunning_||formRecordsetEditor_)return false;
        if(column.checkbox) {
            auto* box=dynamic_cast<AccessCheckBox*>(controls_.value(column.name.toCaseFolded()).data());
            bool valid=false;const int desired=value.toInt(&valid);
            if(!box||!valid||!box->isEnabled()||box->property("la_access_input_readonly").toBool()||desired<0||desired>2)return false;
            const int next=box->isTristate()?(static_cast<int>(box->checkState())+1)%3:box->checkState()==Qt::Checked?Qt::Unchecked:Qt::Checked;
            if(desired!=next)return false;
            try {ensureWritableControl(column.name.toStdString());box->click();
                if(closed_||openCancelled_||box->property("la_insert_rejected").toBool())return false;
                updateDirtyFromRecord();refreshFormDatasheet();
                return box->checkState()==desired&&!pendingControls_.contains(column.name);
            }catch(const std::exception&){return false;}
        }
        if(value.metaType().id()!=QMetaType::QString)return false;
        auto* line=qobject_cast<QLineEdit*>(controls_.value(column.name.toCaseFolded()).data());
        if(!line||line->isReadOnly()||!line->isEnabled()||value.toString().size()>line->maxLength())return false;
        const auto text=value.toString();
        const bool date=column.type=="DATETIME"||column.type=="DATE";
        const bool numeric=datasheetTypedNumeric(column.type);
        // Formatted numeric and Date editors retain canonical raw
        // input separately from the localized presentation.
        const auto raw=(date||numeric)&&!bufferedTextControls_.contains(column.name)&&formattedControlValues_.contains(column.name.toCaseFolded())?line->property("la_format_raw_text").toString():line->text();
        if(raw==text) {
            // Untouched blank Null/date-time is not silently rewritten.
            // A previously refused typed draft still needs its ordinary
            // validation; equality with the buffered text is not acceptance.
            if(pendingControls_.contains(column.name)) {
                if(!commitControl(column.name)){refreshFormDatasheet();return false;}
                updateDirtyFromRecord();refreshFormDatasheet();
            }
            return true;
        }
        try {
            ensureWritableControl(column.name.toStdString());
            rememberControlEdit(line);if(!editOriginals_.contains(column.name))return false;
            clearDefaultError(line);bufferedTextControls_.insert(column.name);pendingControls_.insert(column.name);
            {
                QScopedValueRollback<bool> loading(loading_,true);
                setText(line,text,false);line->setProperty("la_null",false);
                line->setProperty("la_vba_kind",static_cast<int>(linaccess::VbaValue::Kind::Text));
                line->setProperty("la_digit_mask_user_edit",date);
                line->setProperty("la_grid_numeric_edit",numeric);
            }
            markDirty(column.name,true);
            if(closed_||openCancelled_||line->property("la_insert_rejected").toBool()||!dispatchBufferedTextDirty(column.name,line))return false;
            if(!commitControl(column.name)){refreshFormDatasheet();return false;}
            // Cell validation updates the bound draft, not storage;
            // navigation / Save / Undo retain normal form semantics.
            updateDirtyFromRecord();refreshFormDatasheet();return true;
        }catch(const std::exception&){return false;}
    };
    grid->setSelectionMode(QAbstractItemView::SingleSelection);grid->setSelectionBehavior(QAbstractItemView::SelectItems);
    grid->setSortingEnabled(false);grid->horizontalHeader()->setSectionsMovable(false);
    grid->horizontalHeader()->setSectionResizeMode(QHeaderView::Fixed);
    grid->horizontalHeader()->setMinimumSectionSize(0);
    grid->verticalHeader()->setSectionResizeMode(QHeaderView::Fixed);
    grid->verticalHeader()->setSectionsClickable(true);
    grid->verticalHeader()->viewport()->setMouseTracking(true);
    // Capture row-selector clicks before Qt's default row selection.
    // The form, not the table widget, owns the active record.
    grid->viewport()->setObjectName("access-form-datasheet-viewport");
    grid->verticalHeader()->viewport()->setObjectName("access-form-datasheet-row-selector");
    grid->horizontalHeader()->viewport()->setObjectName("access-form-datasheet-column-header");
    grid->installEventFilter(this);grid->viewport()->installEventFilter(this);
    grid->verticalHeader()->viewport()->installEventFilter(this);
    grid->horizontalHeader()->viewport()->installEventFilter(this);
    grid->hide();body->addWidget(grid,1);
    grid->positionEditor=[this]{positionFormDatasheetLookupEditor();};
    connect(grid->horizontalHeader(),&QHeaderView::sectionResized,this,[this]{positionFormDatasheetLookupEditor();});
    connect(grid->horizontalHeader(),&QHeaderView::sectionMoved,this,[this]{positionFormDatasheetLookupEditor();});
    connect(grid->verticalHeader(),&QHeaderView::sectionResized,this,[this]{positionFormDatasheetLookupEditor();});
    connect(grid->selectionModel(),&QItemSelectionModel::currentChanged,this,[this,grid,datasheetModel](const QModelIndex& current,const QModelIndex&) {
        if(!property("la_form_datasheet_active").toBool()||!current.isValid()||loading_||navigating_||closed_||openCancelled_)return;
        const bool fresh=datasheetModel->isNewRow(current.row());
        const int target=fresh?0:current.row()+1;
        const bool lookup=datasheetModel->lookupEditor(current);
        const auto field=lookup?datasheetModel->columnNames().value(current.column()):QString{};
        const auto identity=lookup&&!fresh?rowIds_.value(current.row()):QVariant{};
        if(target!=currentRecordIndex_) {
            selectRecord(target);
            // Saving the previous record may reset the model and clear
            // its selected column. Recover only the exact accepted
            // physical record/new slot and the requested lookup field.
            if(lookup&&!closed_&&!openCancelled_&&property("la_form_datasheet_active").toBool()&&
                (fresh?currentRecordIndex_==0:currentRecordIndex_>0&&!identity.isNull()&&rowIds_.value(currentRecordIndex_-1)==identity)) {
                const int row=fresh?static_cast<int>(recordRows_.size()):currentRecordIndex_-1;
                const int column=datasheetModel->columnNames().indexOf(field);const auto cell=datasheetModel->index(row,column);
                if(datasheetModel->lookupEditor(cell)) {
                    const QSignalBlocker blocked(grid->selectionModel());grid->selectionModel()->setCurrentIndex(cell,QItemSelectionModel::ClearAndSelect);
                }
            }
        }
        syncFormDatasheetSelection();
    });
}

void AccessFormPreview::syncFormDatasheetSelection() {
    if(!property("la_form_datasheet_active").toBool())return;
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    if(!grid||!grid->model()||!grid->selectionModel())return;
    const auto position=qScopeGuard([this]{positionFormDatasheetLookupEditor();});
    const QSignalBlocker blocked(grid->selectionModel());
    const auto* model=dynamic_cast<const FormDatasheetModel*>(grid->model());
    const int row=currentRecordIndex_==0&&model&&model->isNewRow(recordRows_.size())?static_cast<int>(recordRows_.size()):currentRecordIndex_-1;
    if(row<0||row>=grid->model()->rowCount()||grid->model()->columnCount()==0) {
        grid->selectionModel()->clear();return;
    }
    const auto column=qBound(0,grid->currentIndex().column(),grid->model()->columnCount()-1);
    const auto index=grid->model()->index(row,column);
    const auto extend=grid->property("la_form_extend_selection").toMap();
    if(!recordSelected_&&!extend.isEmpty()&&currentRecordIndex_>0&&
        (!property("la_form_datasheet_editable").toBool()||
         (property("la_form_column_range_capable").toBool()&&linaccess::nativeFormColumnRangeEventFree(layout_)))&&
        !dirty_&&!dataTruncated_) {
        QVector<int> visible;
        for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
            const int logical=grid->horizontalHeader()->logicalIndex(visual);
            if(!grid->isColumnHidden(logical))visible.append(logical);
        }
        const int anchorRow=extend.value("row").toInt(),endRow=extend.value("endRow").toInt();
        const int anchorColumn=extend.value("column").toInt(),endColumn=extend.value("endColumn").toInt();
        const bool programmatic=extend.value("programmatic").toBool();
        const int top=programmatic?extend.value("rectTop").toInt():qMin(anchorRow,endRow);
        const int bottom=programmatic?top+extend.value("rectHeight").toInt()-1:qMax(anchorRow,endRow);
        const int left=programmatic?extend.value("rectLeft").toInt():qMin(anchorColumn,endColumn);
        const int right=programmatic?left+extend.value("rectWidth").toInt()-1:qMax(anchorColumn,endColumn);
        if(anchorRow==row&&top>=0&&bottom<recordRows_.size()&&left>=0&&right<visible.size()&&
            qint64(bottom-top+1)*(right-left+1)<=1000000) {
            QItemSelection cells;
            for(int visual=left;visual<=right;++visual)
                cells.select(grid->model()->index(top,visible[visual]),grid->model()->index(bottom,visible[visual]));
            grid->selectionModel()->setCurrentIndex(index,QItemSelectionModel::NoUpdate);
            grid->selectionModel()->select(cells,QItemSelectionModel::ClearAndSelect);
            grid->viewport()->update();return;
        }
    }
    if(!extend.isEmpty()) {
        if(status_&&status_->text()=="EXT")status_->setText(extend.value("status").toString());
        grid->setProperty("la_form_extend_selection",QVariant{});
    }
    const auto columnAnchor=grid->property("la_form_column_anchor");
    if(!recordSelected_&&columnAnchor.isValid()&&currentRecordIndex_>0&&
        (!property("la_form_datasheet_editable").toBool()||
         (property("la_form_column_range_capable").toBool()&&linaccess::nativeFormColumnRangeEventFree(layout_)))&&
        !dirty_&&!dataTruncated_) {
        QVector<int> visible;
        for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
            const int logical=grid->horizontalHeader()->logicalIndex(visual);
            if(!grid->isColumnHidden(logical))visible.append(logical);
        }
        const int anchor=columnAnchor.toInt(),tail=grid->property("la_form_column_tail").toInt();
        const int first=qMin(anchor,tail),last=qMax(anchor,tail);
        if(first>=0&&last<visible.size()&&!recordRows_.isEmpty()&&qint64(last-first+1)*recordRows_.size()<=1000000) {
            QItemSelection columns;
            for(int visual=first;visual<=last;++visual)
                columns.select(grid->model()->index(0,visible[visual]),grid->model()->index(recordRows_.size()-1,visible[visual]));
            grid->selectionModel()->setCurrentIndex(index,QItemSelectionModel::NoUpdate);
            grid->selectionModel()->select(columns,QItemSelectionModel::ClearAndSelect);
            grid->viewport()->update();return;
        }
    }
    if(columnAnchor.isValid()) {
        // A permission/view change may invalidate the editable range
        // without resetting the model; retire the explicit selection.
        grid->setProperty("la_form_column_anchor",QVariant{});
        grid->setProperty("la_form_column_tail",QVariant{});
    }
    if(recordSelected_&&currentRecordIndex_>0) {
        grid->selectionModel()->setCurrentIndex(index,QItemSelectionModel::ClearAndSelect|QItemSelectionModel::Rows);
        const auto tail=grid->property("la_form_record_tail");
        const bool all=grid->property("la_form_record_all").toBool();
        if((all||tail.isValid())&&(!property("la_form_datasheet_editable").toBool()||property("la_form_multi_delete_capable").toBool())&&
            (all||(tail.toInt()>=0&&tail.toInt()<recordRows_.size()))) {
            const int first=all?0:qMin(row,tail.toInt()),last=all?int(recordRows_.size())-1:qMax(row,tail.toInt());
            grid->selectionModel()->select(QItemSelection(grid->model()->index(first,0),grid->model()->index(last,grid->model()->columnCount()-1)),QItemSelectionModel::ClearAndSelect);
        }
        grid->viewport()->update();
    } else if(grid->selectionModel()->selectedIndexes().size()>1) {
        grid->selectionModel()->setCurrentIndex(index,QItemSelectionModel::ClearAndSelect);
        grid->viewport()->update();
    } else if(grid->currentIndex()!=index)grid->setCurrentIndex(index);
}
bool AccessFormPreview::formDatasheetEditableCurrent() const {
    const bool newSelected=currentRecordIndex_==0&&layout_.allowAdditions;
    const bool authoredFullQuery=layout_.nativeAuthoredDatasheet&&layout_.nativeQueryFullWrites&&
        queryWritePredicate_.isEmpty()&&!recordParameters_&&!filterOn_&&!orderByOn_;
    // Explicitly authored query forms with a proven physical projection
    // can expose the same existing-row editor in Datasheet View. Neither
    // a filtered/parameterized source nor a checked joined target gains
    // insertion, deletion, or DataEntry through this presentation.
    const bool authoredExistingQuery=layout_.nativeAuthoredDatasheet&&layout_.nativeQueryUpdateOnly&&
        !layout_.nativeQueryFullWrites&&layout_.allowEdits&&!layout_.allowAdditions&&!layout_.allowDeletions&&!layout_.dataEntry&&
        !queryWriteSql_.isEmpty()&&!recordIdentity_.isEmpty()&&queryWriteVisibleFields_==dataColumns_&&
        queryWritePhysicalFields_.size()==dataColumns_.size()&&!queryWritePhysicalFields_.isEmpty();
    return directTable_&&(!layout_.nativeQueryUpdateOnly||partialDatasheetQuery_||authoredFullQuery||authoredExistingQuery)&&!linkedSubform_&&!dataTruncated_&&
        layout_.recordsetType==0&&(layout_.allowEdits||layout_.allowAdditions||layout_.allowDeletions)&&
        (newSelected||(currentRecordIndex_==0&&recordRows_.isEmpty())||(currentRecordIndex_>0&&currentRecordIndex_<=rowIds_.size()))&&rowIds_.size()==recordRows_.size()&&
        !formRecordsetDeletedOrdinal_&&recordFieldEdits_.isEmpty();
}

void AccessFormPreview::refreshFormDatasheet() {
    if(property("la_form_lookup_refresh").toBool())return;
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    if(!grid)return;
    auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());if(!model)return;
    auto* scroll=findChild<QScrollArea*>("access-form-scroll-area",Qt::FindDirectChildrenOnly);
    const QSignalBlocker selection(grid->selectionModel());
    const auto cancelRowGesture=[&] {
        auto* selector=grid->verticalHeader()->viewport();
        selector->setProperty("la_form_row_gesture",QVariant{});
        selector->setProperty("la_form_record_drag",QVariant{});
        selector->unsetCursor();
        if(auto* guide=grid->viewport()->findChild<QRubberBand*>("access-form-row-height-guide",Qt::FindDirectChildrenOnly))guide->hide();
    };
    const auto fallback=[&] {
        cancelRowGesture();
        grid->setProperty("la_form_header_serial",grid->property("la_form_header_serial").toULongLong()+1);grid->setProperty("la_form_pending_gesture",QVariant{});grid->horizontalHeader()->viewport()->setProperty("la_form_header_gesture",QVariant{});
        grid->horizontalHeader()->setSectionsMovable(false);grid->horizontalHeader()->setSectionResizeMode(QHeaderView::Fixed);
        const auto extend=grid->property("la_form_extend_selection").toMap();
        if(!extend.isEmpty()&&status_&&status_->text()=="EXT")status_->setText(extend.value("status").toString());
        grid->setProperty("la_form_extend_selection",QVariant{});
        grid->setProperty("la_form_column_anchor",QVariant{});grid->setProperty("la_form_column_tail",QVariant{});
        setProperty("la_form_datasheet_active",false);setProperty("la_form_datasheet_editable",false);setProperty("la_form_multi_delete_capable",false);setProperty("la_form_column_range_capable",false);positionFormDatasheetLookupEditor();grid->setEditTriggers(QAbstractItemView::NoEditTriggers);grid->hide();model->replace({},{});
        if(scroll)scroll->show();updateRecordMarker();
    };
    // Existing form edit policy remains mutable. Never conceal a pending
    // normal-form draft by switching back to this read-only presentation.
    if(!dataSourceAvailable_||formRecordsetEditor_){fallback();return;}
    const bool newSelected=currentRecordIndex_==0&&layout_.allowAdditions;
    const bool editableTable=formDatasheetEditableCurrent();
    const bool draftPending=dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty();
    if((!editableTable&&draftPending)||(editableTable&&!newSelected&&!layout_.allowEdits&&draftPending)){fallback();return;}
    QSet<QString> generated;
    if(editableTable)try {generated=protectedFormFields();}catch(const linaccess::VbaRuntimeError&){fallback();return;}
    auto projection=formDatasheetColumns(layout_,dataColumns_,dataTypes_,dataColumnTypes_,!subforms_.isEmpty(),loadedTotalsSource_,editableTable,generated,partialDatasheetQuery_||explicitDatasheetView_,openingFormView_,directTable_&&!layout_.nativeQueryUpdateOnly&&!linkedSubform_,formDatasheetDecimalShapes(db_,physicalFormTable_,dataTypes_,editableTable,layout_.nativeQueryUpdateOnly?queryWriteVisibleFields_:QStringList{},layout_.nativeQueryUpdateOnly?queryWritePhysicalFields_:QStringList{}));
    if(!projection||!formDatasheetValuesSupported(*projection,recordRows_)){fallback();return;}
    auto& columns=*projection;
    try {
        const auto proofs=datasheetComboProofs(db_,layout_,columns,dataColumns_,dataTypes_,dataColumnTypes_,recordRows_);
        setProperty("la_form_lookup_refresh",true);
        const auto guard=qScopeGuard([&]{setProperty("la_form_lookup_refresh",false);});
        for(auto& column:columns)if(column.lookup) {
            auto* combo=qobject_cast<QComboBox*>(controls_.value(column.name.toCaseFolded()).data());
            if(!combo){fallback();return;}
            if(!combo->property("la_rows_loaded").toBool())requeryControl(column.name.toStdString());
            const auto& proof=proofs[column.name];
            column.lookupCaptions=continuousComboCaptions(*combo,proof);
            if(!column.lookupCaptions){fallback();return;}
            for(auto it=proof.captions.cbegin();it!=proof.captions.cend();++it)column.lookupNumeric|=it->numeric;
        }
    } catch(const std::exception&) {fallback();return;}
    int draftRow=-1;QVariantList draft;QSet<int> rawFields;
    if(editableTable&&(newSelected||draftPending)) {
        draftRow=newSelected?static_cast<int>(recordRows_.size()):currentRecordIndex_-1;
        if(!newSelected&&(draftRow<0||draftRow>=recordRows_.size())){fallback();return;}
        draft=newSelected?QVariantList(dataColumns_.size()):recordRows_.at(draftRow);
        for(const auto& column:columns) {
            if(column.checkbox||column.lookup) {
                try {draft[column.field]=boundFieldSqlValue(getFieldValue(column.name.toStdString()),dataColumns_[column.field],column.type);}
                catch(const std::exception&){fallback();return;}
                continue;
            }
            if(column.editable) {
                auto* line=qobject_cast<QLineEdit*>(controls_.value(column.name.toCaseFolded()).data());
                if(!line){fallback();return;}
                const bool typed=column.type=="DATETIME"||column.type=="DATE"||datasheetTypedNumeric(column.type);
                if(typed&&!pendingControls_.contains(column.name)&&!bufferedTextControls_.contains(column.name))try {
                    draft[column.field]=boundFieldSqlValue(getFieldValue(column.name.toStdString()),dataColumns_[column.field],column.type);
                }catch(const std::exception&){fallback();return;}
                else {
                    draft[column.field]=line->property("la_null").toBool()?QVariant{}:QVariant(line->text());
                    if(typed)rawFields.insert(column.field);
                }
            } else try {
                // A VBA assignment to a locked bound control is still
                // observable in the shared form record buffer.
                draft[column.field]=boundFieldSqlValue(getFieldValue(column.name.toStdString()),dataColumns_[column.field],column.type);
            } catch(const std::exception&) {fallback();return;}
        }
    }
    QColor gridColor;try{if(layout_.datasheetGridlinesColor)gridColor=resolveOleColor(*layout_.datasheetGridlinesColor);}
    catch(const linaccess::VbaRuntimeError&){fallback();return;}
    if(!property("la_form_datasheet_active").toBool()) {
        auto font=grid->font();const auto& ds=layout_.datasheetFont;
        if(ds.name&&!ds.name->isEmpty())font.setFamily(*ds.name);
        if(ds.size)font.setPointSize(*ds.size);
        if(ds.weight)font.setWeight(static_cast<QFont::Weight>(*ds.weight?*ds.weight:QFont::Normal));
        if(ds.italic)font.setItalic(*ds.italic);if(ds.underline)font.setUnderline(*ds.underline);
        grid->setFont(font);
        grid->setShowGrid(layout_.datasheetGridlinesBehavior.value_or(3)==3);
        if(gridColor.isValid())grid->setStyleSheet("QTableView { gridline-color: "+gridColor.name()+"; }");
        if(!grid->property("la_form_default_row_height").isValid())
            grid->setProperty("la_form_default_row_height",grid->verticalHeader()->defaultSectionSize());
        if(layout_.datasheetRowHeight.value_or(-1)>0)grid->verticalHeader()->setDefaultSectionSize(pixels(*layout_.datasheetRowHeight));
        else if(layout_.datasheetRowHeight.value_or(-1)==-1)
            grid->verticalHeader()->setDefaultSectionSize(grid->property("la_form_default_row_height").toInt());
    }
    const bool changed=model->replace(recordRows_,columns,editableTable&&layout_.allowEdits,editableTable&&layout_.allowAdditions);
    model->setDraft(draftRow,draft,rawFields);
    grid->setEditTriggers(editableTable?QAbstractItemView::DoubleClicked|QAbstractItemView::EditKeyPressed|QAbstractItemView::AnyKeyPressed:QAbstractItemView::NoEditTriggers);
    setProperty("la_form_datasheet_editable",editableTable);
    setProperty("la_form_multi_delete_capable",editableTable&&directTable_&&layout_.allowEdits&&layout_.allowDeletions&&
        !layout_.nativeQueryUpdateOnly&&!layout_.nativeQueryFullWrites&&!layout_.dataEntry&&!linkedSubform_&&!filterOn_&&!orderByOn_&&!dataTruncated_&&
        layout_.recordSource.trimmed().compare(physicalFormTable_,Qt::CaseInsensitive)==0&&
        !recordIdentity_.isEmpty()&&linaccess::nativeFormMultiDeleteEventFree(layout_));
    setProperty("la_form_column_range_capable",editableTable&&directTable_&&layout_.allowEdits&&
        !layout_.nativeQueryUpdateOnly&&!layout_.nativeQueryFullWrites&&!layout_.dataEntry&&!linkedSubform_&&!filterOn_&&!orderByOn_&&!dataTruncated_&&
        layout_.recordSource.trimmed().compare(physicalFormTable_,Qt::CaseInsensitive)==0&&
        !recordIdentity_.isEmpty()&&linaccess::nativeFormColumnRangeEventFree(layout_));
    if(changed) {
        const auto extend=grid->property("la_form_extend_selection").toMap();
        if(!extend.isEmpty()&&status_&&status_->text()=="EXT")status_->setText(extend.value("status").toString());
        grid->setProperty("la_form_extend_selection",QVariant{});
        grid->setProperty("la_form_column_anchor",QVariant{});grid->setProperty("la_form_column_tail",QVariant{});
        grid->setProperty("la_form_record_tail",QVariant{});
        grid->setProperty("la_form_record_all",QVariant{});
        cancelRowGesture();
        grid->setProperty("la_form_header_serial",grid->property("la_form_header_serial").toULongLong()+1);
        grid->setProperty("la_form_pending_gesture",QVariant{});grid->horizontalHeader()->viewport()->setProperty("la_form_header_gesture",QVariant{});
        auto* header=grid->horizontalHeader();
        // Runtime model order is canonical; a new model generation
        // invalidates any unfinished visual-only drag.
        for(int i=0;i<header->count();++i)if(header->visualIndex(i)!=i)header->moveSection(header->visualIndex(i),i);
        for(int i=0;i<columns.size();++i)grid->setColumnWidth(i,columns[i].width>0?pixels(columns[i].width):header->defaultSectionSize());
    }
    grid->verticalHeader()->setVisible(layout_.recordSelectors);
    setProperty("la_form_datasheet_active",true);
    if(scroll)scroll->hide();grid->show();updateRecordMarker();syncFormDatasheetSelection();updateFormDatasheetHeaderInteraction();
}

void AccessFormPreview::updateFormDatasheetHeaderInteraction() {
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);if(!grid)return;
    // loadRecord refreshes the grid while its internal loading/navigation
    // guard is still held. That transient guard must not leave the header
    // permanently Fixed once the actual clean record becomes active. The
    // mouse press and commit still enforce the complete stable-context proof.
    bool clean=property("la_form_datasheet_active").toBool()&&dataSourceAvailable_&&!closed_&&!closing_&&!openCancelled_&&!dirty_&&
        !insertionStarted_&&pendingControls_.isEmpty()&&bufferedTextControls_.isEmpty()&&recordFieldEdits_.isEmpty()&&!formRecordsetEditor_;
    if(formDatasheetHasTransientEditor(*grid))clean=false;
    bool allVisible=true;
    for(const auto& field:layout_.controls)
        if((field.type=="TextBox"||field.type=="CheckBox"||field.type=="ComboBox")&&!field.controlSource.trimmed().isEmpty()&&
           (field.datasheetColumnHidden.value_or(false)||field.datasheetColumnWidth.value_or(-1)==0))allVisible=false;
    grid->horizontalHeader()->setSectionResizeMode(clean?QHeaderView::Interactive:QHeaderView::Fixed);
    grid->horizontalHeader()->setSectionsMovable(clean&&allVisible);
}

void AccessFormPreview::finishFormDatasheetHeaderGesture(QTableView* grid,const QVariantMap& gesture) {
    if(!grid||grid!=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly)||
       grid->property("la_form_header_serial").toULongLong()!=gesture.value("serial").toULongLong()||
       grid->property("la_form_pending_gesture").toMap()!=gesture)return;
    grid->setProperty("la_form_pending_gesture",QVariant{});
    auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());auto* header=grid->horizontalHeader();
    const auto names=gesture.value("names").toStringList(),oldOrder=gesture.value("order").toStringList();
    const auto oldWidths=gesture.value("widths").toList();
    if(!model||names!=model->columnNames()||oldWidths.size()!=names.size()||oldOrder.size()!=names.size()||header->count()!=names.size())return;
    QStringList newOrder;QVariantList newWidths;int changedWidth=-1,changes=0;
    for(int i=0;i<names.size();++i) {
        const int logical=header->logicalIndex(i);if(logical<0||logical>=names.size())return;
        newOrder.append(names[logical]);newWidths.append(grid->columnWidth(i));
        if(newWidths.back()!=oldWidths[i]) {changedWidth=i;++changes;}
    }
    if(newOrder==oldOrder&&changes==0) {
        const int logical=gesture.value("pressed").toInt();
        const bool rangeContext=(!property("la_form_datasheet_editable").toBool()&&
              (!directTable_||(!layout_.allowEdits&&!layout_.allowAdditions&&!layout_.allowDeletions)))||
              (property("la_form_column_range_capable").toBool()&&linaccess::nativeFormColumnRangeEventFree(layout_));
        if(!gesture.value("click").toBool()||!rangeContext||!canChangeFormDatasheetPresentation()||
            dataTruncated_||currentRecordIndex_<=0||currentRecordIndex_>recordRows_.size()||
            currentRecordIndex_!=gesture.value("record").toInt()||recordRows_.size()>1000000||
            logical<0||logical>=names.size()||grid->isColumnHidden(logical))return;
        int rank=0;
        for(int visual=0;visual<header->count();++visual) {
            const int column=header->logicalIndex(visual);if(grid->isColumnHidden(column))continue;
            if(column==logical) {
                ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                const QPointer<AccessFormPreview> guarded=this;const QPointer<QTableView> sheet=grid;
                const QPointer<FormDatasheetModel> guardedModel=model;
                const auto stable=[&] {
                    return guarded&&sheet&&guardedModel&&sheet->model()==guardedModel&&canChangeFormDatasheetPresentation()&&
                        currentRecordIndex_==gesture.value("record").toInt()&&
                        sheet->property("la_form_header_serial").toULongLong()==gesture.value("serial").toULongLong();
                };
                grid->setFocus(Qt::MouseFocusReason);
                if(!stable())return;
                clearRecordSelection();
                if(!stable())return;
                {const QSignalBlocker blocked(grid->selectionModel());grid->selectionModel()->setCurrentIndex(
                    model->index(currentRecordIndex_-1,logical),QItemSelectionModel::ClearAndSelect);}
                grid->setProperty("la_form_column_anchor",rank);grid->setProperty("la_form_column_tail",rank);
                syncFormDatasheetSelection();return;
            }
            ++rank;
        }
        return;
    }
    // QHeaderView moves visual sections during a drag. Restore the exact
    // prior visual state first; the existing native property command then
    // validates and commits the requested change to the actual model.
    for(int visual=0;visual<oldOrder.size();++visual) {
        const int logical=names.indexOf(oldOrder[visual]);
        if(logical>=0&&header->visualIndex(logical)!=visual)header->moveSection(header->visualIndex(logical),visual);
    }
    for(int i=0;i<oldWidths.size();++i)if(grid->columnWidth(i)!=oldWidths[i].toInt())grid->setColumnWidth(i,oldWidths[i].toInt());
    if(!canChangeFormDatasheetPresentation()||currentRecordIndex_!=gesture.value("record").toInt()||oldOrder!=names)return;
    try {
        if(changes==1&&newOrder==oldOrder) {
            const int size=newWidths[changedWidth].toInt();
            if(size<0||size>32767/15)throw linaccess::VbaRuntimeError(6,"Dragged column width exceeds Integer twips");
            setFormDatasheetColumnProperty(names[changedWidth],"columnwidth",linaccess::VbaValue::integer(static_cast<std::int16_t>(size*15)));
        } else if(changes==0&&newOrder!=oldOrder) {
            const int from=gesture.value("pressed").toInt(),target=from>=0&&from<names.size()?newOrder.indexOf(names[from]):-1;
            if(from<0||target<0)throw linaccess::VbaRuntimeError(3251,"Dragged column is unavailable");
            auto expected=oldOrder;expected.move(from,target);
            if(expected!=newOrder)throw linaccess::VbaRuntimeError(3251,"Ambiguous column gesture");
            setFormDatasheetColumnProperty(names[from],"columnorder",linaccess::VbaValue::integer(static_cast<std::int16_t>(target+1)));
        } else throw linaccess::VbaRuntimeError(3251,"Ambiguous combined column adjustment");
    } catch(const linaccess::VbaRuntimeError& error) {
        if(status_)status_->setText("Spaltenansicht nicht geändert ("+QString::number(error.number)+").");
    }
    updateFormDatasheetHeaderInteraction();
}

bool AccessFormPreview::canChangeFormDatasheetPresentation() const {
    if(layout_.kind!=linaccess::AccessDocumentKind::Form||!dataSourceAvailable_||!property("la_form_datasheet_active").toBool()||
       closed_||closing_||openCancelled_||loading_||navigating_||recordCommandRunning_||formRecordsetEditor_||
       dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()||!recordFieldEdits_.isEmpty()||
       (QApplication::activeModalWidget()&&QApplication::activeModalWidget()!=this))return false;
    const auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    if(!grid||!dynamic_cast<const FormDatasheetModel*>(grid->model()))return false;
    if(formDatasheetHasTransientEditor(*grid))return false;
    return true;
}

bool AccessFormPreview::canRunFormDatasheetFormatCommand(int command) const {
    if(!canChangeFormDatasheetPresentation())return false;
    const auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    const bool column=!selectedFormDatasheetColumn().isEmpty();
    if(command==117)return column;
    if(command==116)return true;
    if(command==79)return column&&grid&&grid->model()&&grid->model()->columnCount()>1;
    // The Access Unhide Columns dialog also hides visible fields by
    // clearing their checkboxes, even if none are currently hidden.
    return command==80&&grid&&grid->model()&&grid->model()->columnCount()>0;
}

void AccessFormPreview::setFormDatasheetColumnVisibility(const QMap<QString,bool>& visible) {
    using namespace linaccess;
    if(!canChangeFormDatasheetPresentation())throw VbaRuntimeError(2046,"Datasheet column visibility is unavailable");
    const auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    const auto* model=grid?dynamic_cast<const FormDatasheetModel*>(grid->model()):nullptr;
    if(!model)throw VbaRuntimeError(3251,"Active datasheet column model unavailable");
    const auto oldVisible=model->columnNames(),restorable=restorableFormDatasheetColumns();
    const auto selected=selectedFormDatasheetColumn();
    auto candidate=layout_;bool changed=false;
    for(auto it=visible.constBegin();it!=visible.constEnd();++it) {
        const auto index=formDatasheetControlIndex(it.key());
        auto& control=candidate.controls[index];
        const bool wasVisible=oldVisible.contains(it.key());
        if(!wasVisible&&!restorable.contains(it.key()))throw VbaRuntimeError(3251,"Unproven hidden column restoration");
        if(it.value()==wasVisible)continue;
        if(it.value()&&control.datasheetColumnWidth.value_or(-1)==0)throw VbaRuntimeError(3251,"Previous hidden column width is unavailable");
        control.datasheetColumnHidden=!it.value();changed=true;
    }
    // Validate the complete combined physical projection before making
    // any visibility change, not one checkbox at a time.
    if(changed)commitFormDatasheetColumns(std::move(candidate),selected);
}

void AccessFormPreview::runFormDatasheetFormatCommand(int command) {
    using namespace linaccess;
    ++nativeExecutionDepth();const auto executing=qScopeGuard([] {--nativeExecutionDepth();disposeClosedForms();});
    if(!canRunFormDatasheetFormatCommand(command))throw VbaRuntimeError(2046,"Datenblatt-Formatierung ist nicht verfügbar.");
    const QPointer<AccessFormPreview> guard=this;
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    const auto* model=grid?dynamic_cast<const FormDatasheetModel*>(grid->model()):nullptr;
    if(!model)throw VbaRuntimeError(3251,"Active datasheet column model unavailable");
    const QString selected=selectedFormDatasheetColumn();
    const auto names=model->columnNames();
    const auto serial=grid->property("la_form_header_serial").toULongLong();
    const int record=currentRecordIndex_,height=layout_.datasheetRowHeight.value_or(-1);
    const QPointer<QTableView> gridGuard=grid;
    const QPointer<QAbstractItemModel> modelGuard=grid->model();
    const auto stillCurrent=[&] {
        return guard&&gridGuard&&modelGuard&&gridGuard->model()==modelGuard.data()&&
            gridGuard==findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly)&&
            canChangeFormDatasheetPresentation()&&(!activePreviewDocument()||activePreviewDocument()==this)&&
            currentRecordIndex_==record&&grid->property("la_form_header_serial").toULongLong()==serial&&
            model->columnNames()==names&&layout_.datasheetRowHeight.value_or(-1)==height&&
            (command!=117||selectedFormDatasheetColumn()==selected);
    };
    if(command==79) {
        setFormDatasheetColumnProperty(selected,"columnhidden",VbaValue::logical(true));return;
    }
    if(command==80) {
        const auto restorable=restorableFormDatasheetColumns();
        QDialog dialog(this);dialog.setObjectName("native-form-column-unhide-dialog");dialog.setWindowTitle("Spalten einblenden");
        auto* layout=new QVBoxLayout(&dialog);layout->addWidget(new QLabel("Spalten:",&dialog));
        auto* items=new QListWidget(&dialog);items->setObjectName("native-form-column-visibility-list");layout->addWidget(items);
        for(const auto& control:layout_.controls)if(names.contains(control.name)||restorable.contains(control.name)) {
            auto* item=new QListWidgetItem(control.name,items);item->setData(Qt::UserRole,control.name);
            item->setFlags(item->flags()|Qt::ItemIsUserCheckable);item->setCheckState(names.contains(control.name)?Qt::Checked:Qt::Unchecked);
        }
        auto* buttons=new QDialogButtonBox(QDialogButtonBox::Close,&dialog);layout->addWidget(buttons);
        auto* close=buttons->button(QDialogButtonBox::Close);
        const auto check=[&] {bool any=false;for(int row=0;row<items->count();++row)any|=items->item(row)->checkState()==Qt::Checked;close->setEnabled(any);};
        connect(items,&QListWidget::itemChanged,&dialog,[&]{check();});connect(close,&QPushButton::clicked,&dialog,&QDialog::accept);check();
        if(dialog.exec()!=QDialog::Accepted)return; // No layout write on dismissal.
        if(!stillCurrent()||restorableFormDatasheetColumns()!=restorable)throw VbaRuntimeError(2501,"Datenblatt wurde während der Spaltenauswahl geändert.");
        QMap<QString,bool> visible;
        for(int row=0;row<items->count();++row) {
            const auto* item=items->item(row);visible.insert(item->data(Qt::UserRole).toString(),item->checkState()==Qt::Checked);
        }
        setFormDatasheetColumnVisibility(visible);return;
    }
    const bool row=command==116;
    const int initial=row?grid->verticalHeader()->defaultSectionSize():grid->columnWidth(grid->currentIndex().column());
    QDialog dialog(this);dialog.setObjectName(row?"native-form-row-height-dialog":"native-form-column-width-dialog");
    dialog.setWindowTitle(row?"Zeilenhöhe":"Spaltenbreite");auto* layout=new QVBoxLayout(&dialog);
    auto* mode=new QComboBox(&dialog);mode->setObjectName("native-form-format-mode");
    mode->addItem("Größe in Punkten",0);mode->addItem("Standardgröße",-1);if(!row)mode->addItem("Optimale Breite",-2);layout->addWidget(mode);
    auto* points=new QDoubleSpinBox(&dialog);points->setObjectName("native-form-format-points");points->setDecimals(2);
    points->setRange(0.05,1638.35);points->setValue(qBound(0.05,initial*0.75,1638.35));points->setSuffix(" pt");layout->addWidget(points);
    connect(mode,&QComboBox::currentIndexChanged,&dialog,[mode,points]{points->setEnabled(mode->currentData().toInt()==0);});
    auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);layout->addWidget(buttons);
    connect(buttons,&QDialogButtonBox::accepted,&dialog,&QDialog::accept);connect(buttons,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    if(dialog.exec()!=QDialog::Accepted)return;
    if(!stillCurrent())throw VbaRuntimeError(2501,"Datenblatt wurde während der Formatierung geändert.");
    const int chosen=mode->currentData().toInt();
    const auto setting=VbaValue::integer(static_cast<std::int16_t>(chosen==0?qRound(points->value()*20.0):chosen));
    if(row)setFormDatasheetRowHeight(setting);else setFormDatasheetColumnProperty(selected,"columnwidth",setting);
}

bool AccessFormPreview::canSaveFormDatasheetLayout() const {
    // Saving object layout must not commit, validate or undo a record
    // draft. Only the exact owned standalone native design is eligible.
    return property("la_native_layout_revision").isValid()&&layout_.kind==linaccess::AccessDocumentKind::Form&&
        isWindow()&&!closed_&&!closing_&&!openCancelled_&&!loading_&&!navigating_&&!saving_&&!recordCommandRunning_&&!formRecordsetEditor_&&
        db_.isOpen()&&db_.databaseName()==property("la_native_layout_db").toString()&&
        (!QApplication::activeModalWidget()||QApplication::activeModalWidget()==this);
}

void AccessFormPreview::commitOwnedFormDatasheetLayout(const QString& revision,const QJsonObject& proposal) {
    using namespace linaccess;
    if(!db_.isOpen()||db_.databaseName()!=property("la_native_layout_db").toString()||
       property("la_native_layout_revision").toString()!=revision||layout_.recordSource!=proposal.value("table").toString()||!layout_.events.isEmpty())
        throw VbaRuntimeError(3420,"Formularquelle oder Entwurfszustand wurde geändert.");
    if(nativeFormLayoutSnapshot(layout_,proposal)!=proposal.value("datasheet_layout").toObject())
        throw VbaRuntimeError(3420,"Formularlayout wurde während des Speicherns geändert.");
    (void)nativeStoredForm(formName_,proposal,db_);
    const auto saved=storeNativeDesign(db_,"form",formName_,proposal,NativeDocumentRevision{"form",formName_,revision});
    setProperty("la_native_layout_revision",saved.definition);
    setProperty("la_native_layout_baseline",QJsonDocument(proposal.value("datasheet_layout").toObject()).toJson(QJsonDocument::Compact));
}

void AccessFormPreview::saveFormDatasheetLayout() {
    using namespace linaccess;
    if(!canSaveFormDatasheetLayout())throw VbaRuntimeError(2046,"Speichern des Formularlayouts ist nicht verfügbar.");
    const auto revision=property("la_native_layout_revision").toString();
    auto proposal=QJsonDocument::fromJson(revision.toUtf8()).object();
    const auto snapshot=nativeFormLayoutSnapshot(layout_,proposal,false);
    if(QJsonDocument(snapshot).toJson(QJsonDocument::Compact)==property("la_native_layout_baseline").toByteArray())return;
    proposal.insert("datasheet_layout",snapshot);commitOwnedFormDatasheetLayout(revision,proposal);
    if(status_)status_->setText("Formularlayout gespeichert.");
}

QString AccessFormPreview::selectedFormDatasheetColumn() const {
    if(!canChangeFormDatasheetPresentation())return {};
    const auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    const auto* model=grid?dynamic_cast<const FormDatasheetModel*>(grid->model()):nullptr;
    return model?model->columnNames().value(grid->currentIndex().column()):QString{};
}

QStringList AccessFormPreview::restorableFormDatasheetColumns() const {
    if(!canChangeFormDatasheetPresentation())return {};
    QStringList names;
    try {
        const bool editable=formDatasheetEditableCurrent();
        const auto generated=editable?protectedFormFields():QSet<QString>{};
        for(int i=0;i<layout_.controls.size();++i) {
            const auto& c=layout_.controls[i];
            if((c.type!="TextBox"&&c.type!="CheckBox"&&c.type!="ComboBox")||!c.datasheetColumnHidden.value_or(false)||c.datasheetColumnWidth.value_or(-1)==0)continue;
            (void)formDatasheetControlIndex(c.name);
            auto candidate=layout_;candidate.controls[i].datasheetColumnHidden=false;
            const auto projection=formDatasheetColumns(candidate,dataColumns_,dataTypes_,dataColumnTypes_,!subforms_.isEmpty(),loadedTotalsSource_,editable,generated,partialDatasheetQuery_||explicitDatasheetView_,openingFormView_,directTable_&&!layout_.nativeQueryUpdateOnly&&!linkedSubform_,formDatasheetDecimalShapes(db_,physicalFormTable_,dataTypes_,editable,layout_.nativeQueryUpdateOnly?queryWriteVisibleFields_:QStringList{},layout_.nativeQueryUpdateOnly?queryWritePhysicalFields_:QStringList{}));
            if(projection&&formDatasheetValuesSupported(*projection,recordRows_))try {
                (void)datasheetComboProofs(db_,candidate,*projection,dataColumns_,dataTypes_,dataColumnTypes_,recordRows_);
                names.append(c.name);
            } catch(const std::exception&) {}
        }
    } catch(const std::exception&) { return {}; }
    return names;
}

linaccess::VbaValue AccessFormPreview::formDatasheetRowHeight() const {
    using namespace linaccess;
    if(layout_.kind!=AccessDocumentKind::Form||!property("la_form_datasheet_active").toBool())throw VbaRuntimeError(3251,"RowHeight requires native datasheet view");
    const int height=layout_.datasheetRowHeight.value_or(-1);
    if(height==0)throw VbaRuntimeError(3251,"Original zero row height is not supported");
    return VbaValue::integer(static_cast<std::int16_t>(height));
}

void AccessFormPreview::setSingleFormExtent(const QString& section,int twips) {
    using linaccess::VbaRuntimeError;
    if(layout_.kind!=linaccess::AccessDocumentKind::Form||layout_.defaultView!=0||closed_||closing_||openCancelled_||
        property("la_form_continuous_active").toBool()||property("la_form_datasheet_active").toBool())
        throw VbaRuntimeError(3251,"Form extent requires the ordinary single-form view");
    if(twips<0||(!twips&&section.isEmpty()))throw VbaRuntimeError(5,"Invalid form extent");
    auto* canvas=dynamic_cast<AccessSectionCanvas*>(findChild<QWidget*>("access-form-canvas"));
    if(!canvas||canvas->property("la_print_band_rect").isValid())throw VbaRuntimeError(3251,"Single form canvas unavailable");
    auto candidate=layout_;
    const QStringList bands{"FormHeader","Section","FormFooter"};
    if(section.isEmpty())candidate.width=twips;
    else {
        if(!bands.contains(section)||!candidate.sectionHeights.contains(section))throw VbaRuntimeError(3251,"Form section unavailable");
        candidate.sectionHeights.insert(section,twips);
    }
    qint64 offset=0;
    for(const auto& band:bands) {
        if(!candidate.sectionOffsets.contains(band)||!candidate.sectionVisible.value(band,true)||candidate.sectionDisplayWhen.value(band,0)!=0)
            throw VbaRuntimeError(3251,"Form section extent requires the ordinary visible section layout");
        const int height=candidate.sectionHeights.value(band);
        if(height<0||offset+height>32767)throw VbaRuntimeError(3251,"Form extent exceeds the verified section layout");
        candidate.sectionOffsets.insert(band,static_cast<int>(offset));offset+=height;
    }
    candidate.height=qMax(2000,static_cast<int>(offset));
    const auto canvasSize=[](const linaccess::AccessFormLayout& form) {
        return QSize(qBound(400,pixels(form.width)+70,3500),qBound(250,pixels(form.height)+90,3500));
    };
    if(canvas->size()!=canvasSize(layout_))throw VbaRuntimeError(3251,"Original form extent is not represented by the native canvas");
    const auto rect=[](const linaccess::AccessVisualControl& control) {
        return QRect(pixels(control.left),pixels(control.top),qMax(12,pixels(control.width)),qMax(14,pixels(control.height)));
    };
    struct ControlPlacement {QPointer<QWidget> widget;QRect before,target;};
    QVector<ControlPlacement> placements;QSet<QString> seen;
    for(int i=0;i<layout_.controls.size();++i) {
        const auto& original=layout_.controls[i];auto& control=candidate.controls[i];
        static const QStringList plainTypes{"TextBox","Label","CommandButton","ComboBox","ListBox","CheckBox","ToggleButton","OptionButton"};
        const auto name=original.name.toCaseFolded();auto widget=controls_.value(name);
        if(!plainTypes.contains(original.type)||name.isEmpty()||seen.contains(name)||!widget||widget->parentWidget()!=canvas||
            original.optionGroupIndex>=0||original.tabPageIndex>=0||original.attachedControlIndex>=0||!bands.contains(original.section)||
            widget->geometry()!=rect(original))throw VbaRuntimeError(3251,"Form extent requires standalone canvas controls");
        seen.insert(name);
        const qint64 localTop=qint64(original.top)-layout_.sectionOffsets.value(original.section);
        if(original.left<0||localTop<0||original.width<0||original.height<0||
            qint64(original.left)+original.width>candidate.width||localTop+original.height>candidate.sectionHeights.value(original.section))
            throw VbaRuntimeError(3251,"Form extent would clip a control");
        control.top=candidate.sectionOffsets.value(original.section)+static_cast<int>(localTop);
        placements.append({widget,widget->geometry(),rect(control)});
    }
    QVector<QPair<QRect,QColor>> backgrounds;
    for(auto it=candidate.sectionBackColors.cbegin();it!=candidate.sectionBackColors.cend();++it) {
        if(!candidate.sectionOffsets.contains(it.key())||candidate.sectionHeights.value(it.key())<=0)continue;
        const int top=qRound(candidate.sectionOffsets.value(it.key())/15.0);
        const int bottom=qRound((candidate.sectionOffsets.value(it.key())+candidate.sectionHeights.value(it.key()))/15.0);
        backgrounds.append({QRect(0,top,0,bottom-top),resolveOleColor(it.value())});
    }
    // All bounds and widget mappings are checked before changing the live
    // layout. No record saving, window resizing or design persistence here.
    for(const auto& placement:placements) {
        if(placement.widget)placement.widget->setGeometry(placement.target);
        if(!placement.widget||placement.widget->geometry()!=placement.target) {
            for(const auto& old:placements)if(old.widget)old.widget->setGeometry(old.before);
            throw VbaRuntimeError(3251,"Native form extent was not accepted");
        }
    }
    layout_=std::move(candidate);
    canvas->replaceLayout(pixels(layout_.width),std::move(backgrounds));
    canvas->setFixedSize(canvasSize(layout_));
}

void AccessFormPreview::setFormDatasheetRowHeight(const linaccess::VbaValue& value) {
    using namespace linaccess;
    if(!canChangeFormDatasheetPresentation())throw VbaRuntimeError(3251,"RowHeight requires a stable native datasheet view");
    if(value.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Null RowHeight");
    const int height=static_cast<int>(coerceVbaModuleValue(value,"integer").asNumber());
    if(height==0||height<-1)throw VbaRuntimeError(5,"Invalid datasheet row height");
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    auto* header=grid?grid->verticalHeader():nullptr;
    if(!header||!grid->property("la_form_default_row_height").isValid())throw VbaRuntimeError(3251,"Native default row height unavailable");
    const int size=height==-1?grid->property("la_form_default_row_height").toInt():pixels(height);
    if(size<header->minimumSectionSize()||size>header->maximumSectionSize())throw VbaRuntimeError(3251,"Requested row height is outside native header bounds");
    header->setDefaultSectionSize(size);layout_.datasheetRowHeight=height;
}

int AccessFormPreview::formDatasheetControlIndex(const QString& name) const {
    using linaccess::VbaRuntimeError;
    if(layout_.kind!=linaccess::AccessDocumentKind::Form||!dataSourceAvailable_||!property("la_form_datasheet_active").toBool())
        throw VbaRuntimeError(3251,"Datasheet control property requires the active native datasheet view");
    int found=-1;
    for(int i=0;i<layout_.controls.size();++i) if(layout_.controls[i].name.compare(name,Qt::CaseInsensitive)==0) {
        if(found>=0)throw VbaRuntimeError(3251,"Ambiguous datasheet control");
        found=i;
    }
    if(found<0)throw VbaRuntimeError(2465,"Datasheet control is unavailable");
    const auto& c=layout_.controls[found];
    if((c.type!="TextBox"&&c.type!="CheckBox"&&c.type!="ComboBox")||c.controlSource.trimmed().isEmpty()||c.controlSource.startsWith('=')||columnIndex(c.controlSource,dataColumns_)<0)
        throw VbaRuntimeError(438,"Control has no supported bound datasheet column");
    return found;
}

linaccess::VbaValue AccessFormPreview::formDatasheetColumnProperty(const QString& name,const QString& propertyName) const {
    using namespace linaccess;
    const auto& c=layout_.controls[formDatasheetControlIndex(name)];
    const bool hidden=c.datasheetColumnHidden.value_or(false)||c.datasheetColumnWidth.value_or(-1)==0;
    if(propertyName=="columnhidden")return VbaValue::logical(hidden);
    if(hidden)throw VbaRuntimeError(3251,"Width or position of a hidden datasheet column is unavailable");
    if(propertyName=="columnwidth")return VbaValue::integer(static_cast<std::int16_t>(c.datasheetColumnWidth.value_or(-1)));
    if(propertyName=="columnorder") {
        const auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        const auto* model=grid?dynamic_cast<const FormDatasheetModel*>(grid->model()):nullptr;
        if(!model)throw VbaRuntimeError(3251,"Active datasheet column model unavailable");
        const int position=model->columnNames().indexOf(c.name);
        if(position<0)throw VbaRuntimeError(3251,"Visible datasheet column unavailable");
        return VbaValue::integer(static_cast<std::int16_t>(position+1));
    }
    throw VbaRuntimeError(438,"Unsupported datasheet column property");
}

void AccessFormPreview::setFormDatasheetColumnProperty(const QString& name,const QString& propertyName,const linaccess::VbaValue& value) {
    using namespace linaccess;
    const int index=formDatasheetControlIndex(name);
    if(!canChangeFormDatasheetPresentation())throw VbaRuntimeError(3251,"Datasheet presentation change requires a stable record buffer");
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
    if(!model)throw VbaRuntimeError(3251,"Active datasheet column model unavailable");

    if(value.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Null datasheet column property");
    auto candidate=layout_;auto& c=candidate.controls[index];
    const bool hidden=c.datasheetColumnHidden.value_or(false)||c.datasheetColumnWidth.value_or(-1)==0;
    const auto names=model->columnNames();
    const auto selected=names.value(grid->currentIndex().column());
    if(propertyName=="columnhidden") {
        const bool next=coerceVbaModuleValue(value,"boolean").truthy();
        if(next==hidden)return;
        // A saved width of zero describes a hidden field, not evidence of
        // its prior width. Keep runtime pre-hide widths separately from
        // visibility and refuse an unproven historical restore.
        if(!next&&c.datasheetColumnWidth.value_or(-1)==0)throw VbaRuntimeError(3251,"Previous hidden column width is unavailable");
        c.datasheetColumnHidden=next;
    } else if(propertyName=="columnwidth") {
        if(hidden)throw VbaRuntimeError(3251,"Hidden datasheet column width is unavailable");
        int width=static_cast<int>(coerceVbaModuleValue(value,"integer").asNumber());
        if(width==-2) {
            const int position=names.indexOf(c.name);
            if(position<0||!grid->isVisible())throw VbaRuntimeError(3251,"Visible column fit requires an on-screen datasheet");
            auto* header=grid->horizontalHeader();const int previousWidth=grid->columnWidth(position),previousPrecision=header->resizeContentsPrecision();
            const QSignalBlocker blocked(header);header->setResizeContentsPrecision(0);
            grid->resizeColumnToContents(position);
            const int fitted=grid->columnWidth(position);
            grid->setColumnWidth(position,previousWidth);header->setResizeContentsPrecision(previousPrecision);
            if(fitted<=0||fitted>32767/15)throw VbaRuntimeError(6,"Fitted datasheet width exceeds Integer twips");
            width=fitted*15;
        }
        if(width<-1)throw VbaRuntimeError(5,"Invalid datasheet column width");
        if(width>0&&(pixels(width)<grid->horizontalHeader()->minimumSectionSize()||pixels(width)>grid->horizontalHeader()->maximumSectionSize()))
            throw VbaRuntimeError(3251,"Requested width is outside native header bounds");
        if(width==0)c.datasheetColumnHidden=true;
        else {c.datasheetColumnWidth=width;c.datasheetColumnHidden=false;}
    } else if(propertyName=="columnorder") {
        const int target=static_cast<int>(coerceVbaModuleValue(value,"integer").asNumber());
        if(hidden||target<1||target>names.size())throw VbaRuntimeError(5,"Invalid visible datasheet position");
        // Hidden columns have no independent native order witness in this
        // lane; do not infer their relative positions during a reorder.
        for(const auto& field:candidate.controls)if((field.type=="TextBox"||field.type=="CheckBox")&&!field.controlSource.trimmed().isEmpty()&&
            (field.datasheetColumnHidden.value_or(false)||field.datasheetColumnWidth.value_or(-1)==0))
            throw VbaRuntimeError(3251,"Reordering with hidden columns is not implemented");
        auto reordered=names;const int old=reordered.indexOf(c.name);
        if(old<0)throw VbaRuntimeError(3251,"Current datasheet column is missing");
        if(old==target-1)return;
        reordered.move(old,target-1);
        for(int i=0;i<reordered.size();++i) {
            auto field=std::find_if(candidate.controls.begin(),candidate.controls.end(),[&](const auto& entry){return entry.name==reordered[i];});
            if(field==candidate.controls.end())throw VbaRuntimeError(3251,"Datasheet order evidence changed");
            field->datasheetColumnOrder=i+1;
        }
    } else throw VbaRuntimeError(438,"Unsupported datasheet column property");
    commitFormDatasheetColumns(std::move(candidate),selected);
}

void AccessFormPreview::commitFormDatasheetColumns(linaccess::AccessFormLayout candidate,const QString& selected) {
    using namespace linaccess;
    if(!canChangeFormDatasheetPresentation())throw VbaRuntimeError(3251,"Datasheet presentation change requires a stable record buffer");
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
    if(!model)throw VbaRuntimeError(3251,"Active datasheet column model unavailable");
    // All proposed visible columns must pass the same original physical
    // projection proof before changing a live view. A newly unhidden
    // unsupported field or a last-column hide is not silently accepted.
    const bool editable=formDatasheetEditableCurrent();
    const auto generated=editable?protectedFormFields():QSet<QString>{};
    const auto projection=formDatasheetColumns(candidate,dataColumns_,dataTypes_,dataColumnTypes_,!subforms_.isEmpty(),loadedTotalsSource_,editable,generated,partialDatasheetQuery_||explicitDatasheetView_,openingFormView_,directTable_&&!layout_.nativeQueryUpdateOnly&&!linkedSubform_,formDatasheetDecimalShapes(db_,physicalFormTable_,dataTypes_,editable,layout_.nativeQueryUpdateOnly?queryWriteVisibleFields_:QStringList{},layout_.nativeQueryUpdateOnly?queryWritePhysicalFields_:QStringList{}));
    if(!projection||!formDatasheetValuesSupported(*projection,recordRows_))throw VbaRuntimeError(3251,"Requested datasheet column arrangement is unsupported");
    try {(void)datasheetComboProofs(db_,candidate,*projection,dataColumns_,dataTypes_,dataColumnTypes_,recordRows_);}
    catch(const std::exception&){throw VbaRuntimeError(3251,"Requested datasheet lookup is unsupported");}
    const auto prior=layout_.controls;layout_.controls=std::move(candidate.controls);
    try {
        refreshFormDatasheet();
        if(!property("la_form_datasheet_active").toBool())throw VbaRuntimeError(3251,"Datasheet view is unavailable after the change");
    } catch(...) {
        layout_.controls=prior;refreshFormDatasheet();throw;
    }
    // Preserve the live record and, where still visible, its active field.
    const auto column=model->columnNames().indexOf(selected);
    if(column>=0&&grid->currentIndex().row()>=0) {
        const QSignalBlocker selection(grid->selectionModel());
        grid->setCurrentIndex(model->index(grid->currentIndex().row(),column));
    }
}

bool AccessFormPreview::canSwitchFormView(int view) const {
    // ViewsAllowed controls the target user view, independently of saved
    // DefaultView. The bounded read-only continuous detail renderer
    // retains Form View identity; Pivot and Design remain separate.
    if((view!=0&&view!=2)||layout_.kind!=linaccess::AccessDocumentKind::Form||
       (layout_.defaultView<0||layout_.defaultView>2)||!opened_||!isWindow()||isHidden()||isMinimized()||
       closed_||closing_||openCancelled_||loading_||navigating_||recordCommandRunning_||!dataSourceAvailable_||
       layout_.popup||layout_.dataEntry||layout_.timerInterval>0||!layout_.events.isEmpty()||!subforms_.isEmpty()||linkedSubform_||
       (QApplication::activeModalWidget()&&QApplication::activeModalWidget()!=this)||
       dataTruncated_||formRecordsetEditor_||formRecordsetDeletedOrdinal_||!recordFieldEdits_.isEmpty()||
       dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()) return false;
    // The alternate grid does not implement these referenced rules yet.
    if(view==2&&(property("la_conditional_reference_matched").toBool()||property("la_native_conditional_rules").isValid()))return false;
    const bool datasheet=property("la_form_datasheet_active").toBool();
    if(datasheet==(view==2)||(view==0&&layout_.viewsAllowed==2)||(view==2&&layout_.viewsAllowed==1))return false;
    if(auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly))
        if(formDatasheetHasTransientEditor(*grid))return false;
    if(view==0&&layout_.defaultView==1&&!canRenderContinuousForm())return false;
    // The form's existing field controls and loaded result must independently
    // prove the supported datasheet projection. This also ensures that a
    // switch back does not conceal event-bearing or unsupported controls.
    try {
        const bool editable=formDatasheetEditableCurrent();
        const auto generated=editable?protectedFormFields():QSet<QString>{};
        const auto projection=formDatasheetColumns(layout_,dataColumns_,dataTypes_,dataColumnTypes_,false,loadedTotalsSource_,editable,generated,true,2,false,formDatasheetDecimalShapes(db_,physicalFormTable_,dataTypes_,editable,layout_.nativeQueryUpdateOnly?queryWriteVisibleFields_:QStringList{},layout_.nativeQueryUpdateOnly?queryWritePhysicalFields_:QStringList{}));
        if(!projection||!formDatasheetValuesSupported(*projection,recordRows_))return false;
        (void)datasheetComboProofs(db_,layout_,*projection,dataColumns_,dataTypes_,dataColumnTypes_,recordRows_);
        if(layout_.datasheetGridlinesColor)(void)resolveOleColor(*layout_.datasheetGridlinesColor);
        return true;
    } catch(const std::exception&) { return false; }
}

void AccessFormPreview::switchFormView(int view) {
    using linaccess::VbaRuntimeError;
    if(!canSwitchFormView(view))throw VbaRuntimeError(2046,"Requested form view is unavailable");
    auto* body=findChild<QHBoxLayout*>("access-form-body");if(!body)throw VbaRuntimeError(2046,"Form view container is unavailable");
    const int target=view==0&&layout_.defaultView==1?1:view;
    if(target==2)buildFormDatasheet(body);
    if(target==1)buildContinuousForm(body);
    const int priorView=openingFormView_;const bool priorExplicit=explicitDatasheetView_;
    openingFormView_=target;explicitDatasheetView_=target==2;
    refreshFormDatasheet();refreshContinuousForm();
    if(property("la_form_datasheet_active").toBool()!=(target==2)||property("la_form_continuous_active").toBool()!=(target==1)) {
        openingFormView_=priorView;explicitDatasheetView_=priorExplicit;refreshFormDatasheet();refreshContinuousForm();
        throw VbaRuntimeError(2046,"Requested form view is unavailable");
    }
    // Same live document, same loaded rows, same native record buffer.
    // No Requery, Form_Open, Form_Load, navigation or forced save.
    applyFormNavigationChrome();
    if(view==2) {
        if(auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly))grid->setFocus(Qt::OtherFocusReason);
    } else if(target==1) {
        if(auto* list=findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly))list->setFocus(Qt::OtherFocusReason);
    } else if(auto* area=findChild<QScrollArea*>("access-form-scroll-area",Qt::FindDirectChildrenOnly)) {
        area->setFocus(Qt::OtherFocusReason);
    }
}

void AccessFormPreview::applyFormNavigationChrome() {
    // These are form-view appearance properties. The bound record model,
    // keyboard/programmatic navigation, and separate editing commands remain.
    if(layout_.kind!=linaccess::AccessDocumentKind::Form)return;
    if(recordSelector_)recordSelector_->setVisible(layout_.navigationButtons);
    if(auto* label=findChild<QLabel*>("access-record-selector-label",Qt::FindDirectChildrenOnly))
        label->setVisible(layout_.navigationButtons);
    if(auto* area=findChild<QScrollArea*>("access-form-scroll-area",Qt::FindDirectChildrenOnly)) {
        area->setHorizontalScrollBarPolicy(layout_.scrollBars&1 ? Qt::ScrollBarAsNeeded : Qt::ScrollBarAlwaysOff);
        area->setVerticalScrollBarPolicy(layout_.scrollBars&2 ? Qt::ScrollBarAsNeeded : Qt::ScrollBarAlwaysOff);
    }
    if(auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly))
        grid->verticalHeader()->setVisible(layout_.recordSelectors);
    if(auto* list=findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);list&&property("la_form_continuous_active").toBool())refreshContinuousForm();
    updateRecordMarker();
}

void AccessFormPreview::updateRecordMarker() {
    if(auto* list=findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);list&&property("la_form_continuous_active").toBool()) {
        if(auto* delegate=dynamic_cast<ContinuousFormDelegate*>(list->itemDelegate())) {
            delegate->presentation.dirty=dirty_;delegate->presentation.recordSelected=recordSelected_;list->viewport()->update();
        }
    }
    auto* marker=findChild<QToolButton*>("access-current-record-marker",Qt::FindDirectChildrenOnly);
    if(!marker)return;
    const bool present=layout_.recordSelectors&&!layout_.recordSource.trimmed().isEmpty()&&!property("la_form_datasheet_active").toBool()&&!property("la_form_continuous_active").toBool();
    const bool selectable=dataSourceAvailable_&&currentRecordIndex_>0&&!closed_&&!openCancelled_;
    const bool fresh=dataSourceAvailable_&&currentRecordIndex_==0&&directTable_&&layout_.allowAdditions;
    marker->setVisible(present);marker->setEnabled(selectable);
    marker->setText(dirty_?QStringLiteral("✎"):fresh?QStringLiteral("*"):selectable?QStringLiteral("▶"):QStringLiteral(" "));
    marker->setToolTip(dirty_?QStringLiteral("Datensatz enthält ungespeicherte Änderungen"):fresh?QStringLiteral("Neuer Datensatz"):QStringLiteral("Aktuellen Datensatz markieren"));
    if(marker->property("la_record_selected").toBool()!=recordSelected_) {
        marker->setProperty("la_record_selected",recordSelected_);
        marker->setStyleSheet(recordSelected_?QStringLiteral("QToolButton { background-color: palette(highlight); color: palette(highlighted-text); }"):QString{});
    }
}

bool AccessFormPreview::flatTabScope() const {
    for (const auto& control:layout_.controls)
        if (control.optionGroupIndex>=0 || control.type=="OptionGroup" || control.type=="Subform" || control.type=="Tab" || control.type=="CustomControl") return false;
    return true;
}

bool AccessFormPreview::advanceTabFocus(bool next) {
    if (cyclingFocus_) return true;
    if (!isWindow() || !opened_ || closed_ || openCancelled_ || layout_.kind!=linaccess::AccessDocumentKind::Form || !flatTabScope())
        return false;
    auto* origin=QApplication::focusWidget(); if (!origin) return false;
    struct Entry { QPointer<QWidget> widget; QString name,section; int index; };
    const auto collect=[&] {
        QVector<Entry> entries;
        for (const auto& control:layout_.controls) {
            auto* widget=controls_.value(control.name.toCaseFolded()).data();
            if (!widget || qobject_cast<QLabel*>(widget) || widget->focusPolicy()==Qt::NoFocus) continue;
            entries.append({widget,control.name,control.section,control.tabIndex});
        }
        const auto section=[](const QString& name) { return name=="FormHeader" ? 0 : name=="FormFooter" ? 2 : 1; };
        std::stable_sort(entries.begin(),entries.end(),[&](const Entry& a,const Entry& b) {
            return section(a.section)!=section(b.section) ? section(a.section)<section(b.section) : a.index<b.index;
        });
        return entries;
    };
    const auto locate=[&](const QVector<Entry>& entries) {
        for (int index=0;index<entries.size();++index)
            if (entries[index].widget && (entries[index].widget==origin || entries[index].widget->isAncestorOf(origin))) return index;
        return -1;
    };
    auto entries=collect(); auto current=locate(entries);
    if (current<0) return false; // Toolbar/navigation focus stays native.
    QScopedValueRollback<bool> cycling(cyclingFocus_,true);
    ++nativeExecutionDepth();
    const auto unwind=qScopeGuard([&] { --nativeExecutionDepth(); disposeClosedForms(); });
    const QPointer<AccessFormPreview> guard(this);
    try {
        if (!commitControl(entries[current].name)) { status_->setText("Tab-Wechsel abgebrochen (2501)"); return true; }
        if (!guard || closed_ || QApplication::focusWidget()!=origin) return true;
        entries=collect(); current=locate(entries); if (current<0) return true;
        const auto eligible=[](const Entry& entry) { return entry.widget && entry.widget->isVisible() && entry.widget->isEnabled() && (entry.widget->focusPolicy()&Qt::TabFocus); };
        const int step=next ? 1 : -1;
        bool recordNavigation=false;
        int target=current+step;
        for (;target>=0 && target<entries.size();target+=step) if (eligible(entries[target])) break;
        if (target<0 || target>=entries.size()) {
            if (layout_.cycle==2) throw linaccess::VbaRuntimeError(3251,"Page cycle unsupported");
            if (layout_.cycle==0 && !layout_.recordSource.trimmed().isEmpty() && !(next && currentRecordIndex_==0 && !dirty_)) {
                if (!dataSourceAvailable_) throw linaccess::VbaRuntimeError(dataSourceErrorNumber_ ? dataSourceErrorNumber_ : 3078,"Record source unavailable");
                if (dataTruncated_) throw linaccess::VbaRuntimeError(3035,"Incomplete record navigation");
                if (next && !directTable_ && currentRecordIndex_==recordRows_.size()) throw linaccess::VbaRuntimeError(2046,"Read-only source has no new record");
                PreviewVbaHost host(*this); host.gotoRecord(next ? 1 : 0);recordNavigation=true;
                if (!guard || closed_ || QApplication::focusWidget()!=origin) return true;
                entries=collect();
            }
            target=next ? 0 : entries.size()-1;
            for (;target>=0 && target<entries.size();target+=step) if (eligible(entries[target])) break;
        }
        if (target>=0 && target<entries.size() && eligible(entries[target])) {
            const auto destination=entries[target].widget;
            if(!closed_&&!openCancelled_&&destination&&destination->isVisible()&&destination->isEnabled()) {
                const auto reason=next ? Qt::TabFocusReason : Qt::BacktabFocusReason;
                if(recordNavigation)destination->setFocus(reason);
                else (void)focusControlWithEvents(origin,destination,reason);
            }
        }
    } catch (const linaccess::VbaRuntimeError& error) {
        if (guard && !closed_) status_->setText("Tab-Wechsel abgebrochen ("+QString::number(error.number)+")");
    } catch (const std::exception&) {
        if (guard && !closed_) status_->setText("Tab-Wechsel abgebrochen (5)");
    }
    return true;
}

bool AccessFormPreview::loadRecords(const std::optional<ReadOnlySortAnchor>& anchor) {
    if(linkedSubform_) {layout_.allowAdditions=linkedSubform_->addNew && linkedValue_.has_value();layout_.allowDeletions=linkedSubform_->deleteExisting && linkedValue_.has_value();}
    reportAggregateValues_.clear();loadedReportSourceSql_.clear();
    if (reportPageView_) reportPageView_->setProperty("la_report_pages_valid",false);
    recordsetSnapshot_.reset();formRecordsetNoMatch_.reset();formRecordsetDeletedOrdinal_.reset();
    const bool wasNew = initialized_ && currentRecordIndex_ == 0 && directTable_ && dataSourceAvailable_ && layout_.kind==linaccess::AccessDocumentKind::Form && layout_.allowAdditions;
    const auto oldId = currentRecordIndex_ > 0 && currentRecordIndex_ <= rowIds_.size()
        ? rowIds_[currentRecordIndex_-1] : QVariant{};
    const int oldIndex = currentRecordIndex_;
    recordSelector_->blockSignals(true);
    recordSelector_->clear(); recordRows_.clear(); rowIds_.clear(); dataColumns_.clear(); dataTypes_.clear(); dataColumnTypes_.clear(); recordIdentity_.clear(); physicalFormTable_.clear();queryWriteSql_.clear();queryWritePredicate_.clear();queryWriteOrdering_.clear();queryWritePhysicalFields_.clear();queryWriteVisibleFields_.clear();queryWriteVisibleSql_.clear();queryWriteIdentityAlias_.clear();entryFilterSql_.clear();entryFilterIdentityAlias_.clear();entryFilterPhysicalPredicate_.clear();directRecordsetScopeSql_.clear();queryWriteSchemaVersion_=0; tableLiteralDefaults_.clear();
    dataSourceAvailable_ = false; directTable_ = false; dataTruncated_ = false;loadedTotalsSource_=false;
    loadedPhysicalSchemaVersion_=-1;
    dataSourceErrorNumber_=0;
    const auto source = layout_.recordSource.trimmed();
    recordSelector_->addItem(layout_.kind==linaccess::AccessDocumentKind::Report ? "(Kein Datensatz)" : source.isEmpty() ? "(Ungebunden)" : "(Neuer Datensatz)");
    if (auto* model=qobject_cast<QStandardItemModel*>(recordSelector_->model());model && model->item(0)) model->item(0)->setEnabled(layout_.kind==linaccess::AccessDocumentKind::Form && layout_.allowAdditions && !source.isEmpty());
    if (!source.isEmpty() && db_.isOpen()) {
        try {
            verifyPendingNamedFilter();
            if(layout_.nativeQueryUpdateOnly) {
                if(!subforms_.isEmpty())
                    throw linaccess::VbaRuntimeError(3251,"Native query update form requires its original flat query");
                const auto proof=linaccess::nativeFormQueryWriteProof(db_,source,recordParameters_?&recordParameters_->values:nullptr);
                if(partialDatasheetQuery_&&!partialDatasheetProjection(db_,proof))
                    throw linaccess::VbaRuntimeError(3251,"Partial datasheet query write proof changed");
                if(layout_.dataEntry&&(!layout_.nativeQueryFullWrites||proof.parameterized))
                    throw linaccess::VbaRuntimeError(3251,"Query DataEntry requires the complete unparameterized original source");
                // A saved QueryDef can be replaced while a form remains
                // open. Never reinterpret committed entry rowids against a
                // different query/table/schema merely because Requery loads
                // another complete projection with coincidentally equal IDs.
                if(layout_.dataEntry&&layout_.allowAdditions&&!dataEntryRows_.isEmpty()&&
                   (proof.sql!=dataEntryQuerySql_||proof.table!=dataEntryQueryTable_||proof.schemaVersion!=dataEntryQuerySchemaVersion_))
                    throw linaccess::VbaRuntimeError(3420,"DataEntry query session source changed; leave DataEntry before reopening");
                if(proof.parameterized && !recordParameters_) throw linaccess::VbaRuntimeError(3061,"Editable query form requires manual parameter values");
                if(recordParameters_ && (!proof.parameterized || proof.parameterSource!=recordParameters_->source)) throw linaccess::VbaRuntimeError(3420,"Parameterized record source changed");
                if(filterOn_ && !proof.completeUnaliased) throw linaccess::VbaRuntimeError(3251,"Additional query-form filters require the complete physical projection");
                if(layout_.nativeQueryFullWrites && (!proof.predicate.isEmpty() || !proof.completeUnaliased)) throw linaccess::VbaRuntimeError(3251,"Unfiltered query write proof changed");
                physicalFormTable_=proof.table;queryWriteSql_=proof.sql;queryWritePredicate_=proof.predicate;
                queryWriteOrdering_=proof.ordering;queryWriteSchemaVersion_=proof.schemaVersion;queryWritePhysicalFields_=proof.physicalFields;queryWriteVisibleFields_=proof.visibleFields;directTable_=layout_.recordsetType!=2;
            } else {
                directTable_ = !linkedSubform_ && layout_.kind==linaccess::AccessDocumentKind::Form && linaccess::nativeFormWritableTable(db_,source) && layout_.recordsetType!=2;
                if(directTable_) physicalFormTable_=source;
            }
            if(recordParameters_ && directTable_ && !layout_.nativeQueryUpdateOnly) throw linaccess::VbaRuntimeError(3420,"Parameterized record source changed");
            if (!directTable_ && !layout_.nativeQueryUpdateOnly) {
                auto plan=linkedSubform_ && !linkedSubform_->querySource.isEmpty()?linaccess::compileAccessQuery(linkedSubform_->querySource):controlSourcePlan(db_,source);const auto loadedSource=plan.source;
                const auto totalsSource=layout_.kind==linaccess::AccessDocumentKind::Form&&openingFormView_==2&&!linkedSubform_ ? linaccess::readOnlyTotalsFormSource(db_,loadedSource):std::nullopt;
                if(recordParameters_ && plan.source!=recordParameters_->source) throw linaccess::VbaRuntimeError(3420,"Parameterized record source changed");
                if(linkedSubform_) {
                    const auto& link=*linkedSubform_;
                    if(source!=link.childTable || filterOn_ || orderByOn_)throw linaccess::VbaRuntimeError(3251,"Linked source or overlay changed");
                    const auto verified=link.unboundTextMaster?linaccess::checkedNativeUnboundTextSubform(db_,link.masterTable,link.masterField,link.childTable,link.childField):linaccess::checkedNativeLinkedSubform(db_,link.masterTable,link.masterField,link.childTable,link.childField);
                    if(verified.querySource!=link.querySource || verified.pairs!=link.pairs || verified.unboundTextMaster!=link.unboundTextMaster)throw linaccess::VbaRuntimeError(3420,"Linked query definition changed; reopen the parent");
                    // Mandatory predicate is not the editable Filter property.
                    // An unknown/new master may never expose unfiltered rows.
                    QString condition="False";
                    if(linkedValue_) {
                        QStringList predicates;for(int i=0;i<link.pairs.size();++i) {
                            const auto& pair=link.pairs[i];auto literal=linkedValue_->at(i).toString();
                            if(pair.text) {literal.replace("'","''");literal="'"+literal+"'";}
                            predicates.append(link.unboundTextMaster?"StrComp(["+pair.child+"],"+literal+",0)=0":"["+pair.child+"]="+literal);
                        }
                        condition=predicates.join(" AND ");
                    }
                    plan=linaccess::filterAccessQueryPlan(db_,plan,condition);
                }
                if (filterOn_) plan=linaccess::filterAccessQueryPlan(db_,plan,filter_);
                if(orderByOn_) plan=linaccess::sortAccessQueryPlan(db_,plan,orderBy_,linkedSubform_?QString{}:source);
                auto result = linaccess::executeAccessQueryPlan(db_,plan,linaccess::bindAccessQueryParameters(plan,recordParameters_?recordParameters_->values:QMap<QString,QVariant>{}));
                if(linkedSubform_&&linkedSubform_->unboundTextMaster) {
                    const auto& link=*linkedSubform_;const int index=columnIndex(link.pairs[0].child,result.columns);
                    if(index<0)throw linaccess::VbaRuntimeError(3251,"Linked text output unavailable after filtering");
                    for(const auto& row:result.rows) {const auto value=row.value(index);if(!linkedValue_||value.isNull()||value.metaType().id()!=QMetaType::QString||value.toString()!=linkedValue_->first().toString())throw linaccess::VbaRuntimeError(3251,"Linked text output did not match the current control exactly");}
                }
                for(int column=0;column<result.columns.size();++column) {
                    const auto type=result.columnTypes.value(column);
                    if((type=="CURRENCY_TICKS" || type=="DECIMAL_EXACT")
                       && result.types.value(result.columns[column].toCaseFolded())!=type)
                        throw linaccess::VbaRuntimeError(3251,"Ambiguous exact field in control source");
                }
                dataColumns_ = result.columns; dataTypes_=result.types; dataColumnTypes_=result.columnTypes;
                loadedTotalsSource_=totalsSource.has_value();
                if(totalsSource&&!totalsSource->column.isEmpty()) {
                    const auto type=totalsSource->displayType;
                    // The declared field proves the display units, but the
                    // executed result still needs native signed-Long storage
                    // or Null. Never retype DAO metadata or underlying VBA.
                    bool valid=type=="INTEGER4"&&result.columns.size()==1&&result.rows.size()<=1&&
                        result.columns.front().compare(totalsSource->column,Qt::CaseInsensitive)==0&&
                        (result.columnTypes.value(0).isEmpty()||result.columnTypes.value(0)==type)&&
                        (result.types.value(result.columns.front().toCaseFolded()).isEmpty()||result.types.value(result.columns.front().toCaseFolded())==type);
                    for(const auto& row:result.rows) {
                        if(row.size()!=1){valid=false;break;}
                        const auto value=row.front();if(value.isNull())continue;
                        const auto kind=value.metaType().id();bool converted=false;const auto integer=value.toLongLong(&converted);
                        if((kind!=QMetaType::Int&&kind!=QMetaType::LongLong)||!converted||integer<std::numeric_limits<qint32>::min()||integer>std::numeric_limits<qint32>::max())valid=false;
                    }
                    if(valid){dataColumnTypes_.resize(1);dataColumnTypes_[0]=type;}
                    else loadedTotalsSource_=false;
                }
                // The query engine has already returned a bounded complete
                // result (at most its 100,000-row execution limit). A proved
                // read-only datasheet can preserve that existing membership
                // without requesting or inventing additional rows.
                bool completeDatasheet=false;
                if(result.rows.size()>10000 && findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly)) {
                    const auto projection=formDatasheetColumns(layout_,dataColumns_,dataTypes_,dataColumnTypes_,!subforms_.isEmpty(),loadedTotalsSource_,false,{},explicitDatasheetView_,openingFormView_);
                    if(projection&&formDatasheetValuesSupported(*projection,result.rows))try {
                        if(layout_.datasheetGridlinesColor)(void)resolveOleColor(*layout_.datasheetGridlinesColor);
                        completeDatasheet=true;
                    } catch(const linaccess::VbaRuntimeError&) {}
                }
                dataTruncated_ = !completeDatasheet && result.rows.size()>10000;
                recordRows_ = completeDatasheet?std::move(result.rows):result.rows.mid(0,10000);
                for (int i = 0; i < recordRows_.size(); ++i)
                    recordSelector_->addItem("Datensatz " + QString::number(i+1));
                dataSourceAvailable_ = true;
                if(layout_.kind==linaccess::AccessDocumentKind::Report)loadedReportSourceSql_=loadedSource;
            } else {
                checkPhysicalRecordSource();
                if(!layout_.nativeQueryUpdateOnly&&!linkedSubform_){
                    QSqlQuery schema(db_);
                    if(!schema.exec("PRAGMA main.schema_version")||!schema.next())throw linaccess::VbaRuntimeError(3146,"Form source schema version unavailable");
                    loadedPhysicalSchemaVersion_=schema.value(0).toLongLong();schema.finish();
                }
                const auto physicalTypes=linaccess::sqliteColumnTypes(db_,physicalFormTable_);
                if(layout_.nativeQueryUpdateOnly) {
                    for(int i=0;i<queryWritePhysicalFields_.size();++i)
                        dataTypes_.insert(queryWriteVisibleFields_[i].toCaseFolded(),physicalTypes.value(queryWritePhysicalFields_[i].toCaseFolded()));
                } else dataTypes_=physicalTypes;
                linaccess::SqliteExecutionBudget budget(db_);
                QSqlQuery query(db_);
                auto name=physicalFormTable_; name.replace(']',"]]");
                recordIdentity_=physicalRowIdentity();QString identityAlias="__la_rowid";
                QStringList sortColumns;const auto record=db_.record(physicalFormTable_);
                for(int i=0;i<record.count();++i) sortColumns.append(record.fieldName(i));
                while(sortColumns.contains(identityAlias,Qt::CaseInsensitive) || queryWriteVisibleFields_.contains(identityAlias,Qt::CaseInsensitive)) identityAlias+='_';
                const auto quotedField=[](QString field){return '['+field.replace(']',"]]")+']';};
                QStringList sourceColumns{quotedField(recordIdentity_)+" AS "+quotedField(identityAlias)};
                if(layout_.nativeQueryUpdateOnly) {
                    for(int i=0;i<queryWritePhysicalFields_.size();++i) {
                        auto field=quotedField(queryWritePhysicalFields_[i]);
                        if(queryWriteVisibleFields_[i]!=queryWritePhysicalFields_[i])field+=" AS "+quotedField(queryWriteVisibleFields_[i]);
                        sourceColumns.append(field);
                    }
                } else for(const auto& field:sortColumns) sourceColumns.append(quotedField(field));
                auto plan=linaccess::compileAccessQuery("SELECT "+sourceColumns.join(',')+" FROM ["+name+"]");
                if(layout_.nativeQueryUpdateOnly) {
                    if(!queryWritePredicate_.isEmpty())plan.sql+=" WHERE ("+queryWritePredicate_+")";
                    // This is the exact checked compiled physical source; the
                    // filter wrapper must not recompile away its predicate.
                    plan.source.clear();plan.compiledSql.clear();plan.resultTypes={"INTEGER"};
                    for(const auto& field:queryWriteVisibleFields_)plan.resultTypes.append(dataTypes_.value(field.toCaseFolded()));
                }
                if(filterOn_ && !filter_.trimmed().isEmpty()) plan=linaccess::filterAccessQueryPlan(db_,plan,filter_);
                if(layout_.nativeQueryUpdateOnly && !plan.parameters.isEmpty()) throw linaccess::VbaRuntimeError(3061,"Additional query-form parameters unavailable");
                const auto order=orderByOn_ ? linaccess::accessOrderByClause(orderBy_,layout_.nativeQueryUpdateOnly?queryWriteVisibleFields_:sortColumns,layout_.nativeQueryUpdateOnly?QString{}:source) :
                    layout_.nativeQueryUpdateOnly?queryWriteOrdering_:QString{};
                auto statement=plan.sql;
                if(layout_.nativeQueryUpdateOnly) {queryWriteVisibleSql_=statement;queryWriteIdentityAlias_=identityAlias;}
                if((layout_.dataEntry||(!layout_.nativeQueryUpdateOnly&&!linkedSubform_&&directTable_))&&filterOn_&&!filter_.trimmed().isEmpty()&&plan.parameters.isEmpty()&&
                    (!layout_.nativeQueryUpdateOnly||(layout_.nativeQueryFullWrites&&queryWritePredicate_.isEmpty()&&!recordParameters_&&
                        queryWritePhysicalFields_==sortColumns&&queryWriteVisibleFields_==sortColumns))) {
                    // A read-only filter can be more general than a writable
                    // entry scope. Only retain an independent physical proof
                    // for the deterministic, complete physical-table grammar.
                    // A query entry overlay is allowed only on its exact
                    // original unfiltered full projection.
                    try {
                        const auto entry=linaccess::nativeFormQueryWriteProof(db_,"SELECT * FROM ["+QString(physicalFormTable_).replace(']',"]]")+"] WHERE ("+filter_+")");
                        if(entry.table==physicalFormTable_&&entry.completeUnaliased&&!entry.parameterized&&entry.ordering.isEmpty()&&entry.physicalFields==sortColumns&&!entry.predicate.isEmpty()){
                            entryFilterSql_=statement;entryFilterIdentityAlias_=identityAlias;entryFilterPhysicalPredicate_=entry.predicate;
                        }
                    } catch(const std::exception&) {}
                }
                if(!layout_.dataEntry&&!layout_.nativeQueryUpdateOnly&&!linkedSubform_&&directTable_&&
                   (filterOn_||orderByOn_)&&plan.parameters.isEmpty()&&(!filterOn_||!entryFilterPhysicalPredicate_.isEmpty()))
                    directRecordsetScopeSql_=statement+order;
                QVariantList entryBindings;
                if(layout_.dataEntry && layout_.allowAdditions) {
                    QStringList entryPlaceholders;
                    for(const auto id:dataEntryRows_) { entryPlaceholders.append("?"); entryBindings.append(id); }
                    const auto entryCriteria=entryPlaceholders.isEmpty() ? QString("0")
                        : sqlIdentifier(identityAlias)+" IN ("+entryPlaceholders.join(',')+")";
                    statement="SELECT * FROM ("+statement+") WHERE "+entryCriteria;
                }
                // Do not let SQLite reinterpret a missing double-quoted
                // Access filter field as a string literal and silently show
                // no rows. Prepare the real filtered statement strictly, as
                // the query metadata and designer already do.
                const bool prepared=[&]{
                    if(!filterOn_||filter_.trimmed().isEmpty())return query.prepare(statement+order);
                    const auto handle=db_.driver()->handle();
                    if(!handle.isValid()||QByteArray(handle.typeName())!="sqlite3*")
                        throw linaccess::VbaRuntimeError(3251,"Strict form filter connection unavailable");
                    auto* connection=*static_cast<sqlite3* const*>(handle.constData());int previousDqs=0;
                    if(!connection||sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,-1,&previousDqs)!=SQLITE_OK||
                       sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,0,nullptr)!=SQLITE_OK)
                        throw linaccess::VbaRuntimeError(3251,"Strict form filter preparation unavailable");
                    const auto restore=qScopeGuard([&]{sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,previousDqs,nullptr);});
                    return query.prepare(statement+order);
                }();
                if(prepared) for(const auto& id:entryBindings) query.addBindValue(id);
                if (!prepared || !query.exec()) {
                    const auto message=query.lastError().text().toCaseFolded();
                    const auto typed=linaccess::jetSqlFunctionErrorNumber(message.toStdString());
                    const auto code=typed ? *typed : (message.contains("syntax error") || message.contains("incomplete input")) ? 3075 : message.contains("no such table") ? 3078 : message.contains("no such function") ? 3085 : message.contains("interrupted") ? 3035 : 3146;
                    throw linaccess::VbaRuntimeError(code,"Record source query failed");
                }
                for (int i = 1; i < query.record().count(); ++i) dataColumns_ << query.record().fieldName(i);
                if(layout_.nativeQueryUpdateOnly && dataColumns_!=queryWriteVisibleFields_) throw linaccess::VbaRuntimeError(3251,"Editable query output fields changed");
                while (query.next()) {
                    if (recordRows_.size() >= 10000) { dataTruncated_ = true; break; }
                    QVariantList row;
                    rowIds_.push_back(query.value(0));
                    for (int i = 1; i < query.record().count(); ++i) row << query.value(i);
                    recordRows_.push_back(row);
                    recordSelector_->addItem("Datensatz " + QString::number(recordRows_.size()));
                }
                if (query.lastError().isValid()) throw std::runtime_error("Record source read interrupted");
                query.finish();
                if(layout_.nativeQueryUpdateOnly && dataTruncated_) throw linaccess::VbaRuntimeError(3035,"Incomplete editable form query");
                if(directTable_ && (!layout_.nativeQueryUpdateOnly || layout_.nativeQueryFullWrites || partialDatasheetQuery_ || (linkedSubform_ && linkedSubform_->addNew))) tableLiteralDefaults_=linaccess::nativeTableLiteralDefaults(db_,physicalFormTable_);
                if(linkedSubform_ && layout_.allowAdditions && linkedValue_)for(int i=0;i<linkedSubform_->pairs.size();++i)tableLiteralDefaults_.insert(linkedSubform_->pairs[i].child.toCaseFolded(),linkedValue_->at(i));
                if(layout_.nativeQueryUpdateOnly&&layout_.dataEntry&&layout_.allowAdditions&&dataEntryRows_.isEmpty()){
                    dataEntryQuerySql_=queryWriteSql_;dataEntryQueryTable_=physicalFormTable_;
                    dataEntryQuerySchemaVersion_=queryWriteSchemaVersion_;
                }
                dataSourceAvailable_ = true;
            }
        } catch (const std::exception& error) {
            const auto* typed=dynamic_cast<const linaccess::VbaRuntimeError*>(&error);
            dataSourceErrorNumber_=typed ? (typed->number==3265 ? 3078 : typed->number) : 3146;
            recordRows_.clear(); rowIds_.clear(); dataColumns_.clear();directTable_=false;
            while (recordSelector_->count() > 1) recordSelector_->removeItem(recordSelector_->count()-1);
        }
    }
    int selected = wasNew ? 0 : !oldId.isNull() ? rowIds_.indexOf(oldId)+1
        : oldIndex > 0 ? qMin(oldIndex,recordSelector_->count()-1) : recordSelector_->count() > 1 ? 1 : 0;
    if (selected <= 0 && !wasNew && recordSelector_->count() > 1) selected = 1;
    bool anchorRestored=!anchor.has_value();
    if(anchor&&dataSourceAvailable_&&!dataTruncated_&&!directTable_) {
        const int col=columnIndex(anchor->field,dataColumns_);
        int match=-1;bool valid=col>=0;
        for(int row=0;valid&&row<recordRows_.size();++row) {
            const auto value=recordRows_[row].value(col);
            if(value.isNull()||(value.metaType().id()!=QMetaType::Int&&value.metaType().id()!=QMetaType::LongLong)){valid=false;break;}
            if(value.toLongLong()==anchor->key) {
                if(match>=0){valid=false;break;}
                match=row;
            }
        }
        if(valid&&match>=0){selected=match+1;anchorRestored=true;}
    }
    if(auto* model=qobject_cast<QStandardItemModel*>(recordSelector_->model());model && model->item(0)) {
        const bool available=layout_.kind==linaccess::AccessDocumentKind::Form && dataSourceAvailable_ && directTable_ && layout_.allowAdditions;
        model->item(0)->setEnabled(available);
        if(!source.isEmpty() && !available) model->item(0)->setText("(Kein Datensatz)");
    }
    recordSelector_->setCurrentIndex(selected);
    currentRecordIndex_ = selected; initialized_ = true;
    recordSelector_->blockSignals(false);
    loadRecord();
    if (auto* save = findChild<QPushButton*>("access-save-record")) save->setEnabled(dataSourceAvailable_ && directTable_ && (!layout_.nativeQueryUpdateOnly || layout_.allowAdditions || !recordRows_.isEmpty()));
    if (status_) status_->setText(source.isEmpty() && layout_.kind==linaccess::AccessDocumentKind::Form
        ? "Ungebundenes Formular: "+QString::number(renderedControls_)+" Elemente."
        : dataSourceAvailable_
        ? "Access-Layout: " + QString::number(renderedControls_) + " Elemente, "
            + QString::number(recordRows_.size()) + " Datensätze." + (!directTable_ ? " Datenquelle schreibgeschützt." : "") + (dataTruncated_ ? " Anzeige auf die ersten 10000 begrenzt." : "")
        : "Die Datenquelle ist nicht verfügbar oder ihre Ausführung wurde abgebrochen: " + source);
    if(status_&&openingFormView_==1&&!property("la_form_continuous_active").toBool()&&dataSourceAvailable_)
        status_->setText(status_->text()+" Endlosformular außerhalb des unterstützten Bereichs; Einzelansicht.");
    refreshReportPageView();
    return anchorRestored;
}

void AccessFormPreview::refreshExistingRecords(bool currentOnly) {
    using linaccess::VbaRuntimeError;
    if(layout_.kind!=linaccess::AccessDocumentKind::Form)throw VbaRuntimeError(438,"Refresh requires a form");
    if(refreshingRecords_||loading_||closing_||closed_||openCancelled_||recordCommandRunning_||!opened_)
        throw VbaRuntimeError(3251,"Form Refresh is unavailable during the current operation");
    if(formRecordsetEditor_||dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()||!recordFieldEdits_.isEmpty())
        throw VbaRuntimeError(2501,"Form Refresh requires an unchanged record");
    if(!directTable_||!dataSourceAvailable_||layout_.dataEntry||linkedSubform_||
       !subforms_.isEmpty()||dataTruncated_||currentRecordIndex_<=0||rowIds_.size()!=recordRows_.size()||dataColumns_.isEmpty())
        throw VbaRuntimeError(3251,"Native Refresh requires a complete, clean physical-source form with an existing record");
    if(currentOnly && (layout_.nativeQueryUpdateOnly||saving_||navigating_||!validatingControl_.isEmpty()))
        throw VbaRuntimeError(3251,"Form Recordset.Move 0 requires a clean direct-table form");
    QScopedValueRollback<bool> refreshing(refreshingRecords_,true);
    checkPhysicalRecordSource();
    const auto schema=[&]{
        QSqlQuery query(db_);if(!query.exec("PRAGMA main.schema_version")||!query.next())throw VbaRuntimeError(3146,"Form source schema version unavailable");
        return query.value(0).toLongLong();
    };
    const auto sourceVersion=layout_.nativeQueryUpdateOnly?queryWriteSchemaVersion_:loadedPhysicalSchemaVersion_;
    if(sourceVersion<0||schema()!=sourceVersion)
        throw VbaRuntimeError(3420,"Form source schema changed; use Requery");
    const auto fields=db_.record(physicalFormTable_);QStringList currentColumns;
    for(int i=0;i<fields.count();++i)currentColumns.append(fields.fieldName(i));
    const auto physicalTypes=linaccess::sqliteColumnTypes(db_,physicalFormTable_);
    const auto physicalFields=layout_.nativeQueryUpdateOnly?queryWritePhysicalFields_:dataColumns_;
    if(layout_.nativeQueryUpdateOnly){
        // The visible names are aliases, never substitute them for physical
        // fields in a refresh: a visible alias may shadow an unrelated column.
        if(queryWriteVisibleFields_!=dataColumns_||physicalFields.size()!=dataColumns_.size())
            throw VbaRuntimeError(3420,"Form query projection changed; use Requery");
        QMap<QString,QString> projectedTypes;
        for(int i=0;i<physicalFields.size();++i){
            if(!currentColumns.contains(physicalFields[i],Qt::CaseInsensitive))
                throw VbaRuntimeError(3420,"Form physical projection changed; use Requery");
            projectedTypes.insert(dataColumns_[i].toCaseFolded(),physicalTypes.value(physicalFields[i].toCaseFolded()));
        }
        if(projectedTypes!=dataTypes_)throw VbaRuntimeError(3420,"Form source column types changed; use Requery");
    }else if(currentColumns!=dataColumns_||physicalTypes!=dataTypes_)
        throw VbaRuntimeError(3420,"Form source columns changed; use Requery");
    QHash<qlonglong,qsizetype> rowPositions;
    QStringList placeholders;QVariantList requestIds,keyBindings;QString keyPredicate;
    QSet<qlonglong> uniqueIds;
    for(qsizetype i=0;i<rowIds_.size();++i){
        bool valid=false;const auto id=rowIds_[i].toLongLong(&valid);
        if(!valid||uniqueIds.contains(id))throw VbaRuntimeError(3251,"Form Refresh requires unique physical row identities");
        uniqueIds.insert(id);
        if(!currentOnly || i==currentRecordIndex_-1){rowPositions.insert(id,i);placeholders.append("?");requestIds.append(rowIds_[i]);}
    }
    if(currentOnly) {
        // A rowid can be reused. Prove the current exact primary-key tuple
        // in the same query; never adopt a replacement or a no-key row.
        const auto primary=db_.primaryIndex(physicalFormTable_);QStringList keyFields;QVariantList observed;
        if(primary.isEmpty() || requestIds.size()!=1)throw VbaRuntimeError(3251,"Form Recordset.Move 0 requires a proven primary-key row");
        const auto original=recordRows_.value(currentRecordIndex_-1);
        for(int i=0;i<primary.count();++i){
            const auto field=primary.fieldName(i);const auto column=columnIndex(field,dataColumns_);
            if(column<0 || column>=original.size() || original[column].isNull())throw VbaRuntimeError(3251,"Form current record primary key unavailable");
            keyFields.append(sqlIdentifier(field));observed.append(original[column]);
        }
        keyPredicate=linaccess::observedRecordPredicate(keyFields,observed,keyBindings);
    }
    QStringList projection{sqlIdentifier(recordIdentity_)};
    for(const auto& field:physicalFields)projection.append(sqlIdentifier(field));
    QVector<QVariantList> refreshed=recordRows_;QSet<qlonglong> seen;
    {
        linaccess::SqliteExecutionBudget budget(db_);QSqlQuery query(db_);
        if(!query.prepare("SELECT "+projection.join(',')+" FROM main."+sqlIdentifier(physicalFormTable_)+" WHERE "+sqlIdentifier(recordIdentity_)+" IN ("+placeholders.join(',')+")"+keyPredicate))
            throw VbaRuntimeError(3146,"Form Refresh statement could not be prepared");
        for(const auto& id:requestIds)query.addBindValue(id);for(const auto& value:keyBindings)query.addBindValue(value);
        if(!query.exec())throw VbaRuntimeError(3146,"Form Refresh query failed");
        while(query.next()){
            bool valid=false;const auto id=query.value(0).toLongLong(&valid);
            if(!valid||!rowPositions.contains(id)||seen.contains(id))throw VbaRuntimeError(3420,"Form Refresh identity changed");
            QVariantList row;for(int i=0;i<dataColumns_.size();++i)row.append(query.value(i+1));
            refreshed[rowPositions.value(id)]=std::move(row);seen.insert(id);
        }
        if(query.lastError().isValid())throw VbaRuntimeError(3146,"Form Refresh read interrupted");
    }
    // Access keeps the old membership, including deleted placeholders.
    // The native form does not yet render deleted placeholders; refuse
    // atomically instead of silently dropping a row or inventing its data.
    if(seen.size()!=requestIds.size())throw VbaRuntimeError(3167,currentOnly?"Current record was deleted or its identity changed; use Requery":"A displayed record was deleted; use Requery");
    if(schema()!=sourceVersion)throw VbaRuntimeError(3420,"Form source schema changed during Refresh");
    if(layout_.nativeQueryUpdateOnly)checkPhysicalRecordSource();
    if(recordsetSnapshot_)linaccess::refreshDaoSnapshot(recordsetSnapshot_,dataColumns_,dataTypes_,refreshed,rowIds_,{});
    recordRows_=std::move(refreshed);loadRecord();
    if(!currentOnly&&opened_&&initialCurrentDispatched_&&!closed_&&!openCancelled_)(void)formEvent("OnCurrent","Form_Current");
}

void AccessFormPreview::verifyPreparedReportSource() const {
    if(layout_.kind!=linaccess::AccessDocumentKind::Report || closed_ || openCancelled_ || !db_.isOpen())
        throw linaccess::VbaRuntimeError(3420,"Bericht ist nicht mehr verfügbar.");
    const auto source=layout_.recordSource.trimmed();
    if(source.isEmpty()) return;
    if(!dataSourceAvailable_ || loadedReportSourceSql_.isEmpty() || controlSourcePlan(db_,source).source!=loadedReportSourceSql_)
        throw linaccess::VbaRuntimeError(3420,"Geladene Berichtsquelle wurde geändert.");
    linaccess::verifyNativeDocumentParameters(db_,source,recordParameters_);
}

void AccessFormPreview::setRecordSourceState(const QString& requested) {
    if(linkedSubform_)throw linaccess::VbaRuntimeError(3251,"Linked browsing subform cannot change source, edit policy or overlay");
    if(layout_.nativeQueryUpdateOnly) throw linaccess::VbaRuntimeError(3251,"Changing an update-only query source is unsupported");
    using linaccess::VbaRuntimeError;
    if(layout_.kind!=linaccess::AccessDocumentKind::Form) throw VbaRuntimeError(438,"Form RecordSource requires a form");
    if(closed_ || openCancelled_ || !db_.isOpen()) throw VbaRuntimeError(3420,"Form source is unavailable");
    if(changingRecordSource_ || changingOrder_ || changingFilter_ || changingDataEntry_ || recordCommandRunning_ || saving_ || loading_ || navigating_ || closing_ || insertionEventRunning_ || !validatingControl_.isEmpty())
        throw VbaRuntimeError(3251,"Reentrant form RecordSource changes are unsupported");
    if(layout_.dataEntry || !subforms_.isEmpty()) throw VbaRuntimeError(3251,"RecordSource changes require a flat form outside DataEntry mode");
    const auto candidate=requested.trimmed();
    if(pendingNamedFilter_ && pendingNamedFilter_->fromCaller) {
        if(candidate!=pendingNamedFilter_->recordSource)
            throw VbaRuntimeError(3251,"Conflicting Form_Open RecordSource with caller-named selection");
        verifyPendingNamedFilter();return;
    }
    if(candidate.isEmpty() || candidate.size()>32768 || !candidate.isValidUtf16() || candidate.contains(QChar::Null))
        throw VbaRuntimeError(3251,"Native form RecordSource requires a bounded bound selection source");
    if(recordParameters_ && candidate!=layout_.recordSource.trimmed())
        throw VbaRuntimeError(3251,"Cannot change a form source with active parameter bindings");
    struct Prepared {QString sql,identity;QStringList columns;QVector<QString> types;qlonglong schemaVersion{};};
    const auto prepare=[&] {
        Prepared result;
        if(db_.tables(QSql::Tables).contains(candidate,Qt::CaseInsensitive)) {
            if(candidate.startsWith("_la_",Qt::CaseInsensitive) || candidate.startsWith("sqlite_",Qt::CaseInsensitive))
                throw VbaRuntimeError(3251,"Internal table is not a form record target");
            QSqlQuery check(db_);
            if(!check.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE")) throw VbaRuntimeError(3146,"Form source scope unavailable");
            check.addBindValue(candidate);if(!check.exec()) throw VbaRuntimeError(3146,"Form source scope unavailable");
            if(check.next()) throw VbaRuntimeError(3251,"Shadowed form source unsupported");check.finish();
            if(!check.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE")) throw VbaRuntimeError(3146,"Form table scope unavailable");
            check.addBindValue(candidate);if(!check.exec() || !check.next()) throw VbaRuntimeError(3251,"Physical form table unavailable");check.finish();
            try {if(linaccess::aceAttachmentTableArchive(db_,candidate)) throw VbaRuntimeError(3251,"ACE attachment snapshot is read-only");}
            catch(const VbaRuntimeError&) {throw;}catch(const std::exception&) {throw VbaRuntimeError(3251,"ACE snapshot protection could not be verified");}
            const auto schema=db_.record(candidate);
            for(const auto* name:{"rowid","_rowid_","oid"}) {
                bool shadowed=false;for(int i=0;i<schema.count();++i) if(schema.fieldName(i).compare(name,Qt::CaseInsensitive)==0) shadowed=true;
                if(shadowed) continue;
                if(check.prepare("SELECT "+sqlIdentifier(candidate)+'.'+sqlIdentifier(name)+" FROM main."+sqlIdentifier(candidate)+" LIMIT 0")) {result.identity=name;break;}
            }
            if(result.identity.isEmpty()) throw VbaRuntimeError(3251,"Candidate form has no supported physical row identity");
        }
        auto plan=controlSourcePlan(db_,candidate);
        if(!plan.makeTable.isEmpty() || !plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive)) throw VbaRuntimeError(3251,"Form RecordSource requires a read-only selection");
        if(recordParameters_ && plan.source!=recordParameters_->source) throw VbaRuntimeError(3420,"Parameterized record source changed");
        if(!recordParameters_ && !plan.parameters.isEmpty()) throw VbaRuntimeError(3061,"New form source requires unsupplied parameters");
        result.sql=plan.source;
        if(filterOn_ && !filter_.trimmed().isEmpty())plan=linaccess::filterAccessQueryPlan(db_,plan,filter_);
        if(orderByOn_ && !orderBy_.trimmed().isEmpty())plan=linaccess::sortAccessQueryPlan(db_,plan,orderBy_,candidate);
        result.columns=linaccess::accessQueryColumns(db_,plan,&result.types);
        if(result.columns.isEmpty() || result.columns.size()>2000) throw VbaRuntimeError(3251,"Candidate form fields unavailable");
        QSet<QString> keys;for(const auto& column:result.columns){if(column.isEmpty() || keys.contains(column.toCaseFolded()))throw VbaRuntimeError(3251,"Ambiguous candidate form fields");keys.insert(column.toCaseFolded());}
        for(const auto& control:layout_.controls) {
            const auto source=control.controlSource.trimmed();if(source.isEmpty() || source.startsWith('='))continue;
            if(columnIndex(source,result.columns)<0)throw VbaRuntimeError(3265,"Direct form bound field unavailable in candidate source");
        }
        QSqlQuery generation(db_);
        if(!generation.exec("PRAGMA main.schema_version") || !generation.next())throw VbaRuntimeError(3146,"Form source schema generation unavailable");
        result.schemaVersion=generation.value(0).toLongLong();generation.finish();
        return result;
    };
    const auto original=layout_.recordSource;const auto project=db_.databaseName();
    const auto before=prepare();QScopedValueRollback<bool> changing(changingRecordSource_,true);
    if(!saveRecord())throw VbaRuntimeError(2501,"RecordSource change cancelled by record validation");
    if(closed_ || openCancelled_ || !db_.isOpen() || db_.databaseName()!=project || layout_.recordSource!=original)throw VbaRuntimeError(3420,"Form source context changed");
    const auto current=prepare();
    if(current.sql!=before.sql || current.identity!=before.identity || current.columns!=before.columns || current.types!=before.types || current.schemaVersion!=before.schemaVersion)throw VbaRuntimeError(3420,"Candidate source changed during record validation");
    const auto oldIndex=currentRecordIndex_;const auto oldId=oldIndex>0 && oldIndex<=rowIds_.size()?rowIds_[oldIndex-1]:QVariant{};
    layout_.recordSource=candidate;currentRecordIndex_=-1;loadRecords();
    if(!dataSourceAvailable_) {
        const auto failure=dataSourceErrorNumber_?dataSourceErrorNumber_:3146;
        layout_.recordSource=original;currentRecordIndex_=-1;loadRecords();
        if(!dataSourceAvailable_ && !original.trimmed().isEmpty())throw VbaRuntimeError(3420,"Candidate source failed and previous source could not be reloaded");
        if(dataSourceAvailable_) {
            const auto restoreIndex=oldIndex==0 && directTable_ && layout_.allowAdditions ? 0 : !oldId.isNull()?rowIds_.indexOf(oldId)+1:qMin(oldIndex,recordSelector_->count()-1);
            if(restoreIndex>=0 && restoreIndex<recordSelector_->count() && (restoreIndex>0 || oldIndex==0)) {
                const QSignalBlocker block(recordSelector_);recordSelector_->setCurrentIndex(restoreIndex);currentRecordIndex_=restoreIndex;loadRecord();
            }
        }
        throw VbaRuntimeError(failure,"Candidate RecordSource failed; previous source restored");
    }
    if(opened_ && initialCurrentDispatched_)(void)formEvent("OnCurrent","Form_Current");
}

void AccessFormPreview::setRecordsetTypeState(int mode) {
    if(linkedSubform_ && mode!=(linkedSubform_->editExisting?0:2))throw linaccess::VbaRuntimeError(3251,"Linked browsing subform cannot change source, edit policy or overlay");
    using linaccess::VbaRuntimeError;
    if(layout_.kind!=linaccess::AccessDocumentKind::Form) throw VbaRuntimeError(438,"RecordsetType requires a form");
    if(mode!=0 && mode!=2) throw VbaRuntimeError(3251,"Only Dynaset and Snapshot transitions are supported");
    if(mode==layout_.recordsetType) return;
    if(changingRecordSource_ || changingOrder_ || changingFilter_ || changingDataEntry_ || recordCommandRunning_ || saving_ || loading_ || navigating_ || closing_ || insertionEventRunning_ || !validatingControl_.isEmpty())
        throw VbaRuntimeError(3251,"Reentrant RecordsetType transition unsupported");
    if(layout_.dataEntry || !subforms_.isEmpty() || layout_.recordSource.trimmed().isEmpty() || !dataSourceAvailable_)
        throw VbaRuntimeError(3251,"RecordsetType transition requires a loaded flat bound form outside DataEntry");
    QScopedValueRollback<bool> changing(changingRecordSource_,true);
    if(!saveRecord()) throw VbaRuntimeError(2501,"RecordsetType change cancelled by record validation");
    if(closed_ || openCancelled_) throw VbaRuntimeError(2450,"Form closed during RecordsetType validation");
    const auto previous=layout_.recordsetType;const auto previousIndex=currentRecordIndex_;
    const auto previousId=previousIndex>0 && previousIndex<=rowIds_.size()?rowIds_[previousIndex-1]:QVariant{};
    layout_.recordsetType=mode;currentRecordIndex_=-1;loadRecords();
    if(!dataSourceAvailable_) {
        const auto failure=dataSourceErrorNumber_?dataSourceErrorNumber_:3146;
        layout_.recordsetType=previous;currentRecordIndex_=-1;loadRecords();
        if(!dataSourceAvailable_) throw VbaRuntimeError(3420,"Previous form recordset could not be reloaded");
        const auto restoreIndex=!previousId.isNull()?rowIds_.indexOf(previousId)+1:qMin(previousIndex,recordSelector_->count()-1);
        if(restoreIndex>0){const QSignalBlocker block(recordSelector_);recordSelector_->setCurrentIndex(restoreIndex);currentRecordIndex_=restoreIndex;loadRecord();}
        throw VbaRuntimeError(failure,"RecordsetType change failed");
    }
    if(opened_ && initialCurrentDispatched_) (void)formEvent("OnCurrent","Form_Current");
}

void AccessFormPreview::setDataEntryState(bool enabled) {
    if(pendingNamedFilter_ && pendingNamedFilter_->fromCaller && enabled!=layout_.dataEntry)
        throw linaccess::VbaRuntimeError(3251,"Conflicting Form_Open DataEntry with caller-named selection");
    if(linkedSubform_ && (enabled))throw linaccess::VbaRuntimeError(3251,"Linked browsing subform cannot change source, edit policy or overlay");
    if(layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"DataEntry requires a form");
    if(recordCommandRunning_ || changingRecordSource_ || changingDataEntry_ || changingFilter_ || changingOrder_)
        throw linaccess::VbaRuntimeError(3251,"Reentrant DataEntry transition unsupported");
    const bool bound=!layout_.recordSource.trimmed().isEmpty();
    if(enabled && layout_.nativeQueryUpdateOnly) {
        if(!layout_.nativeQueryFullWrites||recordParameters_||!queryWritePredicate_.isEmpty())
            throw linaccess::VbaRuntimeError(3251,"Query update form DataEntry requires the original unfiltered source");
        checkPhysicalRecordSource();
    }
    if(enabled && layout_.recordsetType==2) throw linaccess::VbaRuntimeError(3251,"Snapshot does not support DataEntry");
    if(enabled && layout_.allowAdditions && bound && !directTable_) throw linaccess::VbaRuntimeError(3251,"Native DataEntry requires a direct table source");
    if(layout_.dataEntry==enabled && (enabled || (!filterOn_ && !orderByOn_))) return;
    QScopedValueRollback<bool> changing(changingDataEntry_,true);
    if(!saveRecord()) throw linaccess::VbaRuntimeError(2501,"DataEntry save cancelled");
    if(closed_ || openCancelled_) throw linaccess::VbaRuntimeError(2450,"Form closed during DataEntry validation");
    if(enabled&&layout_.nativeQueryUpdateOnly)checkPhysicalRecordSource();
    layout_.dataEntry=enabled; dataEntryRows_.clear();
    dataEntryQuerySql_.clear();dataEntryQueryTable_.clear();dataEntryQuerySchemaVersion_=-1;
    if(!enabled) {
        filterOn_=false; orderByOn_=false;
        if(filterToggle_) { const QSignalBlocker blocked(filterToggle_); filterToggle_->setChecked(false); }
    }
    if(!bound) return;
    if(!enabled && currentRecordIndex_==0) currentRecordIndex_=-1;
    loadRecords(); applyControlStates();
    if(opened_ && initialCurrentDispatched_) (void)formEvent("OnCurrent","Form_Current");
}

void AccessFormPreview::setAdditionPolicy(bool enabled) {
    if(linkedSubform_) {if(enabled!=layout_.allowAdditions)throw linaccess::VbaRuntimeError(3251,"Linked subform insertion policy is set in the design");return;}
    if(layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"AllowAdditions requires a form");
    if(recordCommandRunning_ || changingDataEntry_) throw linaccess::VbaRuntimeError(3251,"Changing addition policy during record command unsupported");
    if(enabled && layout_.nativeQueryUpdateOnly && !layout_.nativeQueryFullWrites && !partialDatasheetQuery_) throw linaccess::VbaRuntimeError(3251,"Limited query update form does not support new records");
    if(layout_.allowAdditions==enabled) return;
    if(layout_.dataEntry && !layout_.recordSource.trimmed().isEmpty()) {
        if(enabled && !directTable_) throw linaccess::VbaRuntimeError(3251,"Native DataEntry requires a direct table source");
        QScopedValueRollback<bool> changing(changingDataEntry_,true);
        if(!saveRecord()) throw linaccess::VbaRuntimeError(2501,"Addition policy save cancelled");
        if(closed_ || openCancelled_) throw linaccess::VbaRuntimeError(2450,"Form closed during addition policy validation");
        layout_.allowAdditions=enabled; dataEntryRows_.clear();
        dataEntryQuerySql_.clear();dataEntryQueryTable_.clear();dataEntryQuerySchemaVersion_=-1;
        if(!enabled && currentRecordIndex_==0) currentRecordIndex_=-1;
        loadRecords(); applyControlStates();
        if(opened_ && initialCurrentDispatched_) (void)formEvent("OnCurrent","Form_Current");
        return;
    }
    if(!enabled && currentRecordIndex_==0 && dirty_ && !saveRecord()) throw linaccess::VbaRuntimeError(2501,"Addition policy save cancelled");
    layout_.allowAdditions=enabled;
    if(auto* model=qobject_cast<QStandardItemModel*>(recordSelector_->model());model && model->item(0)) model->item(0)->setEnabled(enabled && dataSourceAvailable_ && directTable_);
    if(currentRecordIndex_==0) loadRecord();
}

void AccessFormPreview::setOrderState(const QString& orderBy,bool enabled,const std::optional<ReadOnlySortAnchor>& anchor) {
    if(property("la_user_filter_proposal").isValid())throw linaccess::VbaRuntimeError(3251,"Reentrant sort during ApplyFilter is unsupported");
    if(linkedSubform_ && (enabled))throw linaccess::VbaRuntimeError(3251,"Linked browsing subform cannot change source, edit policy or overlay");
    if(enabled && layout_.nativeQueryUpdateOnly && layout_.dataEntry &&
       (!layout_.nativeQueryFullWrites||recordParameters_||!queryWritePredicate_.isEmpty()))
        throw linaccess::VbaRuntimeError(3251,"Query DataEntry sorting requires the complete unfiltered original source");
    if(layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"OrderBy requires a form");
    if(recordCommandRunning_ || (changingRecordSource_ && loading_) || changingOrder_ || changingFilter_) throw linaccess::VbaRuntimeError(3251,"Reentrant record sorting unsupported");
    const bool reload=orderByOn_!=enabled || (enabled && orderBy_!=orderBy);
    if(!reload || (!enabled && layout_.recordSource.trimmed().isEmpty())) { orderBy_=orderBy; orderByOn_=enabled; return; }
    if(layout_.recordSource.trimmed().isEmpty() || !dataSourceAvailable_) throw linaccess::VbaRuntimeError(3251,"Sort source unavailable");
    if(enabled) (void)linaccess::accessOrderByClause(orderBy,dataColumns_,!layout_.nativeQueryUpdateOnly&&!linkedSubform_ ? linaccess::accessDirectOrderQualifier(db_,layout_.recordSource.trimmed(),dataColumns_) : QString{});
    QScopedValueRollback<bool> changing(changingOrder_,true);
    if(!saveRecord()) throw linaccess::VbaRuntimeError(2501,"Sort change cancelled");
    const auto oldOrder=orderBy_; const bool oldEnabled=orderByOn_; const auto oldIndex=currentRecordIndex_;
    const auto oldId=oldIndex>0 && oldIndex<=rowIds_.size() ? rowIds_[oldIndex-1] : QVariant{};
    orderBy_=orderBy; orderByOn_=enabled;
    const bool restored=loadRecords(anchor);
    if(!dataSourceAvailable_||!restored) {
        const auto number=dataSourceErrorNumber_ ? dataSourceErrorNumber_ : !restored?2501:3146;
        orderBy_=oldOrder; orderByOn_=oldEnabled; (void)loadRecords(anchor);
        if(dataSourceAvailable_&&!anchor) {
            const auto index=oldIndex==0 ? 0 : !oldId.isNull() ? rowIds_.indexOf(oldId)+1 : qMin(oldIndex,recordSelector_->count()-1);
            const QSignalBlocker blocked(recordSelector_); recordSelector_->setCurrentIndex(qMax(0,index)); currentRecordIndex_=qMax(0,index); loadRecord();
        }
        throw linaccess::VbaRuntimeError(number,"Sort execution failed");
    }
    if(opened_ && initialCurrentDispatched_) (void)formEvent("OnCurrent","Form_Current");
}

QString AccessFormPreview::checkedDocumentNamedFilterTarget(QString* recordSql) const {
    const auto source=layout_.recordSource.trimmed();
    const bool form=layout_.kind==linaccess::AccessDocumentKind::Form;
    if(form && linkedSubform_)
        throw linaccess::VbaRuntimeError(3251,"Named form filters do not replace linked child membership");
    if(form && layout_.nativeQueryUpdateOnly) {
        // The native query form already retains exact physical fields,
        // source SQL, original predicate/order and writable row identity.
        // Require its full unaliased physical projection, not an arbitrary
        // result, and do not invent caller bindings for parameters.
        const auto proof=linaccess::nativeFormQueryWriteProof(db_,source);
        if(proof.joined || !proof.completeUnaliased || proof.parameterized || recordParameters_)
            throw linaccess::VbaRuntimeError(3251,"Named query form filter requires a complete unparameterized original projection");
        if(layout_.dataEntry && (!layout_.nativeQueryFullWrites || !proof.predicate.isEmpty() ||
           !layout_.allowAdditions || layout_.recordsetType==2 || !linaccess::nativeFormWritableTable(db_,proof.table)))
            throw linaccess::VbaRuntimeError(3251,"Named query DataEntry requires the original unfiltered addable projection");
        if(recordSql)*recordSql=proof.sql;
        return proof.table;
    }
    // Ordinary direct forms and owned reports with complete inline SELECT.
    // Other query-result forms remain read-only without this physical proof.
    if(form && !db_.tables(QSql::Tables).contains(source,Qt::CaseInsensitive))
        throw linaccess::VbaRuntimeError(3251,"Named form opening requires a direct table or proven native query form");
    if(form && layout_.dataEntry &&
       (!layout_.allowAdditions || layout_.recordsetType==2 || !linaccess::nativeFormWritableTable(db_,source)))
        throw linaccess::VbaRuntimeError(3251,"Named DataEntry requires an addable direct physical table");
    QString selection=source;
    if(db_.tables(QSql::Tables).contains(source,Qt::CaseInsensitive)) {
        auto escaped=source;escaped.replace(']',"]]");
        selection="SELECT * FROM ["+escaped+"]";
    } else if(!source.startsWith("SELECT",Qt::CaseInsensitive)) {
        throw linaccess::VbaRuntimeError(3251,"Named report filter requires a direct table or complete inline SELECT");
    }
    QString predicate;QVector<QPair<int,Qt::SortOrder>> order;QVector<linaccess::AccessQueryColumn> projection;
    const auto table=linaccess::editableAccessQueryTable(db_,selection,&predicate,&order,&projection);
    const auto schema=db_.record(table);
    if(!predicate.isEmpty() || !order.isEmpty() || projection.size()!=schema.count())
        throw linaccess::VbaRuntimeError(3251,"Named report filter requires an unfiltered complete source");
    for(int i=0;i<projection.size();++i)
        if(projection[i].column!=i || !projection[i].alias.isEmpty())
            throw linaccess::VbaRuntimeError(3251,"Named report filter requires unaliased physical fields");
    if(recordSql)*recordSql=selection;
    return table;
}

AccessFormPreview::DocumentNamedFilterProof AccessFormPreview::prepareDocumentNamedFilter(const QString& named,const QString& criteria,bool fromCaller) const {
    if((!fromCaller && layout_.kind!=linaccess::AccessDocumentKind::Report) || opened_ || closed_ || recordParameters_)
        throw linaccess::VbaRuntimeError(3251,"Named filter requires an unparameterized opening document");
    QString recordSql;
    const auto target=checkedDocumentNamedFilterTarget(&recordSql);
    const auto source=linaccess::accessQuerySource(db_,named);
    const auto predicate=linaccess::checkedAccessNamedFilter(db_,source,target);
    const auto combined=criteria.isEmpty()?predicate:"("+predicate+") AND ("+criteria+")";
    (void)linaccess::accessWhereClause(combined);
    if(layout_.kind==linaccess::AccessDocumentKind::Form && layout_.dataEntry) {
        const linaccess::NativeFormOptions options{layout_.allowEdits,layout_.allowAdditions,layout_.allowDeletions,true};
        const linaccess::NativeSourceView view{combined,orderBy_,true,orderByOn_};
        if(!linaccess::nativeEntryStartViewProof(db_,layout_.recordSource.trimmed(),options,view,!layout_.nativeQueryUpdateOnly,layout_.nativeQueryFullWrites))
            throw linaccess::VbaRuntimeError(3251,"Named DataEntry start view cannot be verified");
    }
    const auto plan=linaccess::filterAccessQueryPlan(db_,linaccess::compileAccessQuery(recordSql),combined);
    if(linaccess::accessQueryColumns(db_,plan).isEmpty())
        throw linaccess::VbaRuntimeError(3251,"Named report predicate could not be prepared");
    QSqlQuery generation(db_);
    if(!generation.exec("PRAGMA main.schema_version")||!generation.next())
        throw linaccess::VbaRuntimeError(3146,"Named report filter schema unavailable");
    return {layout_.recordSource.trimmed(),recordSql,target,named,source,predicate,combined,generation.value(0).toLongLong(),fromCaller};
}

void AccessFormPreview::verifyPendingNamedFilter() const {
    if(!pendingNamedFilter_)return;
    const auto& proof=*pendingNamedFilter_;
    QSqlQuery generation(db_);
    if(!generation.exec("PRAGMA main.schema_version") || !generation.next())
        throw linaccess::VbaRuntimeError(3146,"Named document filter schema unavailable");
    const auto version=generation.value(0).toLongLong();generation.finish();
    if(layout_.recordSource.trimmed()!=proof.recordSource || filter_!=proof.filter ||
       (proof.fromCaller&&!filterOn_) || version!=proof.schemaVersion)
        throw linaccess::VbaRuntimeError(3420,"Named document filter source changed before opening completed");
    try {
        QString recordSql;
        if(checkedDocumentNamedFilterTarget(&recordSql)!=proof.target || recordSql!=proof.recordSql ||
           linaccess::accessQuerySource(db_,proof.name)!=proof.source ||
           linaccess::checkedAccessNamedFilter(db_,proof.source,proof.target)!=proof.predicate)
            throw linaccess::VbaRuntimeError(3420,"Named document filter query changed before opening completed");
    } catch(const linaccess::VbaRuntimeError&) {
        throw linaccess::VbaRuntimeError(3420,"Named document filter query could not be reconfirmed");
    }
}

void AccessFormPreview::applyUserFilterPolicy() {
    if(!filterEditor_||!filterToggle_)return;
    const bool disabled=linkedSubform_ || (layout_.kind==linaccess::AccessDocumentKind::Form && !layout_.allowFilters);
    // Disabling a focused editor must not commit an unapplied user predicate.
    const QSignalBlocker textBlocked(filterEditor_),toggleBlocked(filterToggle_);
    if(disabled) {filterEditor_->setText(filter_);filterToggle_->setChecked(filterOn_);}
    filterEditor_->setEnabled(!disabled);filterToggle_->setEnabled(!disabled);
    filterEditor_->setToolTip(linkedSubform_ ? "Verknüpftes Unterformular: Hauptdatensatz bestimmt die Auswahl." :
        disabled ? "Filtern ist für dieses Formular deaktiviert." : QString{});
}

void AccessFormPreview::setFilterState(const QString& filter,bool enabled,const std::function<void()>& afterSaveProof,const std::optional<ReadOnlySortAnchor>& anchor) {
    if(property("la_user_filter_proposal").isValid())throw linaccess::VbaRuntimeError(3251,"Reentrant filter application during ApplyFilter is unsupported");
    if(pendingNamedFilter_ && pendingNamedFilter_->fromCaller &&
       (!enabled || filter!=pendingNamedFilter_->filter))
        throw linaccess::VbaRuntimeError(3251,"Conflicting opening filter with caller-named selection");
    if(linkedSubform_ && (enabled))throw linaccess::VbaRuntimeError(3251,"Linked browsing subform cannot change source, edit policy or overlay");
    if(enabled && layout_.nativeQueryUpdateOnly &&
       (!linaccess::nativeFormCompleteProjection(db_,layout_.recordSource.trimmed())||
        (layout_.dataEntry&&(!layout_.nativeQueryFullWrites||recordParameters_||!queryWritePredicate_.isEmpty()))))
        throw linaccess::VbaRuntimeError(3251,"Additional query-form filters require the complete physical projection");
    if (recordCommandRunning_ || (changingRecordSource_ && loading_) || changingOrder_) throw linaccess::VbaRuntimeError(3251,"Filter change during record/sort command unsupported");
    const bool reload=filterOn_!=enabled || (enabled && filter_!=filter);
    if (reload && changingFilter_) throw linaccess::VbaRuntimeError(3251,"Reentrant filter change unsupported");
    if (reload && !enabled && layout_.recordSource.trimmed().isEmpty()) {
        filter_=filter; filterOn_=false;
    } else if (reload && !layout_.recordSource.trimmed().isEmpty() && !opened_ && layout_.kind==linaccess::AccessDocumentKind::Report) {
        filter_=filter; filterOn_=enabled;
    } else if (reload) {
        if (enabled && layout_.recordSource.trimmed().isEmpty()) throw linaccess::VbaRuntimeError(3078,"Filter record source unavailable");
        QScopedValueRollback<bool> changing(changingFilter_,true);
        if (!saveRecord()) throw linaccess::VbaRuntimeError(2501,"Filter change cancelled");
        if(afterSaveProof)afterSaveProof();
        const auto oldFilter=filter_; const bool oldEnabled=filterOn_; const auto oldIndex=currentRecordIndex_;
        const auto oldId=oldIndex>0 && oldIndex<=rowIds_.size() ? rowIds_[oldIndex-1] : QVariant{};
        filter_=filter; filterOn_=enabled; const bool restored=loadRecords(anchor);
        if (!dataSourceAvailable_||!restored) {
            const auto number=dataSourceErrorNumber_ ? dataSourceErrorNumber_ : !restored?2501:3146;
            filter_=oldFilter; filterOn_=oldEnabled; (void)loadRecords(anchor);
            if (dataSourceAvailable_&&!anchor) {
                const auto index=oldIndex==0 ? 0 : !oldId.isNull() ? rowIds_.indexOf(oldId)+1 : qMin(oldIndex,recordSelector_->count()-1);
                const QSignalBlocker blocked(recordSelector_); recordSelector_->setCurrentIndex(qMax(0,index)); currentRecordIndex_=qMax(0,index); loadRecord();
            }
            throw linaccess::VbaRuntimeError(number,"Filter execution failed");
        }
        if (opened_ && initialCurrentDispatched_) (void)formEvent("OnCurrent","Form_Current");
    } else filter_=filter;
    // Explicit replacement of the predicate supersedes the pending saved
    // name. Toggling it off/on without changing the text does not.
    if(pendingNamedFilter_ && filter_!=pendingNamedFilter_->filter)
        pendingNamedFilter_.reset();
    const QSignalBlocker textBlocked(filterEditor_),toggleBlocked(filterToggle_);
    filterEditor_->setText(filter_); filterToggle_->setChecked(filterOn_);
}

void AccessFormPreview::loadBoundControl(const linaccess::AccessVisualControl& control) {
    if (control.controlSource.isEmpty() || (control.type=="ListBox" && control.multiSelect)) return;
    auto* widget=controls_.value(control.name.toCaseFolded()).data();
    if(!widget)return;
    clearDefaultError(widget);
    widget->setProperty("la_grid_numeric_edit",false);
    formattedControlValues_.remove(control.name.toCaseFolded());widget->setProperty("la_format_error",0);
    const int index = columnIndex(control.controlSource,dataColumns_);
    const int row = currentRecordIndex_-1;
    QVariant value;
    if (row >= 0 && row < recordRows_.size() && index >= 0) value = recordRows_[row][index];
    else if(currentRecordIndex_==0 && directTable_ && dataSourceAvailable_ && layout_.allowAdditions && index>=0) value=tableLiteralDefaults_.value(dataColumns_[index].toCaseFolded());
    auto type = index >= 0 ? dataTypes_.value(dataColumns_[index].toCaseFolded()) : QString{};
    if (type.isEmpty() && value.isValid()) {
        const auto id = value.metaType().id();
        if (id == QMetaType::LongLong || id == QMetaType::Int) type = "INTEGER";
        else if (id == QMetaType::Double) type = "REAL";
        else if (id == QMetaType::Bool) type = "BOOLEAN";
        else type = "TEXT";
    }
    widget->setProperty("la_sql_type",type);
    widget->setProperty("la_sql_field",index>=0 ? dataColumns_[index] : QString{});
    setText(widget,linaccess::qtFieldText(value,type),value.isNull()); widget->setProperty("la_null",value.isNull());
    const bool reportCurrency=layout_.kind==linaccess::AccessDocumentKind::Report&&!control.runningSum&&(type=="CURRENCY_TICKS"||type=="CURRENCY_REAL");
    if(control.type=="TextBox" && (!control.format.isEmpty() || reportCurrency || widget->property("la_format_owned_value").toBool() || widget->property("la_short_date_mask").toBool())) displayFormattedControl(widget,control.name,linaccess::qtFieldValue(value,type),linaccess::qtFieldText(value,type));
    widget->setProperty("la_vba_kind",static_cast<int>(linaccess::VbaValue::Kind::Text));
}

void AccessFormPreview::setTextControlSourceState(const QString& name,const QString& requested) {
    using linaccess::VbaRuntimeError;
    if(layout_.kind!=linaccess::AccessDocumentKind::Form)throw VbaRuntimeError(438,"Form ControlSource required");
    auto* widget=qobject_cast<QLineEdit*>(controls_.value(name.toCaseFolded()).data());
    auto definition=std::find_if(layout_.controls.begin(),layout_.controls.end(),[&](const auto& item){return item.name.compare(name,Qt::CaseInsensitive)==0;});
    if(!widget||definition==layout_.controls.end()||definition->type!="TextBox"||definition->optionGroupIndex>=0)
        throw VbaRuntimeError(438,"Native TextBox ControlSource required");
    if(closed_||openCancelled_||!db_.isOpen())throw VbaRuntimeError(3420,"Form source is unavailable");
    if(requested==definition->controlSource)return;
    const auto candidate=requested.trimmed();
    if(candidate.isEmpty()||candidate.size()>32768||!candidate.isValidUtf16()||candidate.contains(QChar::Null))
        throw VbaRuntimeError(3251,"Unbound or invalid ControlSource assignment is not supported");
    const auto old=definition->controlSource.trimmed();
    // This scope changes the binding of one control in a stable existing
    // record. The behavior of discarding/saving a dirty row on rebinding is
    // not inferred; neither linked masters nor new records are substituted.
    if(!directTable_||!dataSourceAvailable_||currentRecordIndex_<=0||currentRecordIndex_>recordRows_.size()
       ||formRecordsetDeletedOrdinal_||formRecordsetEditor_||linkedSubform_||!subforms_.isEmpty()||layout_.dataEntry
       ||dirty_||insertionStarted_||!recordFieldEdits_.isEmpty()||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()
       ||saving_||loading_||navigating_||closing_||recordCommandRunning_||changingRecordSource_||changingControlSource_
       ||!validatingControl_.isEmpty()||!calculatingControls_.isEmpty())
        throw VbaRuntimeError(3251,"Runtime ControlSource requires a stable clean existing record");
    if(!old.isEmpty()&&!old.startsWith('=')&&columnIndex(old,dataColumns_)<0)
        throw VbaRuntimeError(3265,"Previous ControlSource field is unavailable");
    if(!candidate.startsWith('=')&&columnIndex(candidate,dataColumns_)<0)
        throw VbaRuntimeError(3265,"ControlSource field is unavailable");
    if(candidate.startsWith('=')&&candidate.mid(1).trimmed().isEmpty())
        throw VbaRuntimeError(5,"ControlSource expression is empty");
    checkPhysicalRecordSource();
    QScopedValueRollback<bool> changing(changingControlSource_,true);
    const auto canonical=definition->name;
    {
        QScopedValueRollback<bool> loading(loading_,true);
        const QSignalBlocker blocked(widget);
        definition->controlSource=candidate;
        calculatedValues_.remove(canonical.toCaseFolded());
        formattedControlValues_.remove(canonical.toCaseFolded());
        editOriginals_.remove(canonical);
        widget->setProperty("la_calculation_error",0);
        widget->setProperty("la_error_number",0);
        widget->setProperty("la_format_owned_value",!definition->format.isEmpty());
        loadBoundControl(*definition);
        applyControlStates();
    }
    const QPointer<QWidget> guarded(widget);
    refreshCalculatedControls();
    if(guarded&&!closed_&&!openCancelled_)rememberControlEdit(guarded);
}

void AccessFormPreview::loadRecord() {
    if(currentRecordIndex_>=0)formRecordsetDeletedOrdinal_.reset();
    clearRecordSelection(); bufferedTextControls_.clear(); dirtyTextControlEpisodes_.clear(); recordFieldEdits_.clear();
    for(const auto& widget:controls_)if(qobject_cast<QComboBox*>(widget.data()))widget->setProperty("la_not_in_list_attempt",QVariant{});
    if(currentRecordIndex_==0 && directTable_ && dataSourceAvailable_ && layout_.allowAdditions) {
        try {const auto dates=linaccess::nativeTableDateDefaults(db_,physicalFormTable_);for(auto it=dates.cbegin();it!=dates.cend();++it) tableLiteralDefaults_.insert(it.key(),it.value());}
        catch(const linaccess::VbaRuntimeError& error) {dataSourceAvailable_=false;dataSourceErrorNumber_=error.number;tableLiteralDefaults_.clear();if(status_) status_->setText("Tabellenstandardwerte nicht verfügbar ("+QString::number(error.number)+")");}
    }
    QScopedValueRollback<bool> loading(loading_,true);
    for (const auto& control : layout_.controls) loadBoundControl(control);
    for(auto it=reportRunningValues_.cbegin();it!=reportRunningValues_.cend();++it) {
        const int row=currentRecordIndex_-1;
        if(row<0 || row>=it.value().size()) continue;
        auto* widget=controls_.value(it.key()).data();const auto& value=*it.value()[row];
        if(widget) {widget->setProperty("la_calculation_error",0);widget->setProperty("la_error_number",0);widget->setProperty("la_null",value.kind==linaccess::VbaValue::Kind::Null);widget->setProperty("la_vba_kind",static_cast<int>(value.kind));}
        displayFormattedControl(widget,it.key(),value,QString::fromStdString(value.asText()));
    }
    dirty_ = false; insertionStarted_=false; pendingControls_.clear(); editOriginals_.clear();
    initializeControlDefaults(false);
    applyControlStates();
    if(auto* refresh=findChild<QToolButton*>("access-refresh-records"))
        refresh->setEnabled(dataSourceAvailable_&&directTable_&&!layout_.dataEntry&&!linkedSubform_&&subforms_.isEmpty()&&!dataTruncated_&&currentRecordIndex_>0);
    for(auto child:subforms_)if(child && child->linkedSubform_) {
        const auto& link=*child->linkedSubform_;const auto master=linkedMasterTuple(link);
        if(child->linkedValue_!=master) {
            if(child->dirty_||child->formRecordsetEditor_) {child->status_->setText("Hauptdatensatz geändert: Entwurf erhalten; zum ursprünglichen Datensatz zurückkehren oder Änderung rückgängig machen.");continue;}
            // A different master tuple starts a different child rowset.
            // Do not preserve the old new-record slot (notably after a
            // deleted master temporarily leaves the child unlinked).
            child->currentRecordIndex_=-1;
            child->linkedValue_=master;
            if(link.editExisting)for(int i=0;i<link.pairs.size();++i)child->recordParameters_->values[link.pairs[i].parameter]=master?master->at(i):QVariant{};
            child->loadRecords();
            // Exactly one accepted relink decision owns Current dispatch;
            // loadRecords itself is also used for saves and startup.
            if(link.currentEvent && child->dataSourceAvailable_ && child->currentRecordIndex_>0 && child->opened_) {
                if(!child->initialCurrentDispatched_)child->initialCurrent();
                else (void)child->formEvent("OnCurrent","Form_Current");
            }
        }
    }
    refreshCalculatedControls();
    if(linkedSubform_ && linkedSubform_->deleteExisting)if(auto* remove=findChild<QPushButton*>("access-linked-delete-record"))remove->setEnabled(layout_.allowDeletions && dataSourceAvailable_ && directTable_ && currentRecordIndex_>0);
    rememberControlEdit(QApplication::focusWidget());
}

std::optional<QList<QVariant>> AccessFormPreview::linkedMasterTuple(const linaccess::NativeLinkedSubform& link) const {
    if(layout_.recordSource.trimmed()!=link.masterTable)return {};
    if(link.unboundTextMaster) {
        if(link.pairs.size()!=1||link.editExisting||link.addNew||link.deleteExisting)return {};
        const auto key=link.pairs[0].master;int matching=0;for(const auto& item:layout_.controls)if(item.name.compare(key,Qt::CaseInsensitive)==0) {
            if(item.type!="TextBox"||!item.controlSource.trimmed().isEmpty())return {};++matching;
        }
        if(matching!=1||!qobject_cast<QLineEdit*>(controls_.value(key.toCaseFolded()).data()))return {};
        try {
            const auto value=getFieldValue(key.toStdString());if(value.kind!=linaccess::VbaValue::Kind::Text)return {};
            const auto text=linaccess::checkedLinkedMasterValue(QVariant(QString::fromUtf8(value.text)),true);if(text)return QList<QVariant>{*text};
        }catch(const linaccess::VbaRuntimeError&){}
        return {};
    }
    const int row=currentRecordIndex_-1;
    if(dataSourceAvailable_&&row>=0&&row<recordRows_.size()) {
        QList<QVariant> values;for(const auto& pair:link.pairs) {
            const int field=columnIndex(pair.master,dataColumns_);if(field<0)break;
            const auto value=linaccess::checkedLinkedMasterValue(recordRows_[row].value(field),pair.text);if(!value)break;values.append(*value);
        }
        if(values.size()==link.pairs.size())return values;
    }
    return {};
}
bool AccessFormPreview::syncUnboundTextLinkedChildren(const QString& masterName) {
    bool changed=false;for(auto child:subforms_)if(child&&child->linkedSubform_&&child->linkedSubform_->unboundTextMaster&&!child->closed_&&child->linkedSubform_->pairs.size()==1&&child->linkedSubform_->pairs[0].master.compare(masterName,Qt::CaseInsensitive)==0) {
        const auto value=linkedMasterTuple(*child->linkedSubform_);if(value==child->linkedValue_)continue;
        child->currentRecordIndex_=-1;child->linkedValue_=value;child->loadRecords();changed=true;
    }return changed;
}

void AccessFormPreview::markDirty(const QString& name,bool userEdit) {
    if (loading_ || !directTable_ || !dataSourceAvailable_) return;
    auto* editedWidget=controls_.value(name.toCaseFolded()).data();
    if(auto* list=dynamic_cast<AccessListBox*>(editedWidget); list && list->multiSelectMode()) return;
    if (userEdit && editedWidget) editedWidget->setProperty("la_insert_rejected",false);
    const auto reject=[&] {
        loadRecord();
        if (userEdit && editedWidget) editedWidget->setProperty("la_insert_rejected",true);
    };
    if (!name.isEmpty()) {
        int boundColumn = -1;
        auto* sourceWidget = controls_.value(name.toCaseFolded()).data();
        for (const auto& control : layout_.controls)
            if (control.name.compare(name,Qt::CaseInsensitive) == 0)
                boundColumn = columnIndex(control.controlSource,dataColumns_);
        if (boundColumn < 0 || !sourceWidget) return;
        if (!bufferedTextControls_.contains(name)) {
            const auto owned=formattedControlValues_.value(name.toCaseFolded());
            const auto sourceText=owned ? sourceWidget->property("la_format_raw_text").toString() : textOf(sourceWidget);
            std::optional<linaccess::VbaValue> actual;
            try {actual=getFieldValue(name.toStdString());}catch(const linaccess::VbaRuntimeError&) { /* Retain invalid editable text until normal validation. */ }
            QScopedValueRollback<bool> loading(loading_,true);
            for (const auto& control : layout_.controls) {
                if(control.type=="ListBox" && control.multiSelect) continue;
                if (columnIndex(control.controlSource,dataColumns_) != boundColumn) continue;
                auto* target = controls_.value(control.name.toCaseFolded()).data();
                if (!target || target == sourceWidget) continue;
                setText(target,sourceText,sourceWidget->property("la_null").toBool()); target->setProperty("la_null",sourceWidget->property("la_null"));
                if(actual && qobject_cast<QLineEdit*>(target)) displayFormattedControl(target,control.name,*actual,sourceText);
            }
        }
    }
    if (insertionEventRunning_) return;
    if (userEdit && currentRecordIndex_==0 && !insertionStarted_) {
        insertionStarted_=true;
        linaccess::VbaExecutionResult before;
        {
            QScopedValueRollback<bool> inserting(insertionEventRunning_,true);
            before=formEvent("BeforeInsert","Form_BeforeInsert");
        }
        if (before.cancelled || failed(before)) { reject(); return; }
        if (!insertionStarted_) { reject(); return; } // The handler undid the new row.
    }
    if (!dirty_) {
        dirty_ = true;
        const auto event = formEvent("OnDirty","Form_Dirty");
        if (event.cancelled || failed(event)) reject();
        if (!closed_ && !openCancelled_) applyControlStates();
    }
}

bool AccessFormPreview::dispatchBufferedTextDirty(const QString& name,QWidget* widget) {
    // Only an actual buffered control edit can dispatch this event.
    // In particular, assigning the VBA Value property or changing a
    // combo index without a text edit is not this supported pathway.
    if (closed_ || openCancelled_ || !widget || widget->property("la_insert_rejected").toBool()) return false;
    if (layout_.kind!=linaccess::AccessDocumentKind::Form || !directTable_ || !dataSourceAvailable_
        || !bufferedTextControls_.contains(name) || !pendingControls_.contains(name) || dirtyTextControlEpisodes_.contains(name)) return true;
    for (const auto& definition:layout_.controls) {
        if (definition.name!=name || (definition.type!="TextBox" && definition.type!="ComboBox") || columnIndex(definition.controlSource,dataColumns_)<0) continue;
        dirtyTextControlEpisodes_.insert(name);
        const auto binding=definition.onDirty;
        if (binding.trimmed().isEmpty()) return true;
        const auto outcome=runControlBinding(name,"Dirty",binding);
        if (closed_ || openCancelled_) return false;
        if (outcome.cancelled || failed(outcome)) {
            loadRecord(); widget->setProperty("la_insert_rejected",true); return false;
        }
        // An event procedure can undo the control/record itself.
        return pendingControls_.contains(name);
    }
    return true;
}

bool AccessFormPreview::commitControl(const QString& name) {
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    if (!pendingControls_.contains(name)) return true;
    if (!updatingControl_.isEmpty() && updatingControl_.compare(name,Qt::CaseInsensitive)==0) return false;
    for (const auto& control : layout_.controls) {
        if (control.name.compare(name,Qt::CaseInsensitive) != 0) continue;
        QScopedValueRollback<QString> updating(updatingControl_,control.name);
        if(auto* line=qobject_cast<QLineEdit*>(controls_.value(control.name.toCaseFolded()).data())) {
            const auto focusInvalidText=[&]{
                if(property("la_form_datasheet_active").toBool()) {
                    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
                    if(grid&&grid->isVisible()&&grid->currentIndex().isValid()&&grid->model()->headerData(grid->currentIndex().column(),Qt::Horizontal,Qt::UserRole).toString().compare(control.name,Qt::CaseInsensitive)==0) {
                        for(auto* editor:grid->viewport()->findChildren<QLineEdit*>())
                            if(editor->isVisible()&&editor->isEnabled()&&editor->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>()==grid->currentIndex()) {
                                editor->setFocus(Qt::OtherFocusReason);return;
                            }
                        grid->setFocus(Qt::OtherFocusReason);return;
                    }
                }
                line->setFocus();
            };
            const int digits=line->property("la_required_digit_count").toInt();
            const int capacity=line->property("la_digit_mask_capacity").toInt();
            if(digits&&line->property("la_digit_mask_user_edit").toBool()&&!linaccess::nativeRequiredDigitMaskComplete(line->text(),digits,capacity)) {
                if(status_)status_->setText(digits==capacity?QString("Eingabemaske: %1 Ziffern erforderlich.").arg(digits):
                    QString("Eingabemaske: %1 bis %2 Ziffern erforderlich.").arg(digits).arg(capacity));
                focusInvalidText();return false;
            }
            if(bufferedTextControls_.contains(name))try {
                if(const auto typed=manualTypedFormDraft(line,control.inputMask);typed&&line->property("la_sql_type").toString()=="DECIMAL_EXACT") {
                    const int field=columnIndex(control.controlSource,dataColumns_);
                    if(field<0)throw linaccess::VbaRuntimeError(3251,"Decimal field has no physical write context");
                    (void)boundFieldSqlValue(*typed,dataColumns_[field],"DECIMAL_EXACT");
                }
            }catch(const linaccess::VbaRuntimeError& error) {
                if(status_)status_->setText(QString::fromUtf8(error.what()));
                focusInvalidText();return false;
            }
        }
        // Reject unlisted user input before BeforeUpdate/AfterUpdate. Native
        // Qt must never insert arbitrary editor text into the source model.
        if(auto* combo=qobject_cast<QComboBox*>(controls_.value(control.name.toCaseFolded()).data())) {
            try {
                if(linaccess::nativeComboLimitToList(control)&&!combo->property("la_null").toBool()) {
                    if(!combo->property("la_rows_loaded").toBool())requeryControl(control.name.toStdString());
                    const auto draft=combo->currentText();
                    if(combo->currentIndex()<0||draft!=combo->itemText(combo->currentIndex())) {
                        int match=-1,matches=0;
                        for(int row=0;row<combo->count();++row)if(combo->itemText(row).compare(draft,Qt::CaseInsensitive)==0){match=row;++matches;}
                        // Null is valid even if absent from the source; an
                        // actual empty-text item remains distinct from Null.
                        if(matches==0&&draft.isEmpty()) {
                            QScopedValueRollback<bool> loading(loading_,true);QSignalBlocker blocked(combo);
                            combo->setCurrentIndex(-1);combo->clearEditText();combo->setProperty("la_null",true);
                        } else if(matches==1) {
                            QScopedValueRollback<bool> loading(loading_,true);QSignalBlocker blocked(combo);
                            combo->setCurrentIndex(match);combo->setProperty("la_null",combo->currentData().isNull());
                        } else {
                            const auto binding=control.onNotInList.trimmed();
                            const auto attempted=combo->property("la_not_in_list_attempt");
                            if(matches==0 && eventProcedure(binding) &&
                                (!attempted.isValid()||attempted.toString()!=draft)) {
                                // A handler may already have written to its
                                // source. Never replay it automatically just
                                // because focus validation and Save both fire.
                                combo->setProperty("la_not_in_list_attempt",draft);
                                std::vector<linaccess::VbaValue> args{linaccess::VbaValue::string(draft.toUtf8().toStdString()),linaccess::VbaValue::integer(1)};
                                const auto result=executeProcedure(controlEventPrefix(control.name)+"_NotInList",args);
                                eventResults_.insert(("control:"+control.name+":NotInList").toCaseFolded(),result);
                                if(closed_||openCancelled_)return false;
                                if(result.status!=linaccess::VbaExecutionStatus::Completed) {
                                    if(status_)status_->setText("NotInList-Ereignis nicht abgeschlossen: "+QString::fromStdString(result.explanation));
                                    combo->setFocus();return false;
                                }
                                const auto response=linaccess::sqlFieldValue(args[1],"INTEGER").toLongLong();
                                if(!pendingControls_.contains(name))return true; // Handler actually undid the edit.
                                if(response==2) {
                                    // Access re-queries after acDataErrAdded;
                                    // success needs a real unambiguous entry,
                                    // not merely the handler's response flag.
                                    if(combo->currentText()!=draft){if(status_)status_->setText("NotInList hat den Eingabetext geändert. Bitte prüfen.");return false;}
                                    combo->lineEdit()->setModified(true); // retain the original user draft across Requery
                                    requeryControl(control.name.toStdString());
                                    match=-1;matches=0;
                                    for(int row=0;row<combo->count();++row)if(combo->itemText(row).compare(draft,Qt::CaseInsensitive)==0){match=row;++matches;}
                                    if(matches==1&&combo->currentText()==draft) {
                                        QScopedValueRollback<bool> loading(loading_,true);QSignalBlocker blocked(combo);
                                        combo->setCurrentIndex(match);combo->setProperty("la_null",combo->currentData().isNull());
                                    } else {
                                        if(status_)status_->setText("Der hinzugefügte Listeneintrag konnte nicht eindeutig bestätigt werden.");
                                        combo->setFocus();return false;
                                    }
                                } else {
                                    if(status_&&response!=0)status_->setText(response==1 ?
                                        "Wählen Sie einen Wert aus der Liste oder korrigieren Sie den Eintrag." : "Ungültige NotInList-Antwort.");
                                    combo->setFocus();return false;
                                }
                            } else {
                                if(status_ && (!attempted.isValid()||attempted.toString()!=draft))
                                    status_->setText(binding.isEmpty()||matches>1 ?
                                        "Wählen Sie einen eindeutigen Wert aus der Liste oder korrigieren Sie den Eintrag." :
                                        "Wert nicht in Liste. Nur VBA-NotInList-Ereignisprozeduren werden unterstützt.");
                                combo->setFocus();return false;
                            }
                        }
                    }
                }
                combo->setProperty("la_not_in_list_attempt",QVariant{});
            }catch(const std::exception& error){if(status_)status_->setText(QString::fromUtf8(error.what()));combo->setFocus();return false;}
        }
        if (!control.beforeUpdate.trimmed().isEmpty()) {
            QScopedValueRollback<QString> validating(validatingControl_,control.name);
            const auto result = runControlBinding(control.name,"BeforeUpdate",control.beforeUpdate);
            if (result.cancelled || failed(result)) {
                if (auto* widget = controls_.value(control.name.toCaseFolded()).data()) widget->setFocus();
                return false;
            }
        }
        if (!pendingControls_.contains(name)) return true; // Control.Undo inside validation.
        if(bufferedTextControls_.contains(name)) {
            const auto widget=controls_.value(control.name.toCaseFolded());
            try {
                // A BeforeUpdate procedure may have changed Text or undone
                // the draft. Re-read the actual user draft, never replay the
                // earlier candidate, and do not dispatch another Change.
                if(const auto typed=manualTypedFormDraft(widget.data(),control.inputMask)) {
                    const auto type=widget->property("la_sql_type").toString();
                    const int field=columnIndex(control.controlSource,dataColumns_);
                    const auto raw=type=="DECIMAL_EXACT"?
                        boundFieldSqlValue(*typed,dataColumns_.value(field),type):linaccess::sqlFieldValue(*typed,type);
                    const auto rawText=datasheetTypedText(raw,type);
                    const QSignalBlocker blocked(widget.data());QScopedValueRollback<bool> loading(loading_,true);
                    setText(widget.data(),rawText,raw.isNull());
                    widget->setProperty("la_null",raw.isNull());
                    widget->setProperty("la_vba_kind",static_cast<int>(typed->kind));
                    widget->setProperty("la_grid_numeric_edit",false);
                    displayFormattedControl(widget.data(),name,*typed,rawText);
                }
            }catch(const linaccess::VbaRuntimeError& error) {
                if(status_)status_->setText(QString::fromUtf8(error.what()));
                if(widget)widget->setFocus();return false;
            }
        }
        pendingControls_.remove(name); bufferedTextControls_.remove(name); dirtyTextControlEpisodes_.remove(name); editOriginals_.remove(name);
        markDirty(name); (void)syncUnboundTextLinkedChildren(name);refreshCalculatedControls();
        rememberControlEdit(controls_.value(control.name.toCaseFolded()).data());
        if (!control.afterUpdate.trimmed().isEmpty()) {
            const auto result = runControlBinding(control.name,"AfterUpdate",control.afterUpdate);
            if (failed(result)) return false;
        }
        if(!closed_ && !openCancelled_) {const auto widget=controls_.value(control.name.toCaseFolded());if(widget && !widget->hasFocus()) {QScopedValueRollback<QString> release(updatingControl_,QString{});refreshFormattedControl(control.name);}
            // Every successfully validated lookup, including typed text
            // committed on Tab/focus-out while the record is already
            // dirty, must update its projected draft caption.
            if(control.type=="ComboBox"&&property("la_form_datasheet_active").toBool())refreshFormDatasheet();
        }
    }
    return true;
}
bool AccessFormPreview::commitControls() {
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    const auto pending = pendingControls_;
    for (const auto& control : layout_.controls)
        if (pending.contains(control.name) && !commitControl(control.name)) return false;
    return pendingControls_.isEmpty(); // Retain drafts created by a reentrant handler.
}

QString AccessFormPreview::physicalRowIdentity() const {
    const auto source=physicalFormTable_;const auto record=db_.record(source);
    for(const auto* name:{"rowid","_rowid_","oid"}) {
        bool shadowed=false;for(int i=0;i<record.count();++i) shadowed=shadowed || record.fieldName(i).compare(name,Qt::CaseInsensitive)==0;
        if(shadowed) continue;
        QSqlQuery proof(db_);if(proof.prepare("SELECT "+sqlIdentifier(source)+'.'+sqlIdentifier(name)+" FROM main."+sqlIdentifier(source)+" LIMIT 0")) return name;
    }
    throw linaccess::VbaRuntimeError(3251,"Form physical row identity is unavailable");
}
void AccessFormPreview::checkPhysicalRecordSource(bool forceLinkedDaoProof) const {
    if(!db_.isOpen()) throw linaccess::VbaRuntimeError(3420,"Form source connection is closed");
    const auto source=physicalFormTable_;QSqlQuery query(db_);
    if(linkedSubform_ && linkedSubform_->editExisting && (dirty_ || recordCommandRunning_ || forceLinkedDaoProof)) {
        const auto& link=*linkedSubform_;
        const auto verified=linaccess::checkedNativeLinkedSubform(db_,link.masterTable,link.masterField,link.childTable,link.childField,true,link.addNew,link.deleteExisting);
        if(verified.querySource!=link.querySource || verified.pairs!=link.pairs)throw linaccess::VbaRuntimeError(3420,"Linked key definition changed; reopen the parent");
        const AccessFormPreview* parent=nullptr;for(auto* widget=parentWidget();widget;widget=widget->parentWidget())if((parent=dynamic_cast<const AccessFormPreview*>(widget)))break;
        if(!parent || !parent->dataSourceAvailable_ || parent->layout_.recordSource.trimmed()!=link.masterTable || !linkedValue_)throw linaccess::VbaRuntimeError(3420,"Linked master is unavailable");
        if(parent->formRecordsetEditor_||(forceLinkedDaoProof&&(parent->dirty_||parent->insertionStarted_||!parent->pendingControls_.isEmpty()||!parent->bufferedTextControls_.isEmpty()||!parent->recordFieldEdits_.isEmpty())))
            throw linaccess::VbaRuntimeError(2501,"Complete the master form draft before DAO child editing");
        const int row=parent->currentRecordIndex_-1;
        if(row<0 || row>=parent->recordRows_.size())throw linaccess::VbaRuntimeError(3420,"Linked master is not persisted");
        QStringList predicates;for(int i=0;i<link.pairs.size();++i) {
            const auto& pair=link.pairs[i];const int field=columnIndex(pair.master,parent->dataColumns_);if(field<0)throw linaccess::VbaRuntimeError(3420,"Linked master field is unavailable");
            const auto value=linaccess::checkedLinkedMasterValue(parent->recordRows_[row].value(field),pair.text);
            if(!value || *value!=linkedValue_->at(i))throw linaccess::VbaRuntimeError(3420,"Linked master changed");
            predicates.append(sqlIdentifier(pair.master)+" COLLATE BINARY IS ?");
        }
        if(!query.prepare("SELECT 1 FROM main."+sqlIdentifier(link.masterTable)+" WHERE "+predicates.join(" AND ")))throw linaccess::VbaRuntimeError(3146,"Linked master proof unavailable");
        for(const auto& value:*linkedValue_)query.addBindValue(value);if(!query.exec() || !query.next())throw linaccess::VbaRuntimeError(3420,"Linked master no longer exists");query.finish();
    }
    if(layout_.nativeQueryUpdateOnly){
        const auto proof=linaccess::nativeFormQueryWriteProof(db_,layout_.recordSource.trimmed(),recordParameters_?&recordParameters_->values:nullptr);
        if(partialDatasheetQuery_&&!partialDatasheetProjection(db_,proof))
            throw linaccess::VbaRuntimeError(3251,"Partial datasheet query write proof changed");
        if(proof.parameterized && !recordParameters_) throw linaccess::VbaRuntimeError(3061,"Editable query form requires manual parameters");
        if(recordParameters_ && (!proof.parameterized || proof.parameterSource!=recordParameters_->source)) throw linaccess::VbaRuntimeError(3420,"Parameterized record source changed");
        if(proof.table!=source || proof.sql!=queryWriteSql_ || proof.predicate!=queryWritePredicate_ || proof.ordering!=queryWriteOrdering_ || proof.physicalFields!=queryWritePhysicalFields_ || proof.visibleFields!=queryWriteVisibleFields_ || proof.schemaVersion!=queryWriteSchemaVersion_)
            throw linaccess::VbaRuntimeError(3420,"Form query write source changed; requery required");
    }
    if(!query.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE AND type IN ('table','view')")) throw linaccess::VbaRuntimeError(3146,"Form source scope cannot be checked");
    query.addBindValue(source);if(!query.exec()) throw linaccess::VbaRuntimeError(3146,"Form source scope cannot be checked");
    if(query.next()) throw linaccess::VbaRuntimeError(3251,"Form source has a TEMP shadow");query.finish();
    if(!query.prepare("SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE AND type='table'")) throw linaccess::VbaRuntimeError(3146,"Form physical source cannot be checked");
    query.addBindValue(source);if(!query.exec()) throw linaccess::VbaRuntimeError(3146,"Form physical source cannot be checked");
    if(!query.next()) throw linaccess::VbaRuntimeError(3251,"Form physical main source is unavailable");query.finish();
    if(!linaccess::nativeFormWritableTable(db_,source)) throw linaccess::VbaRuntimeError(3251,"Form physical source is read-only");
    if(!recordIdentity_.isEmpty() && physicalRowIdentity()!=recordIdentity_) throw linaccess::VbaRuntimeError(3251,"Form physical row identity changed; requery required");
}
void AccessFormPreview::checkQueryVisibleRow(const QVariant& id) const {
    if(!layout_.nativeQueryUpdateOnly || !filterOn_ || filter_.trimmed().isEmpty())return;
    if(queryWriteVisibleSql_.isEmpty() || queryWriteIdentityAlias_.isEmpty()) throw linaccess::VbaRuntimeError(3420,"Form filter proof unavailable");
    linaccess::SqliteExecutionBudget budget(db_);QSqlQuery check(db_);
    if(!check.prepare("SELECT 1 FROM ("+queryWriteVisibleSql_+") AS __la_checked_query_row WHERE "+sqlIdentifier(queryWriteIdentityAlias_)+"=? LIMIT 1"))
        throw linaccess::VbaRuntimeError(3146,"Current form filter cannot be checked");
    check.addBindValue(id);if(!check.exec()) throw linaccess::VbaRuntimeError(3146,"Current form filter cannot be checked");
    if(!check.next()) throw linaccess::VbaRuntimeError(3021,"Record is no longer in the active form filter");
}
QSet<QString> AccessFormPreview::protectedFormFields() const {
    auto result=linaccess::generatedAccessColumns(db_,physicalFormTable_);
    if(layout_.nativeQueryUpdateOnly && currentRecordIndex_>0) {
        const auto index=db_.primaryIndex(physicalFormTable_);
        if(index.count()==0) throw linaccess::VbaRuntimeError(3251,"Form query primary key unavailable");
        for(int i=0;i<index.count();++i)result.insert(index.fieldName(i).toCaseFolded());
    }
    if(linkedSubform_ && linkedSubform_->editExisting)for(const auto& pair:linkedSubform_->pairs)result.insert(pair.child.toCaseFolded());
    if(layout_.nativeQueryUpdateOnly) {
        QSet<QString> visible;
        for(int i=0;i<queryWritePhysicalFields_.size();++i)
            if(result.contains(queryWritePhysicalFields_[i].toCaseFolded())) visible.insert(queryWriteVisibleFields_[i].toCaseFolded());
        return visible;
    }
    return result;
}
QString AccessFormPreview::physicalFormField(const QString& visible) const {
    if(!layout_.nativeQueryUpdateOnly) return visible;
    for(int i=0;i<queryWriteVisibleFields_.size();++i)
        if(visible.compare(queryWriteVisibleFields_[i],Qt::CaseInsensitive)==0) return queryWritePhysicalFields_[i];
    throw linaccess::VbaRuntimeError(3265,"Form query output field has no physical mapping");
}
QVariant AccessFormPreview::boundFieldSqlValue(const linaccess::VbaValue& value,const QString& field,const QString& type) const {
    if(type.compare("DECIMAL_EXACT",Qt::CaseInsensitive)!=0) return linaccess::sqlFieldValue(value,type);
    if(!directTable_ || columnIndex(field,dataColumns_)<0) throw linaccess::VbaRuntimeError(3251,"Decimal field has no physical write context");
    checkPhysicalRecordSource();
    const auto shapes=linaccess::nativeTableDecimalTypes(db_,physicalFormTable_);
    const auto shape=shapes.constFind(physicalFormField(field).toCaseFolded());
    if(shape==shapes.cend()) throw linaccess::VbaRuntimeError(3251,"Decimal field precision/scale is not proven");
    return linaccess::sqlDecimalFieldValue(value,shape->first,shape->second);
}
bool AccessFormPreview::saveRecord() {
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    if (saving_ || recordCommandRunning_ || insertionEventRunning_) return false;
    if(formRecordsetEditor_){if(status_)status_->setText("DAO-Bearbeitung zuerst mit Update oder CancelUpdate abschließen.");return false;}
    QScopedValueRollback<bool> saving(saving_,true);
    // Child saves have their own checked SQL boundary; do not claim a
    // later failed save rolled them back or silently replay them on retry.
    const QString partialPrefix="Teilweise gespeichert: ";const auto previousStatus=status_?status_->text():QString{};QStringList savedChildren;
    const auto blocked=[&](const QString& where,const QString& detail) {
        if(!status_)return false;
        if(!savedChildren.isEmpty())status_->setText(partialPrefix+savedChildren.join(", ")+". "+where+" Nicht gespeicherte Änderungen bleiben erhalten."+(detail.isEmpty()?QString{}:" "+detail));
        else if(!where.isEmpty() && where.startsWith("Unterformular"))status_->setText(where+(detail.isEmpty()?QString{}:" "+detail));
        return false;
    };
    for(auto it=subforms_.cbegin();it!=subforms_.cend();++it)if(auto child=it.value();child && child->linkedSubform_ && child->linkedSubform_->editExisting) {
        if(child->formRecordsetEditor_)return blocked("Unterformular nicht gespeichert: "+child->formName_+".","DAO-Bearbeitung zuerst mit Update oder CancelUpdate abschließen.");
        const auto before=child->recordWriteSequence_;const bool accepted=!child->recordCommandRunning_ && (!child->dirty_ || child->saveRecord());
        if(child && child->recordWriteSequence_!=before)savedChildren.append(child->formName_);
        if(!accepted)return blocked("Unterformular nicht gespeichert: "+(child?child->formName_:it.key())+".",child && child->status_?child->status_->text():QString{});
    }
    const bool accepted=saveOwnRecord();
    if(!accepted)return blocked("Hauptdatensatz nicht gespeichert.",status_ && status_->text()!=previousStatus?status_->text():QString{});
    if(status_ && status_->text()==previousStatus && previousStatus.startsWith(partialPrefix))status_->setText("Speichern abgeschlossen.");
    return true;
}
bool AccessFormPreview::saveOwnRecord() {
    if(formRecordsetDeletedOrdinal_) return !dirty_;
    if (currentRecordIndex_==0 && !layout_.allowAdditions) return !dirty_;
    if (!commitControls()) return false;
    if (!dirty_) return true;
    // Access 11 DoCmd.Close aborts an incomplete new record when a
    // bound Required field is left Null, unlike the UI or macro action.
    // Scope this to a flat direct physical form with individually proven
    // Required metadata and no record/close lifecycle handlers whose
    // execution order has not yet been established by a Windows oracle.
    if(closing_&&vbaCloseMayAbortBlankDraft_&&!closed_&&!openCancelled_&&currentRecordIndex_==0&&
       directTable_&&dataSourceAvailable_&&!dataTruncated_&&!layout_.nativeQueryUpdateOnly&&!linkedSubform_&&subforms_.isEmpty()&&subformErrors_.isEmpty()) {
        bool eventFree=true;
        for(const auto* event:{"beforeupdate","afterupdate","onundo","onerror","onunload","onclose","ondeactivate"})
            if(!layout_.events.value(event).trimmed().isEmpty())eventFree=false;
        if(eventFree)try {
            checkPhysicalRecordSource();
            QSqlQuery generation(db_);
            if(!generation.exec("PRAGMA main.schema_version")||!generation.next()||generation.value(0).toLongLong()!=loadedPhysicalSchemaVersion_)
                throw linaccess::VbaRuntimeError(3420,"Form schema changed; blank draft cannot be safely classified");
            generation.finish();
            const auto schema=db_.record(physicalFormTable_);QStringList fieldsInSource;
            for(int i=0;i<schema.count();++i)fieldsInSource.append(schema.fieldName(i));
            if(fieldsInSource!=dataColumns_||linaccess::sqliteColumnTypes(db_,physicalFormTable_)!=dataTypes_)
                throw linaccess::VbaRuntimeError(3420,"Form field declarations changed; blank draft cannot be safely classified");
            const auto generated=protectedFormFields();
            auto database=linaccess::makeDaoDatabase(db_);
            auto fields=database->member("TableDefs",{linaccess::VbaValue::string(physicalFormTable_.toStdString())}).object->member("Fields",{}).object;
            for(const auto& control:layout_.controls) {
                if(control.type!="TextBox"||!control.defaultValue.trimmed().isEmpty())continue;
                const auto index=columnIndex(control.controlSource,dataColumns_);if(index<0)continue;
                const auto field=dataColumns_[index],key=field.toCaseFolded();
                if(generated.contains(key)||!tableLiteralDefaults_.value(key).isNull())continue;
                const auto* widget=controls_.value(control.name.toCaseFolded()).data();
                if(!widget||widget->property("la_default_error").toInt()||getFieldValue(control.name.toStdString()).kind!=linaccess::VbaValue::Kind::Null)continue;
                const auto declaration=fields->member("Item",{linaccess::VbaValue::string(field.toStdString())}).object;
                const auto required=declaration->member("Required",{});
                if(required.kind!=linaccess::VbaValue::Kind::Boolean||!required.truthy())continue;
                const auto sourceDefault=declaration->member("DefaultValue",{});
                if(sourceDefault.kind!=linaccess::VbaValue::Kind::Text||!sourceDefault.asText().empty())continue;
                // This was an unsaved new row. Do not retry an INSERT, touch
                // persisted rows or discard a conflicting existing-record
                // draft. The target has no close/undo handlers to observe
                // the discarded control state.
                dirty_=false;insertionStarted_=false;
                pendingControls_.clear();bufferedTextControls_.clear();dirtyTextControlEpisodes_.clear();editOriginals_.clear();recordFieldEdits_.clear();
                if(status_)status_->setText("Unvollständiger neuer Datensatz durch DoCmd.Close verworfen.");
                return true;
            }
        } catch(const std::exception&) {
            // An unproven field/source must take the ordinary protected
            // validation path; do not infer a Required failure.
        }
    }
    if(layout_.dataEntry && layout_.allowAdditions && currentRecordIndex_==0 && dataEntryRows_.size()>=10000) {
        status_->setText("Die native Eingabesitzung ist auf 10000 Datensätze begrenzt."); return false;
    }
    const auto table = physicalFormTable_;
    if (!dataSourceAvailable_ || !directTable_) return false;
    const auto savedQuerySql=queryWriteSql_;const auto savedQueryGeneration=queryWriteSchemaVersion_;
    const auto observedIndex=currentRecordIndex_;
    if(observedIndex>0 && (observedIndex>rowIds_.size() || observedIndex>recordRows_.size())) {
        status_->setText("Der Datensatz ist nicht mehr verfügbar. Entwurf bleibt ungespeichert.");return false;
    }
    const auto observedFields=dataColumns_;
    const auto observedIdentity=recordIdentity_;
    const auto observedProjection=queryWritePhysicalFields_;
    const auto observedId=observedIndex>0 ? rowIds_.value(observedIndex-1) : QVariant{};
    const auto observedRow=observedIndex>0 ? recordRows_.value(observedIndex-1) : QVariantList{};
    const auto before = formEvent("BeforeUpdate","Form_BeforeUpdate");
    if (before.cancelled || failed(before)) return false;
    // Access permits Me.Undo in BeforeUpdate. A cleared draft must not
    // proceed to UPDATE or insert an untouched defaulted new record.
    if(!dirty_)return true;
    if(currentRecordIndex_!=observedIndex || physicalFormTable_!=table || recordIdentity_!=observedIdentity ||
       dataColumns_!=observedFields || queryWritePhysicalFields_!=observedProjection || queryWriteSql_!=savedQuerySql ||
       queryWriteSchemaVersion_!=savedQueryGeneration || (observedIndex>0 && rowIds_.value(observedIndex-1)!=observedId)) {
        status_->setText("Datensatzquelle wurde während der Prüfung geändert. Entwurf bleibt ungespeichert.");return false;
    }
    try {checkPhysicalRecordSource();} catch(const std::exception& error) {status_->setText(QString::fromUtf8(error.what()));return false;}
    const bool userInsertion=currentRecordIndex_==0 && insertionStarted_;
    QSet<QString> generated;
    try { generated=protectedFormFields(); }
    catch (const std::exception& error) { status_->setText(QString::fromUtf8(error.what())); return false; }
    QStringList columns,placeholders;
    QVariantList values;
    for (const auto& control : layout_.controls) {
        const int fieldIndex = columnIndex(control.controlSource,dataColumns_);
        if(control.type=="ListBox" && control.multiSelect) continue;
        auto* widget = controls_.value(control.name.toCaseFolded()).data();
        if (!widget || fieldIndex < 0) continue;
        const auto column = sqlIdentifier(physicalFormField(dataColumns_[fieldIndex]));
        if (columns.contains(column)) continue;
        if(linkedSubform_ && currentRecordIndex_==0 && std::any_of(linkedSubform_->pairs.cbegin(),linkedSubform_->pairs.cend(),[&](const auto& pair){return physicalFormField(dataColumns_[fieldIndex]).compare(pair.child,Qt::CaseInsensitive)==0;}))continue;
        try {
            const auto value=getFieldValue(control.name.toUtf8().toStdString());
            if(layout_.nativeQueryUpdateOnly && currentRecordIndex_>0) {
                if(currentRecordIndex_>recordRows_.size()) {status_->setText("Der Datensatz ist nicht mehr verfügbar.");return false;}
                const auto type=widget->property("la_sql_type").toString();
                const auto field=dataColumns_[fieldIndex];
                const auto converted=boundFieldSqlValue(value,field,type);
                const auto old=boundFieldSqlValue(linaccess::qtFieldValue(recordRows_[currentRecordIndex_-1][fieldIndex],type),field,type);
                // Only write a genuinely changed bound value. A Boolean
                // stored as 1, for example, displays as True (-1) without
                // authorizing an unrelated rewrite to its raw storage.
                if(converted==old || (converted.isNull() && old.isNull()))continue;
                if(generated.contains(field.toCaseFolded())) {status_->setText("AutoWert/Schlüsselfeld ist schreibgeschützt.");return false;}
                columns<<column;placeholders<<"?";values<<converted;continue;
            }
            if(generated.contains(dataColumns_[fieldIndex].toCaseFolded())) {
                if(currentRecordIndex_>0) {
                    if(currentRecordIndex_>recordRows_.size()) {status_->setText("Der Datensatz ist nicht mehr verfügbar.");return false;}
                    const auto converted=boundFieldSqlValue(value,dataColumns_[fieldIndex],widget->property("la_sql_type").toString());
                    if(converted!=recordRows_[currentRecordIndex_-1][fieldIndex]) {status_->setText("AutoWert-Feld ist schreibgeschützt.");return false;}
                    continue;
                }
                if(value.kind==linaccess::VbaValue::Kind::Null) continue;
            }
            columns << column; placeholders << "?";
            values << boundFieldSqlValue(value,dataColumns_[fieldIndex],widget->property("la_sql_type").toString());
        } catch (const std::exception& error) { status_->setText(QString::fromUtf8(error.what())); return false; }
    }
    for(auto it=recordFieldEdits_.cbegin();it!=recordFieldEdits_.cend();++it) {
        const int index=columnIndex(it.key(),dataColumns_);if(index<0 || generated.contains(it.key())) {status_->setText("Geändertes Datensatzfeld ist nicht verfügbar oder schreibgeschützt.");return false;}
        const auto column=sqlIdentifier(physicalFormField(dataColumns_[index]));if(columns.contains(column)) {status_->setText("Mehrdeutige Datensatzfeldänderung.");return false;}
        columns.append(column);placeholders.append("?");values.append(it.value());
    }
    if(linkedSubform_ && currentRecordIndex_==0) {
        if(!linkedSubform_->addNew || !linkedValue_)return false;
        for(int i=0;i<linkedSubform_->pairs.size();++i) {const auto column=sqlIdentifier(linkedSubform_->pairs[i].child);if(columns.contains(column))return false;
            columns.append(column);placeholders.append("?");values.append(linkedValue_->at(i));}
    }
    if(currentRecordIndex_==0) for(auto it=tableLiteralDefaults_.cbegin();it!=tableLiteralDefaults_.cend();++it) if(dataTypes_.value(it.key()).contains("DATE",Qt::CaseInsensitive)) {
        const int index=columnIndex(it.key(),dataColumns_);if(index<0) continue;const auto column=sqlIdentifier(dataColumns_[index]);if(columns.contains(column)) continue;columns.append(column);placeholders.append("?");values.append(it.value());
    }
    if(columns.empty() && currentRecordIndex_>0) {
        if(layout_.nativeQueryUpdateOnly){loadRecord();return true;}
        return false;
    }
    linaccess::AccessCounterSqlScope counterScope(db_);
    static quint64 querySaveSequence=0;
    const auto point="linaccess_query_form_"+QString::number(++querySaveSequence);
    QSqlQuery queryGuard(db_);bool querySaveActive=false;
    const auto rollbackQuerySave=qScopeGuard([&]{
        if(querySaveActive) {
            if(!queryGuard.exec("ROLLBACK TO "+point) || !queryGuard.exec("RELEASE "+point)) {
                dataSourceAvailable_=false;directTable_=false;applyControlStates();
                if(auto* save=findChild<QPushButton*>("access-save-record"))save->setEnabled(false);
                status_->setText("Abfrageformular-Transaktion unsicher. Projekt neu öffnen.");
            }
        }
    });
    if(layout_.nativeQueryUpdateOnly) {
        if(!queryGuard.exec("SAVEPOINT "+point)){status_->setText("Abfrageformular-Transaktion nicht verfügbar.");return false;}
        querySaveActive=true;
    }
    try {checkPhysicalRecordSource();} catch(const std::exception& error) {status_->setText(QString::fromUtf8(error.what()));return false;}
    QSqlQuery query(db_);
    const int row = currentRecordIndex_-1;
    const bool updating=row>=0 && row<recordRows_.size();
    if(!updating&&(partialDatasheetQuery_||(layout_.nativeAuthoredDatasheet&&layout_.nativeQueryFullWrites&&(layout_.defaultView==2||openingFormView_==2)))) {
        // Count in the checked source transaction before allocating a
        // new identity. The post-write proof remains for changed sources.
        QSqlQuery capacity(db_);
        if(!capacity.exec("SELECT count(*) FROM (SELECT 1 FROM main."+sqlIdentifier(table)+" LIMIT 10000)")||!capacity.next()) {
            status_->setText("Abfrageformular: Datensatzanzahl konnte nicht geprüft werden.");return false;
        }
        const auto count=capacity.value(0).toLongLong();capacity.finish();
        if(count>=10000) {status_->setText("Abfrageformular: Die native Bearbeitung ist auf 10000 Datensätze begrenzt.");return false;}
    }
    const auto previousId=updating ? rowIds_[row] : QVariant{};
    QVariant savedId;
    if (updating) {
        savedId = rowIds_[row];
        try {checkQueryVisibleRow(savedId);} catch(const std::exception& error) {status_->setText(QString::fromUtf8(error.what()));return false;}
        QStringList assignments;
        for (const auto& column : columns) assignments << column + "=?";
        auto criteria=sqlIdentifier(recordIdentity_)+"=?";
        values << savedId;
        if(layout_.nativeQueryUpdateOnly && !queryWritePredicate_.isEmpty())criteria+=" AND ("+queryWritePredicate_+")";
        // A direct table form also must not replace a record changed by
        // another connection while the user's draft was open. Compare all
        // observed raw physical fields in the same mutation statement.
        try {
            QStringList fields;for(const auto& field:dataColumns_)fields.append(sqlIdentifier(physicalFormField(field)));
            criteria+=linaccess::observedRecordPredicate(fields,observedRow,values);
        } catch(const std::exception& error){status_->setText(QString::fromUtf8(error.what()));return false;}
        if(!query.prepare("UPDATE main."+sqlIdentifier(table)+" SET "+assignments.join(',')+" WHERE "+criteria+" RETURNING "+sqlIdentifier(recordIdentity_))) {
            status_->setText("SQL: "+query.lastError().text());return false;
        }
    } else if(layout_.nativeQueryUpdateOnly && !layout_.nativeQueryFullWrites && !partialDatasheetQuery_ && !(linkedSubform_ && linkedSubform_->addNew && linkedValue_)) {status_->setText("Gefiltertes Abfrageformular unterstützt keine neuen Datensätze.");return false;}
    else if (columns.empty()) query.prepare("INSERT INTO main."+sqlIdentifier(table)+" DEFAULT VALUES RETURNING "+sqlIdentifier(recordIdentity_));
    else query.prepare("INSERT INTO main." + sqlIdentifier(table) + " (" + columns.join(',') + ") VALUES (" + placeholders.join(',') + ") RETURNING "+sqlIdentifier(recordIdentity_));
    for (const auto& value : values) query.addBindValue(value);
    if (!query.exec()) {
        const auto failure=query.lastError();query.finish();
        const auto message=failure.databaseText();bool numeric=false;const auto code=failure.nativeErrorCode().toInt(&numeric);
        // Access 11 Form_Error receives proven Jet data errors, not
        // arbitrary VBA exceptions or failed navigation. Restrict this
        // first adapter to actual direct-table SaveRecord constraints.
        int dataErr=0;
        if(numeric&&(code&255)==19) {
            if(message.startsWith("UNIQUE constraint failed:",Qt::CaseInsensitive)||message.startsWith("PRIMARY KEY constraint failed:",Qt::CaseInsensitive))dataErr=3022;
            else if(message.startsWith("NOT NULL constraint failed:",Qt::CaseInsensitive))dataErr=3314;
        }
        const auto binding=layout_.events.value("onerror");
        if(dataErr&&!closing_&&opened_&&!isHidden()&&activeDocument()==this&&!layout_.nativeQueryUpdateOnly&&!linkedSubform_&&subforms_.isEmpty()&&!binding.trimmed().isEmpty()) {
            QPointer<AccessFormPreview> alive(this);
            // The SQL statement failed. Handler diagnostics must not turn
            // it into a successful write or reenter the pending draft.
            QScopedValueRollback<bool> eventGuard(recordCommandRunning_,true),errorDispatch(formDataErrorDispatch_,true);
            std::vector<linaccess::VbaValue> args{linaccess::VbaValue::integer(static_cast<std::int16_t>(dataErr)),linaccess::VbaValue::integer(1)};
            // Named macros/expressions use the normal noncancellable event
            // binding; they do not have a mutable Response argument.
            auto event=eventProcedure(binding)?executeProcedure("Form_Error",args):runBoundEvent(binding,"Form_Error");
            if(!alive)return false;
            const auto response=args[1];
            if(event.status==linaccess::VbaExecutionStatus::Completed) {
                if(response.kind!=linaccess::VbaValue::Kind::Number||(response.asNumber()!=0&&response.asNumber()!=1)) {
                    event.status=linaccess::VbaExecutionStatus::Error;event.errorNumber=5;event.explanation="Form_Error Response requires acDataErrContinue or acDataErrDisplay";
                }
            }
            eventResults_.insert("onerror",event);
            if(failed(event))status_->setText("Form_Error fehlgeschlagen ("+QString::number(event.errorNumber)+"). Datensatz wurde nicht gespeichert.");
            else if(event.status==linaccess::VbaExecutionStatus::Completed&&response.asNumber()==0)status_->setText("Datensatz wurde nicht gespeichert."); // Suppress default SQL detail, not the failed write.
            else status_->setText("SQL: "+failure.text());
            return false;
        }
        status_->setText("SQL: " + failure.text()); return false;
    }
    if(!query.next()) {
        status_->setText(updating && !query.lastError().isValid()
            ? "Datensatz wurde inzwischen geändert oder gelöscht. Entwurf bleibt ungespeichert. Änderungen verwerfen und Datensätze neu abfragen."
            : "Der Datensatz wurde nicht gespeichert; die Zeile ist nicht verfügbar.");
        return false;
    }
    savedId=query.value(0);
    if(savedId.isNull() || query.next() || query.lastError().isValid()) { status_->setText("Die gespeicherte Datensatzidentität ist nicht verfügbar."); return false; }
    query.finish();
    if(querySaveActive) {
        try {checkPhysicalRecordSource();}
        catch(const std::exception& error) {status_->setText(QString::fromUtf8(error.what()));return false;}
        QSqlQuery rowProof(db_);
        const auto membership=linkedSubform_?" AND ("+queryWritePredicate_+")":QString{};
        if(!rowProof.prepare("SELECT 1 FROM main."+sqlIdentifier(table)+" WHERE "+sqlIdentifier(recordIdentity_)+"=?"+membership)) return false;
        rowProof.addBindValue(savedId);
        if(!rowProof.exec() || !rowProof.next()) {status_->setText("Gespeicherte Quellenidentität nicht mehr vorhanden.");return false;}
        rowProof.finish();
        if(!queryGuard.exec("RELEASE "+point)){status_->setText("Abfrageformular konnte nicht sicher gespeichert werden.");return false;}
        querySaveActive=false;
    }
    try {counterScope.complete(true);} catch(const std::exception& error) {status_->setText(QString::fromUtf8(error.what()));return false;}
    ++recordWriteSequence_;
    QVariantMap oldRecord;
    for (int column=0;column<dataColumns_.size();++column)
        oldRecord.insert(dataColumns_[column].toCaseFolded(),row>=0 && row<recordRows_.size() ? recordRows_[row][column] : QVariant{});
    if(layout_.dataEntry) {
        if(!updating && layout_.allowAdditions) dataEntryRows_.insert(savedId.toLongLong());
        else if(updating && previousId!=savedId && dataEntryRows_.remove(previousId.toLongLong())) dataEntryRows_.insert(savedId.toLongLong());
    }
    dirty_ = false;
    const auto snapshot=recordsetSnapshot_;
    QMap<qlonglong,qlonglong> identityChanges;
    if(updating && previousId!=savedId) {
        identityChanges.insert(previousId.toLongLong(),savedId.toLongLong());
        rowIds_[row]=savedId;
    }
    loadRecords();
    if(layout_.nativeQueryUpdateOnly && (!dataSourceAvailable_ || physicalFormTable_!=table || queryWriteSql_!=savedQuerySql || queryWriteSchemaVersion_!=savedQueryGeneration)) {
        dataSourceAvailable_=false;directTable_=false;applyControlStates();
        if(auto* save=findChild<QPushButton*>("access-save-record"))save->setEnabled(false);
        status_->setText("Datensatz gespeichert. Abfragequelle danach geändert; bitte neu öffnen.");
        return true;
    }
    if (snapshot && directTable_ && dataSourceAvailable_ && !dataTruncated_) {
        linaccess::refreshDaoSnapshot(snapshot,dataColumns_,dataTypes_,recordRows_,rowIds_,identityChanges);
        recordsetSnapshot_=snapshot;
    }
    const int found = rowIds_.indexOf(savedId)+1;
    const int index=layout_.nativeQueryUpdateOnly && found==0 ? (recordRows_.isEmpty()?0:qMin(row+1,static_cast<int>(recordRows_.size()))) : found;
    recordSelector_->blockSignals(true); recordSelector_->setCurrentIndex(index); recordSelector_->blockSignals(false);
    currentRecordIndex_ = index; loadRecord();
    {
        const auto previous=property("la_after_update_old_values");
        setProperty("la_after_update_old_values",oldRecord);
        const auto restore=qScopeGuard([&] { setProperty("la_after_update_old_values",previous); });
        (void)formEvent("AfterUpdate","Form_AfterUpdate");
    }
    if (userInsertion) (void)formEvent("AfterInsert","Form_AfterInsert");
    return true;
}

void AccessFormPreview::selectRecord(int target) { selectRecordImpl(target,nullptr); }

void AccessFormPreview::selectStoredBookmark(const linaccess::VbaValue& bookmark) {
    using linaccess::VbaRuntimeError;
    if(closed_ || closing_ || openCancelled_)throw VbaRuntimeError(2450,"Form is closed or unavailable");
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    const QPointer<AccessFormPreview> guard=this;
    const auto target=linaccess::daoBookmarkPosition(recordsetSnapshot(),bookmark)+1;
    selectRecordImpl(static_cast<int>(target),&bookmark);
    if(!guard || closed_ || closing_ || openCancelled_ || currentRecordIndex_<1)
        throw VbaRuntimeError(2501,"Bookmark navigation cancelled");
    if(linaccess::daoBookmarkAt(recordsetSnapshot(),currentRecordIndex_-1).bytes!=bookmark.bytes)
        throw VbaRuntimeError(2501,"Bookmark navigation changed during form events");
}

void AccessFormPreview::selectRecordImpl(int target,const linaccess::VbaValue* bookmark) {
    if (recordCommandRunning_ || (target==0 && (!layout_.allowAdditions || (layout_.kind==linaccess::AccessDocumentKind::Form && !layout_.recordSource.trimmed().isEmpty() && !directTable_)))) {
        const QSignalBlocker blocked(recordSelector_); recordSelector_->setCurrentIndex(currentRecordIndex_);
        if(bookmark)throw linaccess::VbaRuntimeError(2501,"Bookmark navigation unavailable");
        return;
    }
    if (target == currentRecordIndex_) return;
    if (navigating_ || loading_) {
        if(bookmark)throw linaccess::VbaRuntimeError(2501,"Reentrant bookmark navigation cancelled");
        return;
    }
    {
        QScopedValueRollback<bool> navigating(navigating_,true);
        const bool newRecord = target == 0;
        const auto id = target > 0 && target <= rowIds_.size() ? rowIds_[target-1] : QVariant{};
        if (!saveRecord()) {
            recordSelector_->blockSignals(true); recordSelector_->setCurrentIndex(currentRecordIndex_); recordSelector_->blockSignals(false);
            if(bookmark)throw linaccess::VbaRuntimeError(2501,"Bookmark navigation save cancelled");
            return;
        }
        if(bookmark && (closed_ || closing_ || openCancelled_ || !dataSourceAvailable_))
            throw linaccess::VbaRuntimeError(2501,"Bookmark target became unavailable during save");
        // Resolve the original token again after a save. A changed filter,
        // source, or ordered row must not substitute a different row or the
        // new-record slot for a bookmark the caller actually supplied.
        const int destination = bookmark ? static_cast<int>(linaccess::daoBookmarkPosition(recordsetSnapshot(),*bookmark)+1)
            : newRecord ? 0 : !id.isNull() ? rowIds_.indexOf(id)+1 : qMin(target,recordSelector_->count()-1);
        recordSelector_->blockSignals(true); recordSelector_->setCurrentIndex(destination); recordSelector_->blockSignals(false);
        currentRecordIndex_ = destination;formRecordsetNoMatch_.reset();loadRecord();
    }
    if (opened_ && initialCurrentDispatched_) (void)formEvent("OnCurrent","Form_Current");
    // Record navigation is an observable change in an embedded form. Requery
    // also notifies ancestors when its displayed record snapshot changes.
    for (auto* ancestor=parentWidget();ancestor;ancestor=ancestor->parentWidget())
        if (auto* parent=dynamic_cast<AccessFormPreview*>(ancestor);parent && parent->initialized_ && !parent->loading_) parent->refreshCalculatedControls();
}

bool AccessFormPreview::closeDocuments(const QVector<AccessFormPreview*>& roots,AccessFormPreview* closingRoot) {
    QVector<QPointer<AccessFormPreview>> documents;
    const std::function<void(AccessFormPreview*)> collect=[&](AccessFormPreview* document) {
        if (!document || document->closed_ || document->openCancelled_ || documents.contains(document)) return;
        documents.append(document);
        for (const auto& child : document->subforms_) if (child) collect(child);
    };
    for (auto* root : roots) collect(root);
    for (const auto& document : documents) if (document->closing_||!document->rowSourceCallbackBusy_.isEmpty()) return false;
    for (const auto& document : documents) document->closing_=true;
    const auto reset=qScopeGuard([&] { for (const auto& document : documents) if (document) document->closing_=false; });
    for (const auto& document : documents) if(document)document->setProperty("la_native_layout_close_error",QVariant{});
    for (const auto& document : documents) if (!document || !document->saveRecord()) return false;
    // Record commits above are independent of the object save decision.
    // Collect layout choices before unloading; a declined layout save
    // cannot roll back a record that was already committed.
    struct LayoutSave { QPointer<AccessFormPreview> document;linaccess::NativeDocumentRevision revision;QJsonObject proposal; };
    QVector<LayoutSave> layoutSaves;
    const auto layoutError=[](AccessFormPreview* document,const linaccess::VbaRuntimeError& failure) {
        if(document) {
            document->setProperty("la_native_layout_close_error",failure.number);
            if(document->status_)document->status_->setText(QString::fromUtf8(failure.what())+" ("+QString::number(failure.number)+")");
        }
    };
    for(const auto& document:documents) {
        if(!document)return false;
        const auto prior=document->property("la_native_layout_revision");
        if(!prior.isValid())continue;
        // A form without layout changes never acquires an extra close prompt.
        const auto baseline=document->property("la_native_layout_baseline").toByteArray();
        const auto savedMode=document->property("la_native_layout_save_mode").toInt(); // Prompt=0, Yes=1, No=2
        if(savedMode==2)continue;
        try {
            auto definition=QJsonDocument::fromJson(prior.toString().toUtf8()).object();
            const auto proposed=nativeFormLayoutSnapshot(document->layout_,definition,false);
            if(QJsonDocument(proposed).toJson(QJsonDocument::Compact)==baseline)continue;
            if(savedMode==0) {
                QMessageBox prompt(QMessageBox::Question,"Formularlayout speichern",
                    "Änderungen an der Datenblattansicht von "+document->documentName()+" speichern?",
                    QMessageBox::Yes|QMessageBox::No|QMessageBox::Cancel,document);
                prompt.setObjectName("native-form-layout-save-prompt");prompt.setDefaultButton(QMessageBox::Yes);
                const auto answer=prompt.exec();
                if(!document||(answer!=QMessageBox::Yes&&answer!=QMessageBox::No))return false;
                if(answer==QMessageBox::No)continue;
            }
            if(!document->db_.isOpen()||document->db_.databaseName()!=document->property("la_native_layout_db").toString()||
               document->layout_.recordSource!=definition.value("table").toString()||!document->layout_.events.isEmpty())
                throw linaccess::VbaRuntimeError(3420,"Formularquelle oder Entwurfszustand wurde geändert.");
            (void)nativeFormLayoutSnapshot(document->layout_,definition);
            definition.insert("datasheet_layout",proposed);
            (void)linaccess::nativeStoredForm(document->formName_,definition,document->db_);
            layoutSaves.append(LayoutSave{document,{"form",document->formName_,prior.toString()},definition});
        }catch(const linaccess::VbaRuntimeError& failure){layoutError(document,failure);return false;}
        catch(const std::exception& failure){layoutError(document,linaccess::VbaRuntimeError(3251,failure.what()));return false;}
    }
    for (const auto& document : documents) {
        if (!document) return false;
        const auto unload=document->formEvent("OnUnload","Form_Unload");
        if (unload.cancelled || failed(unload)) return false;
    }
    for(const auto& request:layoutSaves) {
        if(!request.document)return false;
        auto& document=*request.document;
        try {
            document.commitOwnedFormDatasheetLayout(request.revision.definition,request.proposal);
        }catch(const linaccess::VbaRuntimeError& failure){layoutError(&document,failure);return false;}
        catch(const std::exception& failure){layoutError(&document,linaccess::VbaRuntimeError(3251,failure.what()));return false;}
    }
    if (activeDocument() && documents.contains(activeDocument())) {
        const auto active=activeDocument(); activeDocument().clear();
        (void)active->formEvent("OnDeactivate","Form_Deactivate");
    }
    for (auto it=documents.crbegin();it!=documents.crend();++it) if (*it) {
        (void)(*it)->formEvent("OnClose","Form_Close");
        if (!*it) continue;
        (*it)->endRowSourceCallbacks();
        (*it)->closed_=true;
        if ((*it)->formTimer_) (*it)->formTimer_->stop();
        if (*it!=closingRoot && (*it)->isWindow()) (*it)->QDialog::reject();
    }
    return true;
}
void AccessFormPreview::setDocumentVisible(bool visible) {
    using linaccess::VbaRuntimeError;
    ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    if(closed_ || openCancelled_) throw VbaRuntimeError(2450,"Form is closed");
    const bool report=layout_.kind==linaccess::AccessDocumentKind::Report;
    const bool firstShow=!hasActivated_ && isHidden() && visible;
    if(!opened_ || (!hasActivated_ && !firstShow) || (!report && !initialCurrentDispatched_) || !isWindow() || closing_ || recordCommandRunning_ || saving_ || navigating_ || loading_ || visibilityChanging_)
        throw VbaRuntimeError(3251,"Changing document visibility during this lifecycle phase is not implemented");
    if(visible==!isHidden()) return;
    auto* modal=QApplication::activeModalWidget();
    if((isModal() && !nativeDialog_) || (modal && modal!=this)) throw VbaRuntimeError(3251,"Modal form visibility change is not implemented for this context");
    if(!visible && (dirty_ || !pendingControls_.isEmpty() || !bufferedTextControls_.isEmpty()))
        throw VbaRuntimeError(3251,"Hiding a form with pending edits is not implemented");
    QScopedValueRollback<bool> changing(visibilityChanging_,true);
    QDialog::setVisible(visible);
    if(firstShow) { activateWindow(); activateDocument(); }
}
bool AccessFormPreview::prepareClose() {
    if (closed_ || openCancelled_) return true;
    return closeDocuments({this},this);
}
bool AccessFormPreview::projectIsClosing(const QSqlDatabase& database) {return closingProjects().contains(projectKey(database));}
bool AccessFormPreview::closeProjectDocuments(const QSqlDatabase& db) {
    const auto key=projectKey(db);
    if (closingProjects().contains(key)) return false;
    closingProjects().insert(key);
    const auto reset=qScopeGuard([&] { closingProjects().remove(key); });
    return closeWithProjectPreflight(db.connectionName(),[&] {
        QVector<AccessFormPreview*> roots;
        for (auto* widget : QApplication::topLevelWidgets())
            if (auto* document=dynamic_cast<AccessFormPreview*>(widget); document && projectKey(document->db_)==key)
                roots.append(document);
        return closeDocuments(roots);
    });
}
bool AccessFormPreview::closeApplicationDocuments() {
    QSet<QString> keys;
    for (auto* widget : QApplication::topLevelWidgets())
        if (auto* document=dynamic_cast<AccessFormPreview*>(widget); document && !document->closed_ && !document->openCancelled_)
            keys.insert(projectKey(document->db_));
    for (const auto& key : keys) if (closingProjects().contains(key)) return false;
    closingProjects().unite(keys);
    const auto reset=qScopeGuard([&] { closingProjects().subtract(keys); });
    return closeWithProjectPreflight({},[&] {
        QVector<AccessFormPreview*> roots;
        for (auto* widget : QApplication::topLevelWidgets()) {
            auto* document=dynamic_cast<AccessFormPreview*>(widget);
            if(!document || document->closed_ || document->openCancelled_) continue;
            const auto key=projectKey(document->db_);
            if(closingProjects().contains(key) && !keys.contains(key)) return false;
            keys.insert(key);
            closingProjects().insert(key);
            roots.append(document);
        }
        return closeDocuments(roots);
    });
}
void AccessFormPreview::quitApplication() {
    if (!closeApplicationDocuments()) throw linaccess::VbaRuntimeError(2501,"Quit action cancelled");
    linaccess::requestVbaExecutionStop();
    QApplication::quit();
}
void AccessFormPreview::closeEvent(QCloseEvent* event) {
    if (!prepareClose()) event->ignore(); else QDialog::closeEvent(event);
}
void AccessFormPreview::accept() { if (prepareClose()) QDialog::accept(); }
void AccessFormPreview::reject() { if (prepareClose()) QDialog::reject(); }

std::optional<std::string> AccessFormPreview::getField(std::string_view name) const {
    auto* widget = controls_.value(QString::fromUtf8(name.data(), name.size()).toCaseFolded()).data();
    if (!widget) throw std::runtime_error("Unbekanntes Access-Control: " + std::string(name));
    if(widget->property("la_default_error").toInt()) throw linaccess::VbaRuntimeError(widget->property("la_default_error").toInt(),"Control default unavailable");
    if(auto* list=dynamic_cast<AccessListBox*>(widget); list && list->multiSelectMode()) return {};
    const auto formatted=formattedControlValues_.value(QString::fromUtf8(name.data(),name.size()).toCaseFolded());
    if(formatted) return formatted->kind==linaccess::VbaValue::Kind::Null ? std::nullopt : std::optional<std::string>(formatted->asText());
    const auto value = textOf(widget);
    if (widget->property("la_null").toBool()) return std::nullopt;
    return value.toUtf8().toStdString();
}

void AccessFormPreview::ensureWritableControl(std::string_view name) const {
    if (!loading_ && !validatingControl_.isEmpty() && validatingControl_.compare(QString::fromUtf8(name.data(),name.size()),Qt::CaseInsensitive)==0)
        throw linaccess::VbaRuntimeError(2115,"Control cannot change its data during BeforeUpdate");
    if (recordCommandRunning_) throw linaccess::VbaRuntimeError(3251,"Editing during record command unsupported");
    const auto key = QString::fromUtf8(name.data(),name.size());
    for (const auto& control : layout_.controls)
        if (control.name.compare(key,Qt::CaseInsensitive)==0 &&
            (control.controlSource.startsWith('=') || (!control.controlSource.isEmpty() && (!directTable_ || formRecordsetDeletedOrdinal_ || (currentRecordIndex_==0 && !layout_.allowAdditions)))))
            throw linaccess::VbaRuntimeError(2448,"Bound control is read-only");
    if(!loading_ && directTable_ && currentRecordIndex_>0) {
        const auto generators=protectedFormFields();
        for(const auto& control:layout_.controls) if(control.name.compare(key,Qt::CaseInsensitive)==0) {
            const auto column=columnIndex(control.controlSource,dataColumns_);
            if(column>=0 && generators.contains(dataColumns_[column].toCaseFolded()))
                throw linaccess::VbaRuntimeError(2448,"AutoNumber control is read-only");
        }
    }
}
void AccessFormPreview::setField(std::string_view name, std::optional<std::string> value) {
    ensureWritableControl(name);
    auto* widget = controls_.value(QString::fromUtf8(name.data(), name.size()).toCaseFolded()).data();
    if (!widget) throw std::runtime_error("Unbekanntes Access-Control: " + std::string(name));
    if(qobject_cast<QTabWidget*>(widget)){setFieldValue(name,value?linaccess::VbaValue::string(*value):linaccess::VbaValue{});return;}
    if(auto* list=dynamic_cast<AccessListBox*>(widget); list && list->multiSelectMode()) throw linaccess::VbaRuntimeError(3251,"Set multi-selection through Selected, not Value");
    bool formatApplicable=layout_.kind==linaccess::AccessDocumentKind::Report || widget->property("la_format_owned_value").toBool() || widget->property("la_short_date_mask").toBool();
    for(const auto& definition:layout_.controls) if(definition.name.compare(QString::fromUtf8(name.data(),name.size()),Qt::CaseInsensitive)==0) formatApplicable|=!definition.format.isEmpty();
    std::optional<linaccess::VbaValue> formatValue;
    if(formatApplicable && qobject_cast<QLineEdit*>(widget)) formatValue=value ? linaccess::qtFieldValue(QString::fromUtf8(value->data(),value->size()),widget->property("la_sql_type").toString()) : linaccess::VbaValue{};
    clearDefaultError(widget);
    const bool wasNull = widget->property("la_null").toBool();
    const auto previous = formattedControlValues_.contains(QString::fromUtf8(name.data(),name.size()).toCaseFolded()) ? widget->property("la_format_raw_text").toString() : textOf(widget);
    {
        QScopedValueRollback<bool> loading(loading_,true);
        setText(widget,value ? QString::fromUtf8(value->data(),value->size()) : QString{},!value);
        widget->setProperty("la_null",!value.has_value());
        widget->setProperty("la_vba_kind",static_cast<int>(value ? linaccess::VbaValue::Kind::Text : linaccess::VbaValue::Kind::Null));
        if(formatValue) displayFormattedControl(widget,QString::fromUtf8(name.data(),name.size()),*formatValue,value ? QString::fromUtf8(value->data(),value->size()) : QString{});
    }
    const auto assignedName=QString::fromUtf8(name.data(),name.size());
    bufferedTextControls_.remove(assignedName); dirtyTextControlEpisodes_.remove(assignedName); pendingControls_.remove(assignedName); editOriginals_.remove(assignedName);
    rememberControlEdit(widget);
    if (wasNull != !value.has_value() || previous != (value ? QString::fromUtf8(value->data(),value->size()) : QString{})) markDirty(assignedName);
    if(syncUnboundTextLinkedChildren(assignedName))refreshCalculatedControls();else refreshTextAlignments();
}

linaccess::VbaValue AccessFormPreview::getFieldValue(std::string_view name) const {
    const auto key=QString::fromUtf8(name.data(),name.size());
    if(formRecordsetDeletedOrdinal_&&!loading_) {
        bool bound=columnIndex(key,dataColumns_)>=0;
        for(const auto& control:layout_.controls)if(control.name.compare(key,Qt::CaseInsensitive)==0) {bound=columnIndex(control.controlSource,dataColumns_)>=0;break;}
        if(bound)throw linaccess::VbaRuntimeError(3167,"Current form record was deleted");
    }
    // Access 2002+ specifically disallows expressions reading controls
    // on a read-only form bound to an empty record source (unlike the
    // Null returned by earlier versions). Keep this narrow scope separate
    // from direct VBA/DAO property reads and from genuine Null field values.
    if(calculatedReferenceEvaluationDepth()>0&&layout_.kind==linaccess::AccessDocumentKind::Form&&
       !layout_.allowEdits&&!layout_.allowAdditions&&!layout_.allowDeletions&&
       dataSourceAvailable_&&!layout_.recordSource.trimmed().isEmpty()&&recordRows_.isEmpty()) {
        for(const auto& control:layout_.controls)
            if(control.name.compare(key,Qt::CaseInsensitive)==0&&columnIndex(control.controlSource,dataColumns_)>=0)
                // The exact Access 11 error number is not yet referenced.
                // Native 3251 marks the unavailable value, not a guessed
                // Windows error number; IsError must distinguish it from Null.
                return linaccess::VbaValue::errorValue(3251);
    }
    if(const auto found=reportRunningValues_.constFind(key.toCaseFolded());found!=reportRunningValues_.cend()) {
        const int row=currentRecordIndex_-1;
        if(row>=0 && row<found->size()) return *(*found)[row];
    }
    for (const auto& buffered:bufferedTextControls_)
        if (buffered.compare(key,Qt::CaseInsensitive)==0 && validatingControl_.compare(buffered,Qt::CaseInsensitive)!=0)
            if (const auto original=editOriginals_.value(buffered)) return *original;
    for (const auto& control : layout_.controls)
        if (control.name.compare(key,Qt::CaseInsensitive)==0 && control.controlSource.trimmed().startsWith('=')) {
            const auto cached=calculatedValues_.value(control.name.toCaseFolded());
            if (cached && calculatingControls_.isEmpty()) return *cached;
            return calculatedControlValue(control.name);
        }
    auto* widget = controls_.value(key.toCaseFolded()).data();
    if (!widget) {
        const auto index=columnIndex(key,dataColumns_);
        if (index<0) throw linaccess::VbaRuntimeError(2465,"Unknown form control or field");
        for(const auto& control:layout_.controls) if(columnIndex(control.controlSource,dataColumns_)==index && controls_.value(control.name.toCaseFolded()) && !(control.type=="ListBox" && control.multiSelect)) return getFieldValue(control.name.toUtf8().toStdString());
        const auto canonical=dataColumns_[index].toCaseFolded();const auto type=dataTypes_.value(canonical);
        if(recordFieldEdits_.contains(canonical)) return linaccess::qtFieldValue(recordFieldEdits_.value(canonical),type);
        const auto row=currentRecordIndex_-1;
        return row>=0 && row<recordRows_.size() ? linaccess::qtFieldValue(recordRows_[row][index],type) : currentRecordIndex_==0 && tableLiteralDefaults_.contains(canonical) ? linaccess::qtFieldValue(tableLiteralDefaults_.value(canonical),type) : linaccess::VbaValue{};
    }
    if(validatingControl_.compare(key,Qt::CaseInsensitive)==0&&bufferedTextControls_.contains(validatingControl_)) {
        for(const auto& control:layout_.controls)if(control.name.compare(key,Qt::CaseInsensitive)==0) {
            if(const auto typed=manualTypedFormDraft(widget,control.inputMask))return *typed;
            break;
        }
    }
    if(auto* tabs=qobject_cast<QTabWidget*>(widget)) {const int index=tabs->currentIndex();if(index<0 || !tabs->isTabVisible(index))return {};return linaccess::VbaValue::integer(index);}
    if(auto* list=dynamic_cast<AccessListBox*>(widget); list && list->multiSelectMode()) return {};
    if(widget->property("la_default_error").toInt()) throw linaccess::VbaRuntimeError(widget->property("la_default_error").toInt(),"Control default unavailable");
    if(const auto formatted=formattedControlValues_.value(key.toCaseFolded())) return *formatted;
    if (auto* calendar=qobject_cast<QCalendarWidget*>(widget)) {
        if (calendar->property("la_calendar_bound").toBool()) throw linaccess::VbaRuntimeError(3251,"Bound calendar adapter is unsupported");
        return widget->property("la_null").toBool() ? linaccess::VbaValue{} : linaccess::vbaDateValue(linaccess::VbaValue::string(calendar->selectedDate().toString(Qt::ISODate).toStdString()));
    }
    if (qobject_cast<QGroupBox*>(widget)) {
        if (widget->property("la_option_error").toInt()) throw linaccess::VbaRuntimeError(3251,"Option group default expression unsupported");
        return widget->property("la_null").toBool() ? linaccess::VbaValue{} : linaccess::VbaValue::numeric(widget->property("la_option_value").toInt());
    }
    if (auto* button=qobject_cast<QAbstractButton*>(widget);button && !button->property("la_option_group_name").toString().isEmpty()) return linaccess::VbaValue::logical(button->isChecked());
    if (!qobject_cast<QLineEdit*>(widget) && !qobject_cast<QComboBox*>(widget) && !qobject_cast<QCheckBox*>(widget) && !dynamic_cast<AccessListBox*>(widget))
        throw linaccess::VbaRuntimeError(438,"Control has no Value property");
    if (static_cast<linaccess::VbaValue::Kind>(widget->property("la_vba_kind").toInt())==linaccess::VbaValue::Kind::Error)
        return linaccess::VbaValue::errorValue(widget->property("la_error_number").toInt());
    if (widget->property("la_null").toBool()) return {};
    if(auto* list=dynamic_cast<AccessListBox*>(widget); list && list->currentIndex().isValid())
        return selectedRowValue(widget,list->boundData(list->currentIndex().row()));
    if (auto* combo=qobject_cast<QComboBox*>(widget);combo && combo->property("la_rows_loaded").toBool() && combo->currentIndex()>=0 && combo->currentText()==combo->itemText(combo->currentIndex()))
        return selectedRowValue(widget,combo->currentData());
    auto type = widget->property("la_sql_type").toString();
    if (type.isEmpty()) {
        const auto kind = static_cast<linaccess::VbaValue::Kind>(widget->property("la_vba_kind").toInt());
        if (kind == linaccess::VbaValue::Kind::Empty) return linaccess::VbaValue::empty();
        if (kind == linaccess::VbaValue::Kind::Date) return linaccess::VbaValue::dateSerial(widget->property("la_vba_date_serial").toDouble());
        if (kind == linaccess::VbaValue::Kind::Currency) return linaccess::convertCurrency(linaccess::VbaValue::string(textOf(widget).toStdString()));
        if (kind == linaccess::VbaValue::Kind::Decimal) return linaccess::decimalLiteral(textOf(widget).toStdString());
        if (kind == linaccess::VbaValue::Kind::Number) type = "REAL";
        if (kind == linaccess::VbaValue::Kind::Boolean || qobject_cast<QCheckBox*>(widget)) type = "BOOLEAN";
    }
    if(type=="DECIMAL_EXACT") return linaccess::convertDecimal(linaccess::VbaValue::string(textOf(widget).toUtf8().toStdString()));
    return linaccess::qtFieldValue(textOf(widget),type);
}
void AccessFormPreview::refreshFormattedControl(const QString& name) {
    QPointer<QWidget> widget=controls_.value(name.toCaseFolded());
    if(!widget || !qobject_cast<QLineEdit*>(widget.data()) || pendingControls_.contains(name) || updatingControl_.compare(name,Qt::CaseInsensitive)==0) return;
    bool applicable=widget->property("la_format_owned_value").toBool()||widget->property("la_short_date_mask").toBool();for(const auto& control:layout_.controls) if(control.name.compare(name,Qt::CaseInsensitive)==0) applicable|=!control.format.isEmpty();
    if(!applicable) return;
    try {
        const auto actual=getFieldValue(name.toStdString());
        if(!widget || closed_ || openCancelled_) return;
        const auto prior=formattedControlValues_.value(name.toCaseFolded());
        const auto raw=prior ? widget->property("la_format_raw_text").toString() : textOf(widget);
        displayFormattedControl(widget,name,actual,raw);
    } catch(const linaccess::VbaRuntimeError& failure) {
        if(widget) widget->setProperty("la_format_error",failure.number);
        if(status_) status_->setText("Anzeigeformat nicht verfügbar ("+QString::number(failure.number)+")");
    } catch(const std::exception&) {if(widget) widget->setProperty("la_format_error",5);if(status_) status_->setText("Anzeigeformat nicht verfügbar (5)");}
}
void AccessFormPreview::displayFormattedControl(QWidget* widget,const QString& name,const linaccess::VbaValue& value,const QString& raw) const {
    const auto key=name.toCaseFolded();
    formattedControlValues_.remove(key);
    if(!widget) return;
    widget->setProperty("la_format_error",0);
    widget->setProperty("la_format_raw_text",raw);
    for(const auto& control:layout_.controls) if(control.name.compare(name,Qt::CaseInsensitive)==0) {
        if(control.type!="TextBox") return;
        const bool owns=layout_.kind==linaccess::AccessDocumentKind::Report || control.controlSource.trimmed().startsWith('=') || !control.format.isEmpty() || widget->property("la_format_owned_value").toBool();
        const bool maskDate=widget->property("la_short_date_mask").toBool();
        if(!owns&&!maskDate) return;
        if(owns)widget->setProperty("la_format_owned_value",true);
        if(!control.format.isEmpty()) widget->setProperty("la_format_ever_set",true);
        auto editing=raw;
        if(widget->property("la_format_ever_set").toBool() && value.kind==linaccess::VbaValue::Kind::Number) editing=QString::number(value.number,'g',std::numeric_limits<double>::max_digits10);
        widget->setProperty("la_format_raw_text",editing);
        // Keep the canonical raw value for mirrors and restoration. Only
        // the transient masked editor shows the two-digit Short Date.
        if(maskDate) {
            const auto locale=linaccess::numericShortDateLayout(QLocale());
            if(locale&&locale->yearLast()&&value.kind==linaccess::VbaValue::Kind::Date) {
                const auto date=QDate::fromString(linaccess::sqlFieldValue(value,"DATETIME").toString().left(10),Qt::ISODate);
                if(date.isValid())editing=locale->display(date);
            } else if(value.kind==linaccess::VbaValue::Kind::Null)editing.clear();
            widget->setProperty("la_short_date_edit_text",editing);
        } else widget->setProperty("la_short_date_edit_text",QVariant{});
        formattedControlValues_.insert(key,std::make_shared<linaccess::VbaValue>(value));
        const auto* line=qobject_cast<QLineEdit*>(widget);
        const QSignalBlocker blocked(widget);
        // The Access 11 report reference also shows its bound Currency
        // field without a Format property using the regional Currency
        // display, rather than exposing the invariant stored number.
        const bool report=layout_.kind==linaccess::AccessDocumentKind::Report;
        const bool defaultReportCurrency=report&&linaccess::defaultReportCurrencyDisplay(value,control.format,control.decimalPlaces,control.controlSource,control.runningSum!=0);
        if((control.format.isEmpty()&&!defaultReportCurrency) || (line && line->hasFocus() && !line->isReadOnly())) {setText(widget,editing,value.kind==linaccess::VbaValue::Kind::Null);return;}
        if(value.kind==linaccess::VbaValue::Kind::Null) {
            const auto literal=linaccess::accessExplicitNullDisplay(control.format.toUtf8().toStdString());
            setText(widget,literal?QString::fromStdString(*literal):QString{},true);return;
        }
        if(value.kind==linaccess::VbaValue::Kind::Error) return;
        try {
            const auto formatted=report?linaccess::formatNativeReportControl(value,control.format,control.decimalPlaces,control.controlSource,control.runningSum!=0):
                linaccess::formatAccessTableNumber(value,control.format.toUtf8().toStdString(),control.decimalPlaces);
            setText(widget,QString::fromStdString(formatted.asText()));
        }catch(const linaccess::VbaRuntimeError& failure) {widget->setProperty("la_format_error",failure.number);setText(widget,"#Fehler ("+QString::number(failure.number)+")");}
        return;
    }
}
linaccess::VbaValue AccessFormPreview::calculatedControlValue(const QString& name) const {
    const auto key=name.toCaseFolded();
    auto* widget=controls_.value(key).data();
    if (!widget) throw linaccess::VbaRuntimeError(2465,"Calculated control unavailable");
    const QSignalBlocker blocked(widget);
    const auto remember=[&](linaccess::VbaValue value) {
        calculatedValues_.insert(key,std::make_shared<linaccess::VbaValue>(value)); return value;
    };
    try {
        if (calculatingControls_.contains(key) || calculatingControls_.size()>=64)
            throw linaccess::VbaRuntimeError(2455,"Circular calculated control reference");
        QScopedValueRollback<QSet<QString>> guard(calculatingControls_);
        calculatingControls_.insert(key);
        QString expression;bool running=false;
        for (const auto& control : layout_.controls)
            if (control.name.compare(name,Qt::CaseInsensitive)==0) {expression=control.controlSource.trimmed().mid(1);running=layout_.kind==linaccess::AccessDocumentKind::Report && control.runningSum && control.section=="Section";}
        linaccess::VbaValue value;
        if(running) {
            // A calculated running control may share its name with the
            // physical field, so preview evaluation must not resolve itself.
            if(!linaccess::checkedRunningExpression(expression))throw linaccess::VbaRuntimeError(3251,"Unsupported running sum expression");
            const int row=currentRecordIndex_-1;
            if(row>=0 && row<recordRows_.size())value=linaccess::evaluateRunningExpression(expression,dataColumns_,dataTypes_,recordRows_[row]);
        } else {
            PreviewVbaHost host(*const_cast<AccessFormPreview*>(this));
            QScopedValueRollback<int> evaluating(calculatedReferenceEvaluationDepth(),calculatedReferenceEvaluationDepth()+1);
            value=linaccess::evaluateAccessExpression(expression.toUtf8().toStdString(),host);
        }
        if (value.kind==linaccess::VbaValue::Kind::Error) {
            formattedControlValues_.remove(key);widget->setProperty("la_format_error",0);
            setText(widget,"#Fehler ("+QString::number(value.errorNumber)+")");
            widget->setProperty("la_null",false); widget->setProperty("la_vba_kind",static_cast<int>(value.kind));
            widget->setProperty("la_error_number",value.errorNumber); widget->setProperty("la_calculation_error",value.errorNumber);
            return remember(value);
        }
        const auto converted=linaccess::sqlFieldValue(value,"");
        setText(widget,converted.toString(),converted.isNull()); widget->setProperty("la_null",converted.isNull());
        widget->setProperty("la_vba_kind",static_cast<int>(value.kind));
        widget->setProperty("la_calculation_error",0);
        displayFormattedControl(widget,name,value,converted.toString());
        return remember(value);
    } catch (const std::exception& error) {
        const auto* typed=dynamic_cast<const linaccess::VbaRuntimeError*>(&error);
        const int number=typed ? typed->number : 5;
        formattedControlValues_.remove(key);widget->setProperty("la_format_error",0);
        setText(widget,"#Fehler ("+QString::number(number)+")"); widget->setProperty("la_calculation_error",number);
        widget->setProperty("la_null",false); widget->setProperty("la_vba_kind",static_cast<int>(linaccess::VbaValue::Kind::Error));
        widget->setProperty("la_error_number",number);
        return remember(linaccess::VbaValue::errorValue(number));
    }
}
void AccessFormPreview::refreshCalculatedControls() {
    for (const auto& control : layout_.controls)
        if (control.controlSource.trimmed().startsWith('=') && !reportRunningValues_.contains(control.name.toCaseFolded())) {
            try { (void)calculatedControlValue(control.name); } catch (const std::exception&) { /* Error is visible on the control. */ }
        }
    refreshTextAlignments(true);
}
linaccess::VbaValue AccessFormPreview::controlColumnValue(const QString& name,const std::vector<linaccess::VbaValue>& arguments) {
    if (arguments.empty() || arguments.size()>2) throw linaccess::VbaRuntimeError(450,"Column requires column and optional row");
    auto* widget=controls_.value(name.toCaseFolded()).data();
    auto* combo=qobject_cast<QComboBox*>(widget);
    auto* list=dynamic_cast<AccessListBox*>(widget);
    if (!combo && !list) throw linaccess::VbaRuntimeError(438,"Control has no Column property");
    if(list && list->multiSelectMode() && arguments.size()==1) throw linaccess::VbaRuntimeError(3251,"Multi-selection Column requires an explicit row");
    const auto index=[](const linaccess::VbaValue& value) {
        if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null column index");
        return linaccess::sqlFieldValue(value,"INTEGER").toLongLong();
    };
    const auto column=index(arguments[0]);
    int count=1;
    for (const auto& control : layout_.controls) if (control.name.compare(name,Qt::CaseInsensitive)==0) count=control.columnCount;
    if (column<0 || column>=count) throw linaccess::VbaRuntimeError(5,"Column index out of range");
    if (arguments.size()==1 && widget->property("la_null").toBool()) return {};
    if (!widget->property("la_rows_loaded").toBool()) requeryControl(name.toUtf8().toStdString());
    const auto row=arguments.size()==2 ? index(arguments[1]) : list ? list->currentIndex().row() : combo->currentIndex();
    if (row<0 && arguments.size()==1) return {};
    if (row<0 || row>=(list ? list->rowCount() : combo->count())) throw linaccess::VbaRuntimeError(5,"Column row index out of range");
    const auto values=list ? list->rowValues(row) : combo->itemData(row,Qt::UserRole+1).toList();
    if (column>=values.size()) throw linaccess::VbaRuntimeError(5,"Column not present in row source");
    return linaccess::qtFieldValue(values[column],widget->property("la_row_types").toStringList().value(column));
}
void AccessFormPreview::setRecordFieldValue(const QString& name,const linaccess::VbaValue& value) {
    const auto writable=[&] {
        if(closed_ || openCancelled_ || !db_.isOpen()) throw linaccess::VbaRuntimeError(2450,"Form is closed or unavailable");
        if(recordCommandRunning_ || loading_ || closing_) throw linaccess::VbaRuntimeError(3251,"Record field editing is unavailable in this scope");
        const int index=columnIndex(name,dataColumns_);if(index<0) throw linaccess::VbaRuntimeError(2465,"Unknown form record field");
        if(layout_.kind!=linaccess::AccessDocumentKind::Form || !directTable_ || !dataSourceAvailable_ || (currentRecordIndex_==0 && !layout_.allowAdditions)) throw linaccess::VbaRuntimeError(2448,"Form record field is read-only");
        if(currentRecordIndex_<0 || currentRecordIndex_>recordRows_.size()) throw linaccess::VbaRuntimeError(3021,"No current form record");
        if(protectedFormFields().contains(dataColumns_[index].toCaseFolded())) throw linaccess::VbaRuntimeError(2448,"AutoNumber field is read-only");
        return index;
    };
    (void)writable();const QPointer<AccessFormPreview> alive(this);const auto scalar=linaccess::scalarVbaValue(value);if(!alive) throw linaccess::VbaRuntimeError(2450,"Form destroyed during field evaluation");
    const int index=writable();const auto canonical=dataColumns_[index].toCaseFolded();const auto converted=boundFieldSqlValue(scalar,dataColumns_[index],dataTypes_.value(canonical));
    const auto previous=getFieldValue(name.toUtf8().toStdString());if(boundFieldSqlValue(previous,dataColumns_[index],dataTypes_.value(canonical))==converted) return;
    recordFieldEdits_.insert(canonical,converted);markDirty({});if(!alive || closed_ || openCancelled_) throw linaccess::VbaRuntimeError(2450,"Form closed during field assignment");refreshCalculatedControls();
}

void AccessFormPreview::setFieldValue(std::string_view name,const linaccess::VbaValue& value,bool initializingDefault) {
    if(!initializingDefault) ensureWritableControl(name);
    else if(!loading_) throw linaccess::VbaRuntimeError(3251,"Default initialization requires loading scope");
    const QPointer<AccessFormPreview> alive(this);
    auto assigned=linaccess::scalarVbaValue(value);
    if(!alive) throw linaccess::VbaRuntimeError(2450,"Form destroyed during value evaluation");
    if(closed_ || openCancelled_) throw linaccess::VbaRuntimeError(2450,"Form closed during value evaluation");
    if(!initializingDefault) ensureWritableControl(name);
    auto* widget = controls_.value(QString::fromUtf8(name.data(),name.size()).toCaseFolded()).data();
    if (!widget) throw linaccess::VbaRuntimeError(2465,"Unknown form control");
    if(auto* tabs=qobject_cast<QTabWidget*>(widget)) {
        if(assigned.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Tab value cannot be Null");
        const auto index=linaccess::sqlFieldValue(assigned,"INTEGER2").toInt();
        if(index<0 || index>=tabs->count() || !tabs->isTabVisible(index) || !tabs->isTabEnabled(index))throw linaccess::VbaRuntimeError(5,"Tab page is unavailable");
        {const QSignalBlocker blocked(tabs);tabs->setCurrentIndex(index);tabs->setProperty("la_last_tab_index",tabs->currentIndex());}return;
    }
    if(auto* list=dynamic_cast<AccessListBox*>(widget); list && list->multiSelectMode()) throw linaccess::VbaRuntimeError(3251,"Set multi-selection through Selected, not Value");
    if (auto* calendar=qobject_cast<QCalendarWidget*>(widget)) {
        if (calendar->property("la_calendar_bound").toBool()) throw linaccess::VbaRuntimeError(3251,"Bound calendar adapter is unsupported");
        if (assigned.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Calendar requires a date");
        const auto text=assigned.kind==linaccess::VbaValue::Kind::Text ? QString::fromStdString(assigned.text) : linaccess::sqlFieldValue(linaccess::vbaDateValue(assigned),"DATETIME").toString();
        const auto date=QDate::fromString(text.left(10),Qt::ISODate);
        if (!date.isValid() || (text.size()!=10 && (text.size()!=19 || !QDateTime::fromString(text,"yyyy-MM-dd HH:mm:ss").isValid()))
            || date<calendar->minimumDate() || date>calendar->maximumDate()) throw linaccess::VbaRuntimeError(13,"Invalid calendar date");
        if (text.size()==19 && QDateTime::fromString(text,"yyyy-MM-dd HH:mm:ss").time()!=QTime(0,0))
            throw linaccess::VbaRuntimeError(3251,"Calendar time components are unsupported");
        calendar->setSelectedDate(date); calendar->setProperty("la_null",false); markDirty(QString::fromUtf8(name.data(),name.size())); return;
    }
    if (assigned.kind==linaccess::VbaValue::Kind::Error) {
        bool unbound=false;
        for (const auto& control : layout_.controls)
            if (control.name.compare(QString::fromUtf8(name.data(),name.size()),Qt::CaseInsensitive)==0) unbound=control.controlSource.isEmpty();
        if (!unbound || !qobject_cast<QLineEdit*>(widget)) throw linaccess::VbaRuntimeError(13,"Error Variant cannot be stored in a bound field");
        clearDefaultError(widget);
        formattedControlValues_.remove(QString::fromUtf8(name.data(),name.size()).toCaseFolded());widget->setProperty("la_format_error",0);
        const QSignalBlocker blocked(widget);
        setText(widget,"#Fehler ("+QString::number(assigned.errorNumber)+")");
        widget->setProperty("la_null",false); widget->setProperty("la_vba_kind",static_cast<int>(assigned.kind));
        widget->setProperty("la_error_number",assigned.errorNumber);
        const auto assignedName=QString::fromUtf8(name.data(),name.size());
        bufferedTextControls_.remove(assignedName); dirtyTextControlEpisodes_.remove(assignedName); pendingControls_.remove(assignedName); editOriginals_.remove(assignedName);
        rememberControlEdit(widget); (void)syncUnboundTextLinkedChildren(assignedName);refreshCalculatedControls(); return;
    }
    if (qobject_cast<QGroupBox*>(widget) && assigned.kind!=linaccess::VbaValue::Kind::Null) {
        const auto number=assigned.asNumber();
        if (!std::isfinite(number) || number<std::numeric_limits<int>::min() || number>std::numeric_limits<int>::max()) throw linaccess::VbaRuntimeError(6,"Option group value overflow");
        if (std::floor(number)!=number) throw linaccess::VbaRuntimeError(3251,"Fractional option group values unsupported");
        assigned=linaccess::VbaValue::numeric(number); widget->setProperty("la_option_error",0);
    }
    if (qobject_cast<QGroupBox*>(widget)) widget->setProperty("la_option_error",0);
    const auto optionParent=widget->property("la_option_group_name").toString();
    if(!optionParent.isEmpty()) {
        auto* button=qobject_cast<QAbstractButton*>(widget);
        auto* group=qobject_cast<QGroupBox*>(controls_.value(optionParent.toCaseFolded()).data());
        if(!button||!group||initializingDefault)throw linaccess::VbaRuntimeError(3251,"Grouped option assignment requires a live option group");
        if(assigned.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Null grouped option value is not supported");
        if(assigned.kind!=linaccess::VbaValue::Kind::Boolean &&
           (assigned.kind!=linaccess::VbaValue::Kind::Number || (assigned.number!=0 && assigned.number!=-1)))
            throw linaccess::VbaRuntimeError(13,"Grouped option Value requires True or False");
        const bool selected=assigned.kind==linaccess::VbaValue::Kind::Boolean?assigned.boolean:assigned.number==-1;
        if(!selected){
            if(button->isChecked())throw linaccess::VbaRuntimeError(3251,"Clearing a selected child requires an explicit option-group Value");
            return;
        }
        bool valid=false;const auto choice=button->property("la_option_value").toInt(&valid);
        if(!valid)throw linaccess::VbaRuntimeError(3251,"Grouped option has no valid OptionValue");
        // Use the owning group's normal bound-field, dirty, and validation
        // path, never an independent button state or synthetic click event.
        setFieldValue(optionParent.toUtf8().toStdString(),linaccess::VbaValue::longInteger(choice));
        return;
    }
    const auto type = widget->property("la_sql_type").toString();
    const auto converted = boundFieldSqlValue(assigned,widget->property("la_sql_field").toString(),type);
    const auto priorFormatted=formattedControlValues_.value(QString::fromUtf8(name.data(),name.size()).toCaseFolded());
    const auto rawAfter=linaccess::qtFieldText(converted,type);
    const auto differs=priorFormatted ? boundFieldSqlValue(*priorFormatted,widget->property("la_sql_field").toString(),type)!=converted : textOf(widget)!=rawAfter;
    formattedControlValues_.remove(QString::fromUtf8(name.data(),name.size()).toCaseFolded());
    clearDefaultError(widget);
    const bool wasNull = widget->property("la_null").toBool();
    {
        QScopedValueRollback<bool> loading(loading_,true);
        setText(widget,rawAfter,converted.isNull()); widget->setProperty("la_null",converted.isNull());
        widget->setProperty("la_vba_kind",static_cast<int>(assigned.kind));
        if(assigned.kind==linaccess::VbaValue::Kind::Date) widget->setProperty("la_vba_date_serial",assigned.number);
        if(qobject_cast<QLineEdit*>(widget)) displayFormattedControl(widget,QString::fromUtf8(name.data(),name.size()),type.isEmpty() ? assigned : linaccess::qtFieldValue(converted,type),rawAfter);
    }
    if(initializingDefault) { refreshTextAlignments(); return; }
    const auto assignedName=QString::fromUtf8(name.data(),name.size());
    bufferedTextControls_.remove(assignedName); dirtyTextControlEpisodes_.remove(assignedName); pendingControls_.remove(assignedName); editOriginals_.remove(assignedName);
    rememberControlEdit(widget);
    if (differs || wasNull != converted.isNull()) markDirty(assignedName);
    (void)syncUnboundTextLinkedChildren(assignedName);refreshCalculatedControls();
}

bool AccessFormPreview::requeryFocusedListControl() {
    const auto* focus=QApplication::focusWidget();
    if (!focus) return false;
    if(auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);grid&&property("la_form_datasheet_active").toBool()) {
        auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());const auto selected=grid->currentIndex();
        if(model&&model->lookupColumn(selected)&&!recordSelected_&&(model->isNewRow(selected.row())?0:selected.row()+1)==currentRecordIndex_) {
            const int record=currentRecordIndex_;const auto field=model->columnNames().value(selected.column());
            QPointer<QComboBox> actual=qobject_cast<QComboBox*>(controls_.value(field.toCaseFolded()).data());
            const bool actualFocus=actual&&actual->parentWidget()==grid->viewport()&&(focus==actual||focus==actual->lineEdit());
            if(focus==grid||focus==grid->viewport()||actualFocus) {
                const auto identity=record>0&&directTable_?rowIds_.value(record-1):QVariant{};
                requeryControl(field.toStdString());
                if(!closed_&&!openCancelled_&&property("la_form_datasheet_active").toBool()&&currentRecordIndex_==record&&
                   (record==0||!directTable_||(!identity.isNull()&&rowIds_.value(record-1)==identity))) {
                    const int row=record==0?static_cast<int>(recordRows_.size()):record-1;
                    const int col=model->columnNames().indexOf(field);const auto cell=model->index(row,col);
                    if(model->lookupColumn(cell)) {
                        const QSignalBlocker blocked(grid->selectionModel());grid->selectionModel()->setCurrentIndex(cell,QItemSelectionModel::ClearAndSelect);
                    }
                    syncFormDatasheetSelection();
                    if(actualFocus&&actual&&actual->isVisible()&&actual->parentWidget()==grid->viewport())actual->setFocus(Qt::OtherFocusReason);
                }
                return true;
            }
        }
    }
    for (const auto& control:layout_.controls) {
        auto* widget=controls_.value(control.name.toCaseFolded()).data();
        const auto* combo=qobject_cast<QComboBox*>(widget);
        const auto* list=dynamic_cast<AccessListBox*>(widget);
        if ((combo && (focus==combo || focus==combo->lineEdit()))
            || (list && (focus==list || focus==list->viewport()))) {
            requeryControl(control.name.toUtf8().toStdString());
            return true;
        }
    }
    return false;
}

void AccessFormPreview::endRowSourceCallback(const QString& name) {
    const auto key=name.toCaseFolded();
    if(rowSourceCallbackBusy_.contains(key))throw linaccess::VbaRuntimeError(3251,"Recursive row source callback");
    auto end=rowSourceCallbackEnds_.take(key);if(!end)return;
    rowSourceCallbackBusy_.insert(key);const auto clear=qScopeGuard([&]{rowSourceCallbackBusy_.remove(key);});
    end();
}
void AccessFormPreview::endRowSourceCallbacks() {
    const auto names=rowSourceCallbackEnds_.keys();
    for(const auto& name:names)try{endRowSourceCallback(name);}catch(const std::exception& error){if(status_)status_->setText(QString::fromUtf8(error.what()));}
}
void AccessFormPreview::requeryControl(std::string_view name,std::optional<ValueListMutation> mutation) {
    const auto target = QString::fromUtf8(name.data(),name.size());
    if (auto* child=subforms_.value(target.toCaseFolded()).data()) {
        if (child->closed_) throw linaccess::VbaRuntimeError(2455,"Subform is closed");
        if(child->linkedSubform_&&child->linkedSubform_->unboundTextMaster) {
            const auto value=linkedMasterTuple(*child->linkedSubform_);if(value!=child->linkedValue_){child->linkedValue_=value;child->currentRecordIndex_=-1;}
        }
        (void)makePreviewFormObject(*child)->member("Requery",{}); return;
    }
    if (subformErrors_.contains(target.toCaseFolded()))
        throw linaccess::VbaRuntimeError(subformErrors_.value(target.toCaseFolded()),"Subform unavailable");
    auto* widget = controls_.value(target.toCaseFolded()).data();
    if (!widget) throw linaccess::VbaRuntimeError(2465,"Control unavailable");
    if(rowSourceCallbackBusy_.contains(target.toCaseFolded()))throw linaccess::VbaRuntimeError(3251,"Recursive row source callback");
    for (const auto& control : layout_.controls)
        if (control.name.compare(target,Qt::CaseInsensitive)==0 && control.type=="TextBox" && control.controlSource.trimmed().startsWith('=')) {
            (void)calculatedControlValue(control.name); return;
        }
    for (const auto& control : layout_.controls)
        if (control.name.compare(target,Qt::CaseInsensitive)==0 && (control.type=="CommandButton" || ((control.type=="TextBox"||control.type=="OptionGroup") && control.controlSource.isEmpty()))) {
            // These controls have no record/row source. Invalidate their native
            // presentation while preserving the value and form event state.
            widget->update(); return;
        }
    for (const auto& control : layout_.controls)
        if (control.name.compare(target,Qt::CaseInsensitive)==0 && !control.controlSource.isEmpty()
            && !control.controlSource.startsWith('=') && columnIndex(control.controlSource,dataColumns_)>=0
            && !qobject_cast<QComboBox*>(widget) && !dynamic_cast<AccessListBox*>(widget)) {
            (void)makePreviewFormObject(*this)->member("Requery",{}); return;
        }
    auto* combo = qobject_cast<QComboBox*>(widget);
    auto* list=dynamic_cast<AccessListBox*>(widget);
    if (!combo && !list) throw linaccess::VbaRuntimeError(438,"Requery for this control type is unsupported");
    if(list && list->multiSelectMode()==1 && !list->selectedRows().isEmpty()&&!mutation) throw linaccess::VbaRuntimeError(3251,"Simple-mode selection preservation on Requery is not implemented");
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    const auto key=target.toCaseFolded();
    const bool replacingCallback=rowSourceCallbackEnds_.contains(key);
    bool replacementPublished=false;
    const auto invalidateEndedModel=qScopeGuard([&]{
        if(!replacingCallback||replacementPublished)return;
        // The old VBA session can no longer back selectable rows. Capture the
        // actual bound value (not its displayed caption) before dropping it.
        const QSignalBlocker blocked(widget);
        const auto value=textOf(widget);const bool null=widget->property("la_null").toBool();
        const bool modified=combo&&combo->isEditable()&&combo->lineEdit()->isModified();
        auto* empty=new QStandardItemModel(widget);
        if(list)list->setModel(empty);else combo->setModel(empty);
        widget->setProperty("la_rows_loaded",false);
        widget->setProperty("la_row_columns",QStringList{});
        widget->setProperty("la_row_types",QStringList{});
        widget->setProperty("la_row_bound_type",QString{});
        widget->setProperty("la_header_rows",0);
        setText(widget,value,null);widget->setProperty("la_null",null);
        if(combo&&combo->isEditable())combo->lineEdit()->setModified(modified);
    });
    if(replacingCallback)endRowSourceCallback(key);
    for (const auto& control : layout_.controls) {
        if (control.name.compare(target,Qt::CaseInsensitive)!=0) continue;
        const auto source = control.rowSource.trimmed();
        linaccess::AccessQueryResult result;
        const auto sourceType=control.rowSourceType.toCaseFolded();
        const bool values=sourceType=="value list" || sourceType=="wertliste";
        const bool fields=sourceType=="field list" || sourceType=="feldliste";
        if(fields && control.columnHeads) throw linaccess::VbaRuntimeError(3251,"Field List ColumnHeads semantics are not implemented");
        const bool custom=linaccess::nativeRowSourceCallbackType(sourceType);
        QVector<int> customWidths;std::function<void()> finish;
        if(custom)rowSourceCallbackBusy_.insert(key);
        const auto clear=qScopeGuard([&]{if(finish)try{finish();}catch(...){}if(custom)rowSourceCallbackBusy_.remove(key);});
        if(custom){
            if(!opened_||closing_||closed_||layout_.kind!=linaccess::AccessDocumentKind::Form||!source.isEmpty()||control.columnHeads)
                throw linaccess::VbaRuntimeError(3251,"List callback requires an opened form, empty RowSource and no headings");
            if(linkedSubform_)throw linaccess::VbaRuntimeError(3251,"List callbacks are not implemented for linked subforms");

            const auto function=control.rowSourceType.trimmed();
            PreviewVbaHost resolver(*this);const auto module=resolver.moduleForProcedure(function.toStdString());const auto aliases=resolver.projectEnumAliases();
            if(!module)throw linaccess::VbaRuntimeError(2517,"Public list callback function not found");
            const auto signature=linaccess::nativeVbaProcedureSignature(*module,function.toStdString(),&aliases);
            if(!signature||!signature->function||signature->required!=5||signature->names.size()!=5||signature->variadic)
                throw linaccess::VbaRuntimeError(3251,"List callback must be a five-argument public VBA Function");
            const int recordIndex=currentRecordIndex_;const auto recordId=recordIndex>0&&recordIndex<=rowIds_.size()?rowIds_[recordIndex-1]:QVariant{};
            const auto recordSource=layout_.recordSource,physicalSource=physicalFormTable_;
            const linaccess::NativeListCallback invoke=[this,function,program=*module,target,recordIndex,recordId,recordSource,physicalSource](const linaccess::VbaValue& id,int row,int col,int code){
                const auto checkRecord=[&]{
                    const auto currentId=currentRecordIndex_>0&&currentRecordIndex_<=rowIds_.size()?rowIds_[currentRecordIndex_-1]:QVariant{};
                    if(code!=9&&(currentRecordIndex_!=recordIndex||currentId!=recordId||layout_.recordSource!=recordSource||physicalFormTable_!=physicalSource))
                        throw linaccess::VbaRuntimeError(3420,"Form record identity changed while executing list callback");
                };
                checkRecord();PreviewVbaHost host(*this);
                std::vector<linaccess::VbaValue> args{linaccess::VbaValue::reference(makePreviewControlObject(*this,target)),id,
                    linaccess::VbaValue::longInteger(row),linaccess::VbaValue::longInteger(col),linaccess::VbaValue::longInteger(code)};
                const auto returned=linaccess::executeVbaProcedureWithArguments(program,function.toStdString(),host,args);
                if(returned.status!=linaccess::VbaExecutionStatus::Completed)throw linaccess::VbaRuntimeError(returned.errorNumber?returned.errorNumber:3251,returned.explanation);
                if(closed_||openCancelled_)throw linaccess::VbaRuntimeError(2450,"List callback form is closed");
                checkRecord();return returned.typedReturnValue?*returned.typedReturnValue:linaccess::VbaValue::empty();
            };
            auto loaded=linaccess::loadNativeListCallback(invoke,control.columnCount);
            result=std::move(loaded.result);customWidths=std::move(loaded.widths);
            finish=[invoke,id=loaded.id]{(void)invoke(id,0,0,9);};
        }else if (!values && !fields && !sourceType.isEmpty() && sourceType!="table/query" && sourceType!="tabelle/abfrage")
            throw linaccess::VbaRuntimeError(3251,"Row source type unsupported");
        if (values) result=linaccess::parseAccessValueList(source,control.columnCount);
        else if (!custom && !source.isEmpty()) {
            const auto plan=controlSourcePlan(db_,source);
            if (fields) {
                result.columns=QStringList{"Field"};
                for (const auto& name:linaccess::accessQueryColumns(db_,plan)) result.rows.append(QVariantList{name});
            } else result = linaccess::executeAccessQueryPlan(db_,plan,linaccess::bindAccessQueryParameters(plan,{}));
            // The original receipt-search ListBox can exceed ten thousand
            // rows. Keep query-backed list boxes bounded by both row count
            // and actual source/display cells; no truncation or hidden tail.
            // ComboBox, value-list, callback and Field List limits are unchanged.
            if(list && !fields) {
                const auto maxColumns=qMax<qsizetype>(result.columns.size(),control.columnCount);
                constexpr qsizetype maxListRows=65534,maxListCells=500000;
                if(result.rows.size()>maxListRows||maxColumns<1||result.rows.size()>maxListCells/maxColumns)
                    throw linaccess::VbaRuntimeError(3035,"Native query ListBox row/cell limit exceeded");
            } else if(result.rows.size()>10000) throw linaccess::VbaRuntimeError(3035,"Control row limit exceeded");
        }
        if (control.boundColumn<0 || control.columnCount<1 || control.columnCount>255 || (!result.columns.empty() && control.boundColumn>result.columns.size()))
            throw linaccess::VbaRuntimeError(5,"Invalid row source column configuration");
        QStringList headings=!values&&!custom&&!fields ? controlQueryHeadings(db_,result,control.columnCount) : result.columns;
        int headingRows=control.columnHeads && !headings.isEmpty() ? 1 : 0;
        if(values && control.columnHeads) {
            headings.clear(); headingRows=result.rows.isEmpty() ? 0 : 1;
            if(!result.rows.isEmpty()) {
                const auto first=result.rows.takeFirst();
                for(int column=0;column<control.columnCount;++column) headings.append(first.value(column).toString());
            }
        }
        while(headings.size()<control.columnCount) headings.append(QString{});
        auto widths=linaccess::nativeColumnWidths(control.columnWidths);
        if(custom){widths.resize(control.columnCount);const auto specified=linaccess::nativeColumnWidths(control.columnWidths);for(int i=0;i<widths.size();++i)widths[i]=customWidths.value(i,-1)<0?specified.value(i,-1):customWidths[i];}
        const bool editing=combo && combo->isEditable() && combo->lineEdit()->isModified();
        const auto draft=combo ? combo->currentText() : QString{};
        // A known single-row Value List mutation is not a general Requery.
        // Match every selected/focused old row against its precise new
        // ordinal before publishing the replacement model; never select
        // by caption or by the first of several duplicate bound values.
        QVector<int> preservedRows;int preservedCurrent=-1;
        const bool preserve=mutation&&widget->property("la_rows_loaded").toBool();
        if(mutation&&!values)throw linaccess::VbaRuntimeError(3251,"Selection remapping requires a Value List mutation");
        if(preserve){
            const auto* oldModel=list?list->model():combo->model();
            if(!oldModel)throw linaccess::VbaRuntimeError(3251,"Value List source model is unavailable");
            const int oldCount=oldModel->rowCount(),at=mutation->index;
            if(mutation->headingOnly ? oldCount!=0||!result.rows.isEmpty() : at<0||at>oldCount||(!mutation->adding&&at==oldCount)||result.rows.size()!=oldCount+(mutation->adding?1:-1))
                throw linaccess::VbaRuntimeError(3251,"Value List mutation row identity changed");
            const auto sameRow=[](const QVariantList& left,const QVariantList& right){
                if(left.size()!=right.size())return false;
                for(int i=0;i<left.size();++i)if(left[i].isNull()!=right[i].isNull()||(!left[i].isNull()&&left[i].toString()!=right[i].toString()))return false;
                return true;
            };
            const auto map=[&](int row){
                if(row<0)return -1;
                if(row>=oldCount||(!mutation->adding&&row==at))
                    throw linaccess::VbaRuntimeError(3251,"Removing a selected or focused Value List row requires reference validation");
                const int next=row+(mutation->adding&&row>=at?1:!mutation->adding&&row>at?-1:0);
                if(next<0||next>=result.rows.size()||!sameRow(oldModel->index(row,0).data(Qt::UserRole+1).toList(),result.rows[next]))
                    throw linaccess::VbaRuntimeError(3251,"Value List mutation cannot preserve the existing row");
                return next;
            };
            if(list){
                for(const auto row:list->selectedRows())preservedRows.append(map(row));
                if(!preservedRows.isEmpty())preservedCurrent=map(list->currentIndex().row());
            }else if(!editing)preservedCurrent=map(combo->currentIndex());
        }

        QVariant old;
        try { old=linaccess::sqlFieldValue(getFieldValue(target.toStdString()),""); }
        catch (const linaccess::VbaRuntimeError& error) {
            // A user can type a label before the first popup has loaded its
            // numeric IDs. Loading choices must not validate/commit that draft.
            if (!editing || (error.number!=13 && error.number!=6)) throw;
            old=combo->currentText();
        }
        const QSignalBlocker blocked(widget);
        const auto boundType=control.boundColumn==0 ? QString{} : result.columnTypes.value(control.boundColumn-1);
        auto model=std::make_unique<QStandardItemModel>(widget);
        model->setColumnCount(control.columnCount);
        model->setHorizontalHeaderLabels(headings.mid(0,control.columnCount));
        for (int index=0;index<result.rows.size();++index) {
            const auto& row=result.rows[index];
            auto bound=control.boundColumn==0 ? QVariant(index) : row.value(control.boundColumn-1);
            // Both list widgets compare their bound role with editable text.
            // Keep canonical Currency text there, and the original typed cells
            // in the complete row for Column(). Never compare scaled integers.
            if(!bound.isNull() && (boundType=="CURRENCY_TICKS" || boundType=="CURRENCY_REAL"))
                bound=linaccess::qtFieldText(bound,boundType);
            for (int column=0;column<control.columnCount;++column) {
                auto* item=new QStandardItem(linaccess::qtFieldText(row.value(column),result.columnTypes.value(column)));
                item->setData(bound,Qt::UserRole); item->setData(row,Qt::UserRole+1);
                model->setItem(index,column,item);
            }
        }
        // QComboBox deletes its previous owned model inside setModel.
        // Do not dereference or schedule that freed model afterwards.
        if(list) list->setModel(model.release()); else combo->setModel(model.release());
        widget->setProperty("la_row_columns",result.columns);
        widget->setProperty("la_row_types",QStringList(result.columnTypes));
        widget->setProperty("la_row_bound_type",boundType);
        auto* view=list ? static_cast<QTreeView*>(list) : qobject_cast<QTreeView*>(combo->view());
        if (!view) {
            view=new QTreeView(combo); view->setRootIsDecorated(false); view->setHeaderHidden(true);
            view->setSelectionBehavior(QAbstractItemView::SelectRows); combo->setView(view);
        }
        view->setFont(widget->font());
        view->setHeaderHidden(!control.columnHeads);
        int displayColumn=-1;
        for (int column=0;column<control.columnCount;++column) {
            const auto width=widths.value(column,-1);
            view->setColumnHidden(column,width==0);
            if (width>0) view->setColumnWidth(column,width);
            if (width!=0 && displayColumn<0) displayColumn=column;
        }
        if(list) list->setDisplayColumn(displayColumn<0 ? 0 : displayColumn);
        else {combo->setModelColumn(displayColumn<0 ? 0 : displayColumn);configureComboAutoExpand(combo,control.autoExpand);}
        widget->setProperty("la_rows_loaded",true);
        widget->setProperty("la_rows_error",0);
        widget->setProperty("la_header_rows",headingRows);
        if(list && widget->property("la_list_source_tooltip").isValid()) {
            widget->setToolTip(widget->property("la_list_source_tooltip").toString()); widget->setProperty("la_list_source_tooltip",QVariant{});
        }
        bool lostUnboundSelection=false;
        if (editing) {
            combo->setCurrentIndex(-1); combo->setEditText(draft); combo->setProperty("la_null",false);
        } else {
            setText(widget,old.toString(),old.isNull()); widget->setProperty("la_null",old.isNull());
            if(list&&!list->multiSelectMode()&&control.controlSource.trimmed().isEmpty()&&!old.isNull()&&!list->currentIndex().isValid()){
                // An unbound selection is an actual row, not a retained
                // database field. A successful new result that no longer
                // contains the old key must not leave a stale Value that a
                // search form could use for opening or printing a receipt.
                setText(widget,QString{},true);widget->setProperty("la_null",true);lostUnboundSelection=true;
            }
        }
        if(preserve){
            if(list && (!preservedRows.isEmpty()||preservedCurrent>=0)){
                const QSignalBlocker selectionBlocked(list->selectionModel());
                list->selectionModel()->clearSelection();
                for(const auto row:preservedRows)list->setRowSelected(row,true);
                // Current/focus row may be different from the selected rows
                // in multi-select mode. Restore it without altering selection.
                if(preservedCurrent>=0)list->selectionModel()->setCurrentIndex(list->model()->index(preservedCurrent,qMax(0,displayColumn)),QItemSelectionModel::NoUpdate);
                else list->selectionModel()->setCurrentIndex({},QItemSelectionModel::NoUpdate);
                if(!preservedRows.isEmpty())lostUnboundSelection=false;
            }else if(combo&&preservedCurrent>=0&&!editing)combo->setCurrentIndex(preservedCurrent);
        }
        if (combo && combo->isEditable()) combo->lineEdit()->setModified(editing);
        applyForeColor(widget,control);
        if(list && list->multiSelectMode()) { pendingControls_.remove(target); editOriginals_.remove(target); }
        if(finish){rowSourceCallbackEnds_.insert(key,std::move(finish));finish={};}
        replacementPublished=true;
        if(lostUnboundSelection){
            // A calculated control can expose the list's selected column to
            // another saved query (the original receipt-search ReNr is one).
            // Do not keep its previously cached invoice number after the
            // selected row disappeared. No synthetic data-change event.
            calculatedValues_.clear();
            if(initialized_&&!loading_&&calculatingControls_.isEmpty()&&!closed_&&!openCancelled_&&layout_.kind==linaccess::AccessDocumentKind::Form)
                refreshCalculatedControls();
        }
        if(combo&&openingFormView_==1&&property("la_form_continuous_active").toBool()&&!loading_)
            refreshContinuousForm();
        if(combo&&openingFormView_==2&&property("la_form_datasheet_active").toBool()&&!loading_&&!property("la_form_lookup_refresh").toBool())
            refreshFormDatasheet();
        return;
    }
}

std::optional<linaccess::VbaValue> AccessFormPreview::getModuleMember(std::string_view name,bool publicOnly,std::vector<linaccess::VbaValue> arguments) {
    if (closed_ || openCancelled_) throw linaccess::VbaRuntimeError(2450,"CodeBehind instance is unavailable");
    const auto source=vba_.toUtf8().toStdString();
    const auto aliases=linaccess::projectVbaEnumAliases(db_);const auto binding=linaccess::vbaModuleBindingKey(source,aliases);
    auto found=moduleStates_.find(binding);
    if (found==moduleStates_.end()) found=moduleStates_.emplace(binding,linaccess::createVbaModuleState(source,&aliases)).first;
    const auto key=QString::fromUtf8(name.data(),name.size()).toCaseFolded().toStdString();
    const auto frame=found->second;
    linaccess::validateNativeProjectClassFields(db_,*frame);
    if ((!publicOnly || frame->publicVariables.contains(key)) && frame->values.contains(key)) {
        if(!arguments.empty()) throw linaccess::VbaRuntimeError(450,"Module variable does not accept property indices");
        if(frame->automaticObjects.contains(key)) {QPointer<AccessFormPreview> guard(this);PreviewVbaHost host(*this);(void)linaccess::materializeAutomaticVbaObject(frame->values.at(key),frame->types.at(key),host);if(!guard || guard->closed_ || guard->openCancelled_) throw linaccess::VbaRuntimeError(2450,"Field owner closed during automatic construction");}
        return frame->values.at(key);
    }
    const auto signature=linaccess::nativeVbaPropertySignature(source,name,linaccess::VbaPropertyAccess::Get,publicOnly,&aliases);
    if(!signature) return {};
    if(signature->names.empty() && !arguments.empty()
        && (signature->resultType.empty() || signature->resultType=="variant" || signature->resultType.ends_with("()") || linaccess::isDeclaredObjectType(signature->resultType))) {
        QPointer<AccessFormPreview> guard(this);
        const auto target=invokeModuleProperty(name,linaccess::VbaPropertyAccess::Get,{},publicOnly);
        if(target && linaccess::isVbaArray(*target)) return linaccess::vbaArrayElement(*target,arguments);
        if(!target || target->kind!=linaccess::VbaValue::Kind::Object) throw linaccess::VbaRuntimeError(13,"Default indices require a native array or object result");
        if(!target->object) throw linaccess::VbaRuntimeError(91,"Default member object is Nothing");
        const auto value=target->object->defaultMember(arguments,true);
        if(!guard || guard->closed_ || guard->openCancelled_) throw linaccess::VbaRuntimeError(2450,"Property owner closed during default access");return value;
    }
    return invokeModuleProperty(name,linaccess::VbaPropertyAccess::Get,std::move(arguments),publicOnly);
}
std::optional<linaccess::VbaValue> AccessFormPreview::invokeModuleProperty(std::string_view name,linaccess::VbaPropertyAccess access,std::vector<linaccess::VbaValue> arguments,bool publicOnly) {
    if(closed_ || openCancelled_) throw linaccess::VbaRuntimeError(2450,"CodeBehind instance is unavailable");
    const auto source=vba_.toUtf8().toStdString();
    const auto aliases=linaccess::projectVbaEnumAliases(db_);
    const bool setter=linaccess::nativeVbaPropertySignature(source,name,access,publicOnly,&aliases).has_value();
    const bool write=access!=linaccess::VbaPropertyAccess::Get;std::vector<linaccess::VbaValue> defaultIndices;linaccess::VbaValue value;
    if(!setter) {
        if(!write || arguments.empty()) return {};
        const auto getter=linaccess::nativeVbaPropertySignature(source,name,linaccess::VbaPropertyAccess::Get,publicOnly,&aliases);
        if(!getter) return {};
        const bool forwarded=getter->names.empty() && arguments.size()>1
            && (getter->resultType.empty() || getter->resultType=="variant" || linaccess::isDeclaredObjectType(getter->resultType));
        if(!forwarded && (access!=linaccess::VbaPropertyAccess::Let || !linaccess::isDeclaredObjectType(getter->resultType))) return {};
        value=arguments.back();arguments.pop_back();
        if(forwarded) {defaultIndices=std::move(arguments);arguments.clear();}
        if(access==linaccess::VbaPropertyAccess::Let) value=linaccess::scalarVbaValue(value);
        else if(value.kind!=linaccess::VbaValue::Kind::Object) throw linaccess::VbaRuntimeError(13,"Set requires an object reference");
    } else if(access==linaccess::VbaPropertyAccess::Let && !arguments.empty()) arguments.back()=linaccess::scalarVbaValue(arguments.back());
    QPointer<AccessFormPreview> guard(this);PreviewVbaHost host(*this);
    const auto result=linaccess::executeVbaProperty(source,name,setter ? access : linaccess::VbaPropertyAccess::Get,host,arguments,publicOnly);
    if(!guard || guard->closed_ || guard->openCancelled_) throw linaccess::VbaRuntimeError(2450,"Property owner closed during execution");
    if(result.status!=linaccess::VbaExecutionStatus::Completed)
        throw linaccess::VbaRuntimeError(result.errorNumber ? result.errorNumber : 3251,result.explanation,result.errorSource,result.errorHelpFile,result.errorHelpContext);
    if(!setter) {
        if(!result.typedReturnValue || result.typedReturnValue->kind!=linaccess::VbaValue::Kind::Object) throw linaccess::VbaRuntimeError(13,"Default assignment requires a native object result");
        if(!result.typedReturnValue->object) throw linaccess::VbaRuntimeError(91,"Default member object is Nothing");
        result.typedReturnValue->object->assignDefaultMember(defaultIndices,value);
        if(!guard || guard->closed_ || guard->openCancelled_) throw linaccess::VbaRuntimeError(2450,"Property owner closed during default assignment");
        return linaccess::VbaValue::empty();
    }
    return result.typedReturnValue ? *result.typedReturnValue : linaccess::VbaValue::empty();
}
bool AccessFormPreview::setModuleMember(std::string_view name,const linaccess::VbaValue& value,bool publicOnly,bool reference) {
    if(closed_ || openCancelled_) throw linaccess::VbaRuntimeError(2450,"CodeBehind instance is unavailable");
    const auto source=vba_.toUtf8().toStdString();
    const auto aliases=linaccess::projectVbaEnumAliases(db_);const auto binding=linaccess::vbaModuleBindingKey(source,aliases);
    auto found=moduleStates_.find(binding);
    if(found==moduleStates_.end()) found=moduleStates_.emplace(binding,linaccess::createVbaModuleState(source,&aliases)).first;
    const auto key=QString::fromUtf8(name.data(),name.size()).toCaseFolded().toStdString();
    const auto frame=found->second;
    linaccess::validateNativeProjectClassFields(db_,*frame);
    if((!publicOnly || frame->publicVariables.contains(key)) && frame->values.contains(key)) {
        if(frame->constants.contains(key)) throw linaccess::VbaRuntimeError(383,"Module constant is read-only");
        const auto& type=frame->types.at(key);
        if(reference && (value.kind!=linaccess::VbaValue::Kind::Object || (!type.empty() && type!="variant" && !linaccess::isDeclaredObjectType(type)))) throw linaccess::VbaRuntimeError(13,"Set requires an object or Variant field");
        if(!reference && linaccess::isDeclaredObjectType(type)) {
            auto& target=frame->values.at(key);if(frame->automaticObjects.contains(key)) {QPointer<AccessFormPreview> guard(this);PreviewVbaHost host(*this);(void)linaccess::materializeAutomaticVbaObject(target,type,host);if(!guard || guard->closed_ || guard->openCancelled_) throw linaccess::VbaRuntimeError(2450,"Field owner closed during automatic construction");}
            if(!target.object) throw linaccess::VbaRuntimeError(91,"Object field is Nothing");
            if(!target.object->hasScalarDefault()) throw linaccess::VbaRuntimeError(3251,"Object field has no scalar default");
            QPointer<AccessFormPreview> guard(this);const auto object=target.object;object->assignDefaultMember({},linaccess::scalarVbaValue(value));if(!guard || guard->closed_ || guard->openCancelled_) throw linaccess::VbaRuntimeError(2450,"Field owner closed during default assignment");return true;
        }
        if(frame->fixedArrays.contains(key)) throw linaccess::VbaRuntimeError(3251,"Whole fixed-array assignment is not implemented");
        frame->values.at(key)=linaccess::coerceVbaModuleValue(value,type);return true;
    }
    if(invokeModuleProperty(name,reference ? linaccess::VbaPropertyAccess::Set : linaccess::VbaPropertyAccess::Let,{value},publicOnly)) return true;
    if(linaccess::nativeVbaPropertySignature(source,name,linaccess::VbaPropertyAccess::Get,publicOnly,&aliases))
        throw linaccess::VbaRuntimeError(383,"Property is read-only");
    return false;
}

void AccessFormPreview::closeOtherDocument(int type,const std::optional<QString>& name,int save) {
    if (type!=-1 && type!=2 && type!=3) throw linaccess::VbaRuntimeError(3251,"Closing this object type is unsupported");
    if (save<0 || save>2) throw linaccess::VbaRuntimeError(5,"Invalid Close save option");
    if (hasActivated_ && databaseWindowActive() && (!name || name->isEmpty()))
        throw linaccess::VbaRuntimeError(3251,"Default database-window Close target is not implemented");
    const auto matches=[&](AccessFormPreview* document) {
        return document && document->isWindow() && !document->closed_ && !document->openCancelled_
            && document->db_.connectionName()==db_.connectionName()
            && (type==-1 || (document->layout_.kind==linaccess::AccessDocumentKind::Report ? 3 : 2)==type);
    };
    AccessFormPreview* target=nullptr;
    if (name && !name->isEmpty()) {
        for (auto* widget:QApplication::topLevelWidgets()) {
            auto* document=dynamic_cast<AccessFormPreview*>(widget);
            if (matches(document) && document->formName_.compare(*name,Qt::CaseInsensitive)==0) {
                if (target) throw linaccess::VbaRuntimeError(5,"Close target is ambiguous");
                target=document;
            }
        }
    } else {
        if (matches(activeDocument()) && !activeDocument()->isHidden()) target=activeDocument();
        else if (matches(this) && (!hasActivated_ || !isHidden())) target=this;
        else if(hasActivated_ && isHidden()) throw linaccess::VbaRuntimeError(2046,"Close requires an active native document");
    }
    if (!target) throw linaccess::VbaRuntimeError(type==3 ? 2451 : 2450,"Close target is unavailable");
    // Save options apply to the independently owned native datasheet
    // layout, not record changes; normal record validation still runs.
    if(target->closing_)throw linaccess::VbaRuntimeError(2501,"Close action cancelled");
    const QPointer<AccessFormPreview> guarded(target);const bool previous=target->vbaCloseMayAbortBlankDraft_;
    const auto priorMode=target->property("la_native_layout_save_mode");
    target->setProperty("la_native_layout_save_mode",save);
    target->vbaCloseMayAbortBlankDraft_=!linaccess::nativeProjectMacrosActive(db_);
    const auto restore=qScopeGuard([&]{if(guarded){guarded->vbaCloseMayAbortBlankDraft_=previous;guarded->setProperty("la_native_layout_save_mode",priorMode);}});
    if(!target->close()) {
        const auto failure=guarded?guarded->property("la_native_layout_close_error").toInt():0;
        throw linaccess::VbaRuntimeError(failure?failure:2501,"Close action cancelled");
    }
}

void AccessFormPreview::openOtherForm(const QString& name,const QString& where,std::optional<QString> openArgs,int windowMode,int dataMode,const QString& namedDocumentFilter,int requestedFormView) {
    openOtherDocument(linaccess::AccessDocumentKind::Form,name,where,std::move(openArgs),windowMode,dataMode,false,namedDocumentFilter,requestedFormView);
}

void AccessFormPreview::openOtherDocument(linaccess::AccessDocumentKind kind,const QString& name,const QString& where,std::optional<QString> openArgs,int windowMode,int dataMode,bool printReport,const QString& namedDocumentFilter,int requestedFormView) {
    PreviewVbaHost::openProjectDocument(db_,parentWidget(),kind,name,where,std::move(openArgs),windowMode,dataMode,this,printReport,namedDocumentFilter,requestedFormView);
}

void PreviewVbaHost::openProjectDocument(QSqlDatabase database,QWidget* projectWindow,linaccess::AccessDocumentKind kind,const QString& name,const QString& where,std::optional<QString> openArgs,int windowMode,int dataMode,QPointer<AccessFormPreview> caller,bool printReport,const QString& namedDocumentFilter,int requestedFormView) {
    enterNativeUiExecution();const auto unwind=qScopeGuard([] {leaveNativeUiExecution();});
    if(!database.isOpen()) throw linaccess::VbaRuntimeError(3420,"Document project is closed");
    if(windowMode<0 || windowMode>3) throw linaccess::VbaRuntimeError(3251,"Native window mode is not implemented");
    if(dataMode<-1 || dataMode>2) throw linaccess::VbaRuntimeError(3251,"Native data mode is not implemented");
    const bool report=kind==linaccess::AccessDocumentKind::Report;
    if(printReport && (!report || windowMode!=0)) throw linaccess::VbaRuntimeError(3251,"Unsupported report print context");
    if(printReport && QApplication::activeModalWidget() && QApplication::activeModalWidget()!=caller.data())
        throw linaccess::VbaRuntimeError(2046,"Report output blocked by a modal window");
    if(report && dataMode!=-1) throw linaccess::VbaRuntimeError(3251,"DataMode requires a form");
    if(requestedFormView!=-1&&(report||(requestedFormView!=0&&requestedFormView!=3)))throw linaccess::VbaRuntimeError(3251,"Unsupported runtime form opening view");
    if ((caller && caller->closing_) || closingProjects().contains(projectKey(database))) throw linaccess::VbaRuntimeError(2501,"Project is closing");
    QPointer<AccessFormPreview> existing;
    for (auto* widget:QApplication::topLevelWidgets()) {
        auto* document=dynamic_cast<AccessFormPreview*>(widget);
        if (!document || !document->opened_ || document->closed_ || document->openCancelled_
            || document->layout_.kind!=kind
            || document->db_.connectionName()!=database.connectionName() || document->db_.databaseName()!=database.databaseName()
            || document->formName_.compare(name,Qt::CaseInsensitive)!=0) continue;
        if (existing) throw linaccess::VbaRuntimeError(5,"Document target instance is ambiguous");
        existing=document;
    }
    if (existing) {
        if(requestedFormView!=-1 && existing->property("la_form_datasheet_active").toBool()!=(requestedFormView==3))
            throw linaccess::VbaRuntimeError(3251,"Changing the view of a live form is not implemented");
        if(!namedDocumentFilter.trimmed().isEmpty()) throw linaccess::VbaRuntimeError(3251,"Close the existing document before applying a caller-named selection");
        if(printReport) throw linaccess::VbaRuntimeError(3251,"Close the existing report preview before normal output");
        if(existing->closing_) throw linaccess::VbaRuntimeError(2501,"Document is closing");
        if(dataMode!=-1) throw linaccess::VbaRuntimeError(3251,"Changing data mode of an open document is not implemented");
        if(windowMode==3) throw linaccess::VbaRuntimeError(3251,"acDialog reuse of an open document is not implemented");
        if(openArgs && existing->openArgs_!=openArgs) throw linaccess::VbaRuntimeError(3251,"Changing OpenArgs of an open document is not implemented");
        if (!where.trimmed().isEmpty()) {
            if (existing->layout_.recordSource.trimmed().isEmpty()) throw linaccess::VbaRuntimeError(3251,"WhereCondition requires a bound document");
            existing->setFilterState(where,true);
        }
        if(windowMode==1) {
            if(!existing->isHidden()) existing->setDocumentVisible(false);
        } else if(windowMode==2) { existing->showMinimized(); existing->activateDocument(); }
        else { existing->show(); existing->raise(); existing->activateWindow(); existing->activateDocument(); }
        return;
    }
    QString canonical; QByteArray form,code;
    const auto stored=report ? std::optional<linaccess::NativeStoredForm>{} : linaccess::loadNativeStoredForm(database,name);
    const auto storedReport=report ? linaccess::loadNativeStoredReport(database,name) : std::optional<linaccess::NativeStoredReport>{};
    if((stored && stored->parameterized) || (storedReport && storedReport->parameterized)) throw linaccess::VbaRuntimeError(3061,"Parameterized native document requires manual navigator opening");
    std::optional<QString> sourceOverride;
    if(storedReport) { canonical=storedReport->name; form=storedReport->layout; code=storedReport->code; sourceOverride=storedReport->recordSource; }
    else if(stored) { canonical=stored->name; form=stored->layout; code=stored->code; }
    else {
        QSqlQuery query(database);
        query.prepare("SELECT name,source_bytes FROM main._la_access_artifacts WHERE kind=? AND name=? COLLATE NOCASE ORDER BY id DESC LIMIT 1");
        query.addBindValue(report ? "report" : "form"); query.addBindValue(name);
        if(!query.exec() || !query.next()) throw linaccess::VbaRuntimeError(report ? 2103 : 2102,"Document target is not imported or stored");
        canonical=query.value(0).toString(); form=query.value(1).toByteArray(); query.finish();
        query.prepare("SELECT source_bytes FROM main._la_access_artifacts WHERE kind='vba' AND name=? COLLATE NOCASE ORDER BY id DESC LIMIT 1");
        query.addBindValue((report ? "Report_" : "Form_")+canonical);
        if(query.exec() && query.next()) code=query.value(0).toByteArray();
    }
    if (linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(form)).kind!=kind)
        throw linaccess::VbaRuntimeError(report ? 2103 : 2102,"Document target kind mismatch");
    // Preserve the actual project UI without owning the new document through
    // its invoking form. Project close validates every independent document.
    QWidget* projectOwner=nullptr;
    for (auto* ancestor=projectWindow;ancestor;ancestor=ancestor->parentWidget())
        if (qobject_cast<QMainWindow*>(ancestor)) { projectOwner=ancestor; break; }
    auto nested=std::make_unique<AccessFormPreview>(canonical,form,code,database,projectOwner,false,where,std::move(openArgs),windowMode,dataMode,std::move(sourceOverride),std::nullopt,std::function<void()>{},std::nullopt,namedDocumentFilter,requestedFormView);
    const auto validate=[&] {
        if(caller) caller->setProperty("la_document_source_error",nested->dataSourceErrorNumber_);else if(projectOwner) projectOwner->setProperty("la_document_source_error",nested->dataSourceErrorNumber_);
        // An invalid explicit WhereCondition can cause derivative initialization
        // failures. Preserve the actual source error instead of masking it with
        // a later handler's attempt to use the unavailable record source.
        if(!where.trimmed().isEmpty() && !nested->layout_.recordSource.trimmed().isEmpty()
            && !nested->hasDataSource() && !nested->cancelledByOpen() && !nested->closed_)
            throw linaccess::VbaRuntimeError(nested->dataSourceErrorNumber_ ? nested->dataSourceErrorNumber_ : 3078,"Document WhereCondition record source unavailable");
        for (const auto* event:{"OnOpen","OnLoad","OnResize","OnActivate","OnCurrent","OnNoData"})
            if (const auto outcome=nested->eventResult(event);outcome && failed(*outcome))
                throw linaccess::VbaRuntimeError(outcome->errorNumber ? outcome->errorNumber : 3251,"Document initialization failed: "+outcome->explanation,outcome->errorSource,outcome->errorHelpFile,outcome->errorHelpContext);
        if (nested->cancelledByOpen() || nested->closed_) throw linaccess::VbaRuntimeError(2501,"Document open action cancelled");
        if (!nested->layout_.recordSource.trimmed().isEmpty() && !nested->hasDataSource())
            throw linaccess::VbaRuntimeError(nested->dataSourceErrorNumber_ ? nested->dataSourceErrorNumber_ : 3078,"Document record source unavailable");
        if (!where.trimmed().isEmpty() && nested->layout_.recordSource.trimmed().isEmpty())
            throw linaccess::VbaRuntimeError(3251,"WhereCondition requires a bound document");
    };
    validate();
    if(printReport) {
        // Access 11 acViewNormal prints directly; no separate print
        // dialog or fall back from a saved named printer to the default.
        const auto close=qScopeGuard([&] { if(!nested->closed_) nested->close(); });
        QScopedValueRollback<bool> printing(nested->printingDocument_,true);
        nested->printReportDirect();
        return;
    }
    // Layout Modal blocks input; acDialog additionally waits below. Keep native
    // ownership/deferred disposal instead of transferring lifetime to exec().
    if(windowMode==2) { nested->showMinimized(); nested->activateDocument(); }
    else if(windowMode!=1) { nested->show(); nested->activateWindow(); nested->activateDocument(); }
    validate();
    // A handler may close its own window and then enter another Qt event
    // loop (e.g. MsgBox). Retain all closing native windows until the outermost
    // VBA call unwinds, including callers with executing child handlers.
    QObject::connect(nested.get(),&QDialog::finished,nested.get(),[form=nested.get()] { deferFormDisposal(form); });
    auto* document=nested.release();
    if(windowMode==3) waitForNativeDialog(document);
}

void openNativeProjectDocument(QSqlDatabase database,QWidget* owner,linaccess::AccessDocumentKind kind,const QString& name,const QString& where,std::optional<QString> openArgs,int windowMode,int dataMode,bool printReport,const QString& namedDocumentFilter,int requestedFormView) {
    PreviewVbaHost::openProjectDocument(std::move(database),owner,kind,name,where,std::move(openArgs),windowMode,dataMode,{},printReport,namedDocumentFilter,requestedFormView);
}

void AccessFormPreview::rememberControlEdit(QObject* watched) {
    for (const auto& definition : layout_.controls) {
        auto* widget=controls_.value(definition.name.toCaseFolded()).data();
        const auto* combo=qobject_cast<QComboBox*>(widget);
        if (!widget || (widget!=watched && (!combo || combo->lineEdit()!=watched))) continue;
        if (pendingControls_.contains(definition.name) && editOriginals_.contains(definition.name)) return;
        try {
            ensureWritableControl(definition.name.toStdString());
            editOriginals_.insert(definition.name,std::make_shared<linaccess::VbaValue>(getFieldValue(definition.name.toStdString())));
        } catch (const std::exception&) { editOriginals_.remove(definition.name); }
        break;
    }
}
void AccessFormPreview::updateDirtyFromRecord() {
    if (!directTable_ || !dataSourceAvailable_) return;
    dirty_=!recordFieldEdits_.isEmpty();
    const int row=currentRecordIndex_-1;
    for (const auto& definition : layout_.controls) {
        const int column=columnIndex(definition.controlSource,dataColumns_);
        if(definition.type=="ListBox" && definition.multiSelect) continue;
        if (column<0 || !controls_.value(definition.name.toCaseFolded())) continue;
        if (bufferedTextControls_.contains(definition.name)) { dirty_=true; continue; }
        const auto expected=row>=0 && row<recordRows_.size() ? recordRows_[row][column] : QVariant{};
        try {
            const auto actual=boundFieldSqlValue(getFieldValue(definition.name.toStdString()),dataColumns_[column],dataTypes_.value(dataColumns_[column].toCaseFolded()));
            if (actual.isNull()!=expected.isNull() || (!actual.isNull() && actual!=expected)) dirty_=true;
        } catch (const std::exception&) { dirty_=true; }
    }
    if (!dirty_) insertionStarted_=false;
    if (!closed_ && !openCancelled_) applyControlStates();
}
bool AccessFormPreview::undoControlEdit(const QString& name) {
    for (const auto& definition:layout_.controls) {
        if (definition.name.compare(name,Qt::CaseInsensitive)!=0) continue;
        const auto original=editOriginals_.value(definition.name);
        if (!pendingControls_.contains(definition.name) || !original) return false;
        if(recordCommandRunning_ || loading_ || closed_ || openCancelled_)return true;
        const auto* focus=QApplication::focusWidget();
        auto* widget=controls_.value(definition.name.toCaseFolded()).data();
        const auto* combo=qobject_cast<QComboBox*>(widget);
        const bool focused=widget&&(focus==widget||(combo&&focus==combo->lineEdit()));
        if(focused&&(definition.type=="TextBox"||definition.type=="ComboBox")&&!definition.onUndo.trimmed().isEmpty()){
            QScopedValueRollback<bool> guard(recordCommandRunning_,true);
            const auto outcome=runControlBinding(definition.name,"Undo",definition.onUndo);
            if(outcome.cancelled||failed(outcome)||closed_||openCancelled_){
                if(outcome.cancelled&&status_)status_->setText("Feldänderung bleibt erhalten.");
                // A cancelled or failed control event consumes Escape;
                // do not fall through to a whole-record undo.
                return true;
            }
        }
        {
            QScopedValueRollback<bool> guard(loading_,true);
            const int column=columnIndex(definition.controlSource,dataColumns_);
            for (const auto& target:layout_.controls)
                if (target.name==definition.name || (column>=0 && columnIndex(target.controlSource,dataColumns_)==column)) {
                    setFieldValue(target.name.toStdString(),*original);
                    pendingControls_.remove(target.name);
                }
        }
        updateDirtyFromRecord(); refreshCalculatedControls(); return true;
    }
    return false;
}
bool AccessFormPreview::undoFormEdit() {
    if(!dirty_&&!insertionStarted_)return true;
    if((recordCommandRunning_&&!formDataErrorDispatch_)||loading_||(closing_&&!saving_)||closed_||openCancelled_)
        return false;
    // An Error handler may explicitly Undo the failed draft. While its
    // own OnUndo runs, a nested Undo must still be refused.
    QScopedValueRollback<bool> noNestedErrorUndo(formDataErrorDispatch_,false);
    if(!layout_.events.value("onundo").trimmed().isEmpty()){
        // No record navigation, saving or editing can reenter this
        // cancellable event. Explicit VBA database side effects are not
        // part of the uncommitted form draft.
        QScopedValueRollback<bool> guard(recordCommandRunning_,true);
        const auto result=formEvent("OnUndo","Form_Undo");
        if(result.cancelled||failed(result)||closed_||openCancelled_){
            if(result.cancelled&&status_)status_->setText("Rückgängig wurde abgebrochen.");
            return false;
        }
    }
    loadRecord();return true;
}
void AccessFormPreview::undoKeyboardEdit() {
    const auto* focus=QApplication::focusWidget();
    for (const auto& definition:layout_.controls) {
        auto* widget=controls_.value(definition.name.toCaseFolded()).data();
        const auto* combo=qobject_cast<QComboBox*>(widget);
        if (!widget || (widget!=focus && (!combo || combo->lineEdit()!=focus))) continue;
        if (undoControlEdit(definition.name)) return;
        break;
    }
    if (dirty_ || insertionStarted_) (void)undoFormEdit();
}
namespace {
bool readOnlyFindDatasheet(const QWidget& form) {
    if(!form.property("la_form_datasheet_active").toBool()||form.property("la_form_datasheet_editable").toBool())return false;
    const auto* grid=form.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    return grid&&grid->isVisible()&&dynamic_cast<const FormDatasheetModel*>(grid->model())&&!formDatasheetHasTransientEditor(*grid);
}
QString formFindType(int column,const QStringList& names,const QMap<QString,QString>& transport,
                     const QVector<QString>& projectedTypes,bool direct) {
    if(column<0||column>=names.size())return {};
    const auto name=names[column];
    if(!direct) {
        // Only the query executor's per-position physical type is proof for
        // ordinary projected text/number fields. Ambiguous names cannot
        // be assigned a type from a different projected column.
        if(std::count_if(names.cbegin(),names.cend(),[&](const auto& other){return other.compare(name,Qt::CaseInsensitive)==0;})!=1)return {};
    }
    return transport.value(name.toCaseFolded(),direct?QString{}:projectedTypes.value(column));
}
bool formCriteriaWindowReady(const linaccess::AccessFormLayout& layout,const QString& vba,const QString& filter,const QVariantMap& saved,qint64 schema) {
    const auto binding=layout.events.value("onfilter").trimmed();
    const bool handler=!binding.isEmpty()&&eventProcedure(binding)&&!vba.trimmed().isEmpty()&&
        linaccess::validateVbaProcedure(vba.toUtf8().toStdString(),"Form_Filter").status!=linaccess::VbaExecutionStatus::ProcedureMissing;
    return (binding.isEmpty()||handler)&&(handler||filter.trimmed().isEmpty()||
        (saved.value("filter").toString()==filter&&saved.value("source").toString()==layout.recordSource&&saved.value("schema").toLongLong()==schema));
}

}
void AccessFormPreview::openFindDialog(bool menuTarget,QLineEdit* normalEditor) {
    using linaccess::VbaRuntimeError;
    ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    if(layout_.kind!=linaccess::AccessDocumentKind::Form || (!directTable_&&(!readOnlyFindDatasheet(*this)||dirty_||insertionStarted_)) || !dataSourceAvailable_ || dataTruncated_)
        throw VbaRuntimeError(3251,"Die Suche ist für diese Datenquelle nicht verfügbar.");
    const QPointer<QLineEdit> requestedEditor=normalEditor;
    const auto requestedContext=normalEditor?normalFormSearchContext(normalEditor):QVariantMap{};
    if(normalEditor&&(activePreviewDocument()!=this||requestedContext.isEmpty()))
        throw VbaRuntimeError(2046,"The selected form field is no longer available");
    const auto requestedText=requestedEditor?requestedEditor->selectedText():QString{};
    QString activeSelectedText,activeSelectedControl;
    if(property("la_form_datasheet_active").toBool()&&!recordSelected_) {
        auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());
        auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
        auto* delegate=grid?dynamic_cast<FormDatasheetDelegate*>(grid->itemDelegate()):nullptr;
        if(grid&&editor&&model&&delegate&&grid->viewport()->isAncestorOf(editor)) {
            const auto cell=editor->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
            if(cell.isValid()&&cell.model()==model&&cell==grid->currentIndex()&&
               (model->isNewRow(cell.row())?0:cell.row()+1)==currentRecordIndex_) {
                activeSelectedControl=model->columnNames().value(cell.column());
                if(editor->echoMode()==QLineEdit::Normal)activeSelectedText=editor->selectedText();
                // Accept the ordinary field edit first, never force a
                // physical SaveRecord just to open Find. A refused edit
                // retains its real transient editor and no dialog opens.
                const QPointer<QTableView> sheet(grid);
                if(delegate->finishCellEditor(editor,grid)!=FormDatasheetDelegate::CellFinish::Accepted)return;
                if(!sheet||closed_||openCancelled_||!cell.isValid()||cell!=sheet->currentIndex())return;
            }
        }
    }
    if(!commitControls() || closed_ || openCancelled_) return;
    if(normalEditor&&(!requestedEditor||activePreviewDocument()!=this||normalFormSearchContext(requestedEditor)!=requestedContext))return;
    if(findDialog_ && findDialog_->isVisible()) { findDialog_->raise(); findDialog_->activateWindow(); return; }
    QStringList searchFields; QMap<QString,QString> typedHints;
    for(int col=0;col<dataColumns_.size();++col) {
        const auto& name=dataColumns_[col];
        const auto type=formFindType(col,dataColumns_,dataTypes_,dataColumnTypes_,directTable_);
        if(linaccess::nativeFindFieldKind(type)==linaccess::NativeFindFieldKind::Unsupported) continue;
        searchFields<<name;
        if(!linaccess::nativeFindTextType(type)) typedHints.insert(name,linaccess::nativeFindInputHint(type));
    }
    if(searchFields.isEmpty()) throw VbaRuntimeError(3251,"Keine durchsuchbaren Felder vorhanden.");
    QString initialField,initialText,initialControl;
    const QWidget* focus=requestedEditor?requestedEditor.data():QApplication::focusWidget();
    if(property("la_form_datasheet_active").toBool()&&!recordSelected_) {
        auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
        if(grid&&model&&grid->isVisible()&&(menuTarget||focus==grid||focus==grid->viewport())&&!formDatasheetHasTransientEditor(*grid)) {
            const auto selected=grid->currentIndex();
            if(selected.isValid()&&!grid->isColumnHidden(selected.column())&&
               (model->isNewRow(selected.row())?0:selected.row()+1)==currentRecordIndex_) {
                const auto name=model->columnNames().value(selected.column());
                for(const auto& control:layout_.controls) {
                    if(control.name!=name)continue;
                    const auto column=columnIndex(control.controlSource,dataColumns_);
                    if(column>=0&&searchFields.contains(dataColumns_[column])) {
                        initialField=dataColumns_[column];initialControl=control.name;
                        if(activeSelectedControl==control.name)initialText=activeSelectedText;
                    }
                    break;
                }
            }
        }
    }
    for(const auto& control:layout_.controls) {
        if(!initialField.isEmpty())break;
        auto* widget=controls_.value(control.name.toCaseFolded()).data(); const auto* combo=qobject_cast<QComboBox*>(widget);
        if(widget!=focus && (!combo || combo->lineEdit()!=focus)) continue;
        const auto column=columnIndex(control.controlSource,dataColumns_);
        if(column>=0 && searchFields.contains(dataColumns_[column])) {initialField=dataColumns_[column];initialControl=control.name;}
        if(const auto* line=qobject_cast<const QLineEdit*>(focus); line && line->echoMode()==QLineEdit::Normal) initialText=requestedEditor?requestedText:line->selectedText();
        break;
    }
    auto* dialog=new QDialog(this); findDialog_=dialog;
    dialog->setObjectName("access-find-dialog"); dialog->setWindowTitle("Suchen"); dialog->setAttribute(Qt::WA_DeleteOnClose);
    auto* box=new QVBoxLayout(dialog); auto* fields=new QFormLayout;
    auto* query=new QLineEdit(dialog); query->setMaxLength(std::numeric_limits<int>::max()); query->setText(initialText); query->setObjectName("access-find-text");
    auto* scope=new QComboBox(dialog); scope->setObjectName("access-find-field");
    if(typedHints.size()<searchFields.size()) scope->addItem("Alle Textfelder",QString{});
    for(const auto& name:searchFields) scope->addItem(name,name);
    if(!initialField.isEmpty()) scope->setCurrentIndex(scope->findData(initialField));
    auto* match=new QComboBox(dialog); match->setObjectName("access-find-match"); match->addItems({"Teil des Feldinhalts","Ganzes Feld","Feldanfang"});
    auto* sensitive=new QCheckBox("Groß-/Kleinschreibung beachten",dialog); sensitive->setObjectName("access-find-case");
    auto* direction=new QComboBox(dialog); direction->setObjectName("access-find-direction");
    direction->addItem("Alle Datensätze",2); direction->addItem("Nach unten",1); direction->addItem("Nach oben",0);
    fields->addRow("Suchen nach:",query); fields->addRow("Suchen in:",scope); fields->addRow("Vergleichen:",match);
    fields->addRow("Suchrichtung:",direction);
    box->addLayout(fields); box->addWidget(sensitive);
    auto* formatted=new QCheckBox("Formatierte Anzeige durchsuchen",dialog);formatted->setObjectName("access-find-formatted");formatted->setChecked(findState_.formatted);box->addWidget(formatted);
    auto* wildcards=new QCheckBox("Platzhalter verwenden (* ? # [ ])",dialog);wildcards->setObjectName("access-find-wildcards");wildcards->setChecked(findState_.wildcards);box->addWidget(wildcards);
    auto* hint=new QLabel(dialog); hint->setObjectName("access-find-hint"); hint->setWordWrap(true); box->addWidget(hint);
    const auto updateField=[scope,match,sensitive,hint,typedHints,formatted,wildcards] {
        const auto field=scope->currentData().toString(); const bool exact=!formatted->isChecked() && !wildcards->isChecked() && typedHints.contains(field);
        if(exact) match->setCurrentIndex(1);
        match->setEnabled(!exact); sensitive->setEnabled(!exact);
        hint->setText(wildcards->isChecked() ? QStringLiteral("Platzhalter: * beliebig, ? ein Zeichen, # Ziffer, [abc] Zeichenklasse.") : formatted->isChecked() ? QStringLiteral("Die Darstellung gebundener Textfelder wird wörtlich durchsucht.") : exact ? typedHints.value(field) : QStringLiteral("Text wird wörtlich gesucht."));
    };
    connect(wildcards,&QCheckBox::toggled,dialog,[updateField] {updateField();});
    connect(scope,&QComboBox::currentIndexChanged,dialog,[updateField](int) { updateField(); }); updateField();
    connect(formatted,&QCheckBox::toggled,dialog,[scope,updateField,hasText=typedHints.size()<searchFields.size()](bool checked) {int all=scope->findData(QString{});if(checked && all<0) {scope->insertItem(0,"Alle dargestellten Felder",QString{});all=0;}if(!checked && !hasText && all>=0) scope->removeItem(all);else if(all>=0) scope->setItemText(all,checked ? "Alle dargestellten Felder" : "Alle Textfelder");updateField();});
    auto* result=new QLabel(dialog); result->setObjectName("access-find-result"); result->setWordWrap(true); box->addWidget(result);
    auto* buttons=new QHBoxLayout; auto* next=new QPushButton("&Weitersuchen",dialog); next->setObjectName("access-find-next"); next->setDefault(true);
    auto* close=new QPushButton("&Schließen",dialog); close->setObjectName("access-find-close"); buttons->addWidget(next); buttons->addWidget(close); box->addLayout(buttons);
    next->setEnabled(!initialText.isEmpty()); connect(query,&QLineEdit::textChanged,next,[next](const QString& text) { next->setEnabled(!text.isEmpty()); });
    connect(close,&QPushButton::clicked,dialog,&QDialog::reject); connect(this,&QDialog::finished,dialog,&QDialog::reject);
    const QPointer<AccessFormPreview> self(this); const QPointer<QDialog> guarded(dialog);
    connect(next,&QPushButton::clicked,dialog,[self,guarded,query,scope,match,sensitive,direction,formatted,wildcards,initialField,initialControl,result] {
        if(!self || !guarded || self->closed_ || self->openCancelled_) return;
        try {
            const auto field=scope->currentData().toString();
            const auto type=formFindType(columnIndex(field,self->dataColumns_),self->dataColumns_,self->dataTypes_,self->dataColumnTypes_,self->directTable_);
            const auto blank=linaccess::nativeDialogBlankValue(query->text(),match->currentIndex(),formatted->isChecked(),wildcards->isChecked());
            auto sought=blank;
            if(!sought&&!formatted->isChecked() && !wildcards->isChecked() && !field.isEmpty() && !linaccess::nativeFindTextType(type)) sought=linaccess::nativeFindInput(query->text(),type);
            const auto text=sought&&!blank ? linaccess::nativeFindValueText(*sought) : query->text();
            const auto message=self->findNextRecord(text,field,match->currentIndex(),sensitive->isChecked(),0,false,direction->currentData().toInt(),sought,formatted->isChecked(),field==initialField ? initialControl : QString{},wildcards->isChecked());
            if(guarded) result->setText(message);
        } catch(const std::exception& error) { if(guarded) result->setText(QString::fromUtf8(error.what())); }
    });
    dialog->show(); dialog->activateWindow(); query->setFocus(); query->selectAll();
}
namespace {
struct FormBulkTextEdit {QVariant id;QString original,replaced;};
QVector<FormBulkTextEdit> checkedFormBulkPlan(const QVector<QVariantList>& rows,const QVector<QVariant>& identities,
    int sourceColumn,const linaccess::NativeTableFindArguments& arguments,const QString& replacement) {
    using linaccess::VbaRuntimeError;
    if(sourceColumn<0||identities.size()!=rows.size()||rows.size()>10000)
        throw VbaRuntimeError(3251,"Alle ersetzen überschreitet die native Datensatzgrenze.");
    QVector<FormBulkTextEdit> edits;qsizetype units=0;
    const auto sensitivity=arguments.sensitive?Qt::CaseSensitive:Qt::CaseInsensitive;
    (void)linaccess::replaceNativeText({},arguments.text,replacement,arguments.mode,sensitivity,true);
    for(int row=0;row<rows.size();++row) {
        const auto raw=rows[row].value(sourceColumn);
        if(raw.isNull())continue;
        const auto text=raw.toString();
        const auto output=linaccess::replaceNativeText(text,arguments.text,replacement,arguments.mode,sensitivity,true);
        if(!output.matched)continue;
        units+=text.size()+output.value.size();
        if(edits.size()>=1000||units>32*1024*1024||identities[row].isNull())
            throw VbaRuntimeError(3251,"Alle ersetzen überschreitet die native Änderungsgrenze.");
        edits.append({identities[row],text,output.value});
    }
    return edits;
}
}
void AccessFormPreview::openReplaceDialog(QLineEdit* normalEditor) {
    using linaccess::VbaRuntimeError;
    ++nativeExecutionDepth();const auto execution=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    if(!property("la_form_datasheet_active").toBool()) {
        if(layout_.kind!=linaccess::AccessDocumentKind::Form||!directTable_||!dataSourceAvailable_||dataTruncated_||
           !layout_.allowEdits||currentRecordIndex_<1||recordSelected_||!subforms_.isEmpty()||linkedSubform_)
            throw VbaRuntimeError(2046,"Ersetzen erfordert ein bearbeitbares gebundenes Formular.");
        QPointer<AccessFormPreview> self(this);
        const auto requestedContext=normalEditor?normalFormSearchContext(normalEditor):QVariantMap{};
        if(normalEditor&&(activePreviewDocument()!=this||requestedContext.isEmpty()))
            throw VbaRuntimeError(2046,"The selected form field is no longer available");
        QPointer<QLineEdit> focus=normalEditor?normalEditor:qobject_cast<QLineEdit*>(QApplication::focusWidget());
        const auto initialText=focus&&focus->echoMode()==QLineEdit::Normal?focus->selectedText():QString{};
        if(!commitControls()||closed_||openCancelled_)return;
        if(normalEditor&&(!focus||activePreviewDocument()!=this||normalFormSearchContext(focus)!=requestedContext))return;
        if(auto* existing=findChild<QDialog*>("access-form-replace-dialog",Qt::FindDirectChildrenOnly);existing&&existing->isVisible()) {
            if(existing->property("la_replace_view")=="form"){existing->raise();existing->activateWindow();return;}
            existing->reject();
        }
        QVector<QPair<QString,int>> fields;QMap<int,QString> names;
        int selected=-1;
        for(int i=0;i<layout_.controls.size();++i) {
            const auto& control=layout_.controls[i];
            auto* line=qobject_cast<QLineEdit*>(controls_.value(control.name.toCaseFolded()).data());
            const int col=columnIndex(control.controlSource,dataColumns_);
            if(control.type!="TextBox"||!control.visible||!line||!line->isVisibleTo(this)||!line->isEnabled()||line->isReadOnly()||
               line->echoMode()!=QLineEdit::Normal||!control.format.isEmpty()||!control.inputMask.isEmpty()||col<0||
               !linaccess::nativeFindTextType(dataTypes_.value(dataColumns_[col].toCaseFolded())))continue;
            fields.append({control.name,i});names.insert(i,control.name);
            if(line==focus)selected=i;
        }
        if(fields.isEmpty())throw VbaRuntimeError(2046,"Kein sichtbares bearbeitbares Textfeld.");
        const auto source=layout_.recordSource,table=physicalFormTable_;
        auto resolve=[self,names,source,table](int key)->QPointer<QLineEdit> {
            if(!self||self->closed_||self->openCancelled_||self->property("la_form_datasheet_active").toBool()||
               !self->directTable_||!self->dataSourceAvailable_||self->dataTruncated_||!self->layout_.allowEdits||
               self->layout_.recordSource!=source||self->physicalFormTable_!=table||self->currentRecordIndex_<1||
               self->recordSelected_||!self->subforms_.isEmpty()||self->linkedSubform_||!names.contains(key)||
               key<0||key>=self->layout_.controls.size())
                throw VbaRuntimeError(2046,"Kein bearbeitbares aktuelles Textfeld.");
            const auto& control=self->layout_.controls[key];
            auto* line=qobject_cast<QLineEdit*>(self->controls_.value(control.name.toCaseFolded()).data());
            const auto col=columnIndex(control.controlSource,self->dataColumns_);
            if(control.name!=names.value(key)||control.type!="TextBox"||!control.visible||!line||!line->isVisibleTo(self)||
               !line->isEnabled()||line->isReadOnly()||line->echoMode()!=QLineEdit::Normal||!control.format.isEmpty()||
               !control.inputMask.isEmpty()||col<0||!linaccess::nativeFindTextType(self->dataTypes_.value(self->dataColumns_[col].toCaseFolded())))
                throw VbaRuntimeError(2046,"Kein bearbeitbares aktuelles Textfeld.");
            return line;
        };
        auto fieldName=[self,resolve](int key)->QString {
            (void)resolve(key);
            const auto column=columnIndex(self->layout_.controls[key].controlSource,self->dataColumns_);
            return self->dataColumns_[column];
        };
        auto scopeFields=[fields,resolve,fieldName] {
            QStringList scope;
            for(const auto& item:fields) {
                (void)resolve(item.second);
                const auto field=fieldName(item.second);
                if(!scope.contains(field))scope.append(field);
            }
            return scope;
        };
        const auto initialIdentity=rowIds_.value(currentRecordIndex_-1);
        linaccess::NativeTableFindArguments initial;initial.column=selected>=0?selected:fields.front().second;
        if(selected>=0)initial.text=initialText;initial.mode=1;initial.direction=2;
        auto replaceOne=[self,resolve,fieldName,names](linaccess::NativeTableFindArguments args,QString replacement,bool bulk)->QString {
                if(!self)return {};
                ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                if((self->findingRecord_&&!bulk)||self->recordCommandRunning_||!self->commitControls())return "Ersetzen abgebrochen.";
                auto line=resolve(args.column);
                const auto field=fieldName(args.column),name=names.value(args.column);
                const auto identity=self->rowIds_.value(self->currentRecordIndex_-1);
                if(identity.isNull())throw VbaRuntimeError(2046,"Kein gespeicherter Datensatz.");
                const auto value=self->getFieldValue(name.toStdString());
                if(value.kind==linaccess::VbaValue::Kind::Null)return "Der aktuelle Feldwert stimmt nicht mit dem Suchwert überein.";
                const auto output=linaccess::replaceNativeText(QString::fromStdString(value.asText()),args.text,replacement,args.mode,
                    args.sensitive?Qt::CaseSensitive:Qt::CaseInsensitive,bulk);
                if(!output.matched)return "Der aktuelle Feldwert stimmt nicht mit dem Suchwert überein.";
                self->ensureWritableControl(name.toStdString());
                if(output.value.size()>line->maxLength())throw VbaRuntimeError(3251,"Ersatztext überschreitet Feldkapazität.");
                const auto binding=self->layout_.controls[args.column].onChange;
                if(line->text()!=output.value||line->property("la_null").toBool()) {
                    // Same native buffered TextBox user-edit phase used by
                    // Zoom and field shortcuts, not assignment to VBA Value.
                    self->rememberControlEdit(line);
                    if(!self->editOriginals_.contains(name))throw VbaRuntimeError(3251,"Feldänderung kann nicht gepuffert werden.");
                    clearDefaultError(line);self->bufferedTextControls_.insert(name);self->pendingControls_.insert(name);
                    {
                        QScopedValueRollback<bool> loading(self->loading_,true);
                        setText(line,output.value,false);line->setProperty("la_null",false);
                        line->setProperty("la_vba_kind",static_cast<int>(linaccess::VbaValue::Kind::Text));
                    }
                    self->markDirty(name,true);
                    if(!self||!line||self->closed_||self->openCancelled_||line->property("la_insert_rejected").toBool()||
                       !self->dispatchBufferedTextDirty(name,line))return "Feldänderung abgebrochen.";
                    self->refreshCalculatedControls();
                    if(!binding.isEmpty())(void)self->runControlBinding(name,"Change",binding);
                    if(!self||!line||self->closed_||self->openCancelled_||self->currentRecordIndex_<1||
                       self->rowIds_.value(self->currentRecordIndex_-1)!=identity||resolve(args.column)!=line)
                        throw VbaRuntimeError(2501,"Der Datensatz wurde während der Feldänderung geändert.");
                }
                if(!self->commitControl(name))return "Feldvalidierung abgebrochen.";
                if(!self||self->closed_||self->openCancelled_||self->currentRecordIndex_<1||
                   self->rowIds_.value(self->currentRecordIndex_-1)!=identity)
                    throw VbaRuntimeError(2501,"Der Datensatz wurde während der Feldvalidierung geändert.");
                (void)resolve(args.column);
                self->updateDirtyFromRecord();
                if(!self->saveRecord()||!self||self->closed_||self->openCancelled_)return "Speichern abgebrochen.";
                if(self->currentRecordIndex_<1||self->rowIds_.value(self->currentRecordIndex_-1)!=identity)
                    throw VbaRuntimeError(2501,"Der Datensatz wurde während des Speicherns geändert.");
                (void)resolve(args.column);
                self->findState_.text=args.text;self->findState_.field=field;self->findState_.mode=args.mode;
                self->findState_.sensitive=args.sensitive;self->findState_.direction=args.direction;
                self->findState_.formatted=false;self->findState_.wildcards=false;self->findState_.value.reset();
                self->setProperty("la_find_allowed_fields",QStringList{});self->setProperty("la_find_match_field",QVariant{});self->setProperty("la_find_match_id",QVariant{});
                self->findState_.formatControl.clear();self->findState_.advance=true;
                return "Feldwert ersetzt.";
        };
        auto eligibleBulk=[self] {
            if(!self||!self->directTable_||self->layout_.nativeQueryUpdateOnly||self->linkedSubform_||
               !self->subforms_.isEmpty()||!self->layout_.events.isEmpty()||self->layout_.timerInterval>0||
               self->filterOn_||self->physicalFormTable_.isEmpty()||
               self->layout_.recordSource.trimmed().compare(self->physicalFormTable_,Qt::CaseInsensitive)!=0)return false;
            for(const auto& c:self->layout_.controls)
                if(!c.onClick.isEmpty()||!c.onChange.isEmpty()||!c.onUndo.isEmpty()||!c.onDirty.isEmpty()||
                   !c.onGotFocus.isEmpty()||!c.onLostFocus.isEmpty()||!c.onExit.isEmpty()||!c.onEnter.isEmpty()||
                   !c.onNotInList.isEmpty()||!c.afterUpdate.isEmpty()||!c.beforeUpdate.isEmpty()||!c.onDblClick.isEmpty()||
                   !c.onKeyDown.isEmpty()||!c.onKeyPress.isEmpty()||!c.onKeyUp.isEmpty()||
                   !c.onMouseDown.isEmpty()||!c.onMouseUp.isEmpty()||!c.onMouseMove.isEmpty())return false;
            return true;
        };
        std::function<QString(linaccess::NativeTableFindArguments,QString)> replaceAll;
        if(eligibleBulk())replaceAll=[self,resolve,fieldName,names,replaceOne,eligibleBulk,scopeFields,fields](linaccess::NativeTableFindArguments args,QString replacement)->QString {
            if(!self)return {};
            ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
            if(self->findingRecord_||self->recordCommandRunning_||args.direction!=2||!eligibleBulk())
                throw VbaRuntimeError(3251,"Alle ersetzen erfordert ein direktes Formular ohne Ereignisbindungen oder Filter.");
            QScopedValueRollback<bool> replacing(self->findingRecord_,true);
            if(!self->commitControls()||!self->saveRecord()||!self||self->closed_||self->openCancelled_)
                return "Ersetzen abgebrochen.";
            const bool allScope=args.column<0;
            const auto scope=allScope?scopeFields():QStringList{};
            self->checkPhysicalRecordSource();
            const auto primary=self->db_.primaryIndex(self->physicalFormTable_);
            struct Planned {int column;int ordinal;FormBulkTextEdit edit;};
            QVector<Planned> edits;qsizetype units=0;QStringList included;QString field;
            for(const auto& entry:fields) {
                const int col=entry.second;if(!allScope&&col!=args.column)continue;
                (void)resolve(col);const auto name=fieldName(col);
                if(included.contains(name))continue;
                const int sourceColumn=columnIndex(name,self->dataColumns_);
                bool key=false;for(int i=0;i<primary.count();++i)key|=primary.fieldName(i).compare(name,Qt::CaseInsensitive)==0;
                if(sourceColumn<0||key) {
                    if(allScope)continue;
                    throw VbaRuntimeError(3251,"Alle ersetzen ist für Schlüsselfelder nicht verfügbar.");
                }
                field=name;included<<name;
                const auto plan=checkedFormBulkPlan(self->recordRows_,self->rowIds_,sourceColumn,args,replacement);
                for(const auto& edit:plan) {
                    units+=edit.original.size()+edit.replaced.size();
                    if(edits.size()>=1000||units>32*1024*1024)
                        throw VbaRuntimeError(3251,"Alle ersetzen überschreitet die native Änderungsgrenze.");
                    const auto ordinal=self->rowIds_.indexOf(edit.id);
                    if(ordinal<0)throw VbaRuntimeError(2501,"Der Datensatz ist nicht mehr verfügbar.");
                    edits.append({col,static_cast<int>(ordinal),edit});
                }
            }
            if(included.isEmpty())throw VbaRuntimeError(2046,"Kein bearbeitbares Textfeld.");
            std::stable_sort(edits.begin(),edits.end(),[](const auto& a,const auto& b){return a.ordinal<b.ordinal;});
            if(edits.isEmpty())return "Keine passenden Feldwerte gefunden.";
            const auto initialIdentity=self->rowIds_.value(self->currentRecordIndex_-1);
            int saved=0;
            const auto partial=[&saved]{return QString("%1 Feldwerte ersetzt; Ersetzen abgebrochen.").arg(saved);};
            for(const auto& planned:edits) {
                const auto& edit=planned.edit;
                if(!self||!eligibleBulk()||self->closed_||self->openCancelled_)return partial();
                const auto position=self->rowIds_.indexOf(edit.id);
                if(position<0)return partial();
                self->selectRecord(static_cast<int>(position+1));
                if(!self||self->closed_||self->openCancelled_||self->currentRecordIndex_<1||
                   self->rowIds_.value(self->currentRecordIndex_-1)!=edit.id)return partial();
                try {
                    (void)resolve(planned.column);
                    const auto value=self->getFieldValue(names.value(planned.column).toStdString());
                    if(value.kind==linaccess::VbaValue::Kind::Null||QString::fromStdString(value.asText())!=edit.original)
                        return partial();
                    auto fieldArgs=args;fieldArgs.column=planned.column;
                    if(replaceOne(fieldArgs,replacement,true)!=QStringLiteral("Feldwert ersetzt."))return partial();
                } catch(const VbaRuntimeError&) {return partial();}
                ++saved;
            }
            if(self) {
                const auto position=self->rowIds_.indexOf(initialIdentity);
                if(position>=0)self->selectRecord(static_cast<int>(position+1));
                self->findState_.text=args.text;self->findState_.field=allScope?QString{}:field;self->findState_.mode=args.mode;
                self->findState_.sensitive=args.sensitive;self->findState_.direction=args.direction;
                self->findState_.formatted=false;self->findState_.wildcards=false;self->findState_.value.reset();
                self->setProperty("la_find_allowed_fields",scope);self->setProperty("la_find_match_field",QVariant{});self->setProperty("la_find_match_id",QVariant{});
                self->findState_.formatControl.clear();self->findState_.advance=false;
            }
            return QString("%1 Feldwerte ersetzt und gespeichert.").arg(saved);
        };
        auto* dialog=linaccess::nativeTableFindDialog(this,fields,{},initial,
            [self,fieldName,scopeFields](linaccess::NativeTableFindArguments args)->QString {
                if(!self)return {};
                if(args.column<0)
                    return self->findNextRecord(args.text,{},args.mode,args.sensitive,0,false,args.direction,{},false,{},false,scopeFields());
                return self->findNextRecord(args.text,fieldName(args.column),args.mode,args.sensitive,0,false,args.direction);
            },
            [self,replaceOne,scopeFields,fieldName,fields,initial,initialIdentity](linaccess::NativeTableFindArguments args,QString replacement)->QString {
                if(!self)return {};
                if(args.column>=0)return replaceOne(std::move(args),std::move(replacement),false);
                const auto scope=scopeFields();
                const auto identity=self->rowIds_.value(self->currentRecordIndex_-1);
                const auto match=self->property("la_find_match_field").toString();
                if(!identity.isNull()&&identity==self->property("la_find_match_id")&&scope==self->property("la_find_allowed_fields").toStringList()&&
                   self->findState_.text==args.text&&self->findState_.mode==args.mode&&self->findState_.sensitive==args.sensitive&&scope.contains(match)) {
                    for(const auto& entry:fields)if(fieldName(entry.second)==match){args.column=entry.second;break;}
                } else if(!identity.isNull()&&identity==initialIdentity)args.column=initial.column;
                if(args.column<0)return "Zuerst einen Treffer suchen.";
                const auto selectedField=fieldName(args.column);
                const auto result=replaceOne(args,replacement,false);
                if(self&&result==QStringLiteral("Feldwert ersetzt.")) {
                    self->findState_.field.clear();
                    self->setProperty("la_find_allowed_fields",scope);
                    self->setProperty("la_find_match_field",selectedField);
                    self->setProperty("la_find_match_id",identity);
                }
                return result;
            },std::move(replaceAll),true);
        if(dialog){dialog->setObjectName("access-form-replace-dialog");dialog->setProperty("la_replace_view","form");connect(this,&QDialog::finished,dialog,&QDialog::reject);}
        return;
    }
    if(layout_.kind!=linaccess::AccessDocumentKind::Form||!directTable_||!dataSourceAvailable_||dataTruncated_||
       !property("la_form_datasheet_active").toBool()||!formDatasheetEditableCurrent()||currentRecordIndex_<1||recordSelected_)
        throw VbaRuntimeError(2046,"Ersetzen erfordert ein bearbeitbares Formular-Datenblatt.");
    QPointer<QTableView> grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    QPointer<FormDatasheetModel> model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
    if(!grid||!model||!grid->isVisible())throw VbaRuntimeError(2046,"Kein bearbeitbares Datenblatt.");
    QString initialText;
    if(auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());editor&&grid->viewport()->isAncestorOf(editor)) {
        auto* delegate=dynamic_cast<FormDatasheetDelegate*>(grid->itemDelegate());
        const auto cell=editor->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
        if(!delegate||!cell.isValid()||cell!=grid->currentIndex())throw VbaRuntimeError(2046,"Kein bearbeitbares aktuelles Feld.");
        if(editor->echoMode()==QLineEdit::Normal)initialText=editor->selectedText();
        if(delegate->finishCellEditor(editor,grid)!=FormDatasheetDelegate::CellFinish::Accepted)return;
    }
    if(!commitControls()||closed_||openCancelled_||!grid||!model||grid->model()!=model||formDatasheetHasTransientEditor(*grid))return;
    if(auto* existing=findChild<QDialog*>("access-form-replace-dialog",Qt::FindDirectChildrenOnly);existing&&existing->isVisible()) {
        if(existing->property("la_replace_view")=="datasheet"){existing->raise();existing->activateWindow();return;}
        existing->reject();
    }
    QVector<QPair<QString,int>> fields;QMap<int,QString> names;
    for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
        const int col=grid->horizontalHeader()->logicalIndex(visual);
        if(col<0||grid->isColumnHidden(col))continue;
        const auto cell=model->index(currentRecordIndex_-1,col);
        if(!model->plainTextColumn(cell)||!(cell.flags()&Qt::ItemIsEditable))continue;
        fields.append({model->headerData(col,Qt::Horizontal,Qt::DisplayRole).toString(),col});
        names.insert(col,model->columnNames().value(col));
    }
    if(fields.isEmpty())throw VbaRuntimeError(2046,"Kein sichtbares bearbeitbares Textfeld.");
    const auto source=layout_.recordSource,table=physicalFormTable_;
    const QPointer<AccessFormPreview> self(this);
    auto resolve=[self,grid,model,names,source,table](int col)->QModelIndex {
        if(!self||!grid||!model||self->closed_||self->openCancelled_||self->layout_.recordSource!=source||
           self->physicalFormTable_!=table||!self->property("la_form_datasheet_active").toBool()||
           !self->formDatasheetEditableCurrent()||self->recordSelected_||self->currentRecordIndex_<1||
           grid->model()!=model||!grid->isVisible()||!names.contains(col)||grid->isColumnHidden(col)||
           model->columnNames().value(col)!=names.value(col)||formDatasheetHasTransientEditor(*grid))
            throw VbaRuntimeError(2046,"Kein bearbeitbares aktuelles Textfeld.");
        const auto cell=model->index(self->currentRecordIndex_-1,col);
        if(!model->plainTextColumn(cell)||!(cell.flags()&Qt::ItemIsEditable))
            throw VbaRuntimeError(2046,"Kein bearbeitbares aktuelles Textfeld.");
        return cell;
    };
    auto fieldName=[self,names](int col)->QString {
        if(!self||!names.contains(col))throw VbaRuntimeError(2046,"Kein bearbeitbares Textfeld.");
        for(const auto& control:self->layout_.controls)
            if(control.name==names.value(col)) {
                const auto index=columnIndex(control.controlSource,self->dataColumns_);
                if(index>=0&&linaccess::nativeFindTextType(self->dataTypes_.value(self->dataColumns_[index].toCaseFolded())))return self->dataColumns_[index];
            }
        throw VbaRuntimeError(3265,"Textfeld nicht mehr verfügbar.");
    };
    auto scopeFields=[fields,resolve,fieldName] {
        QStringList scope;
        for(const auto& item:fields) {
            (void)resolve(item.second);
            const auto field=fieldName(item.second);
            if(!scope.contains(field))scope.append(field);
        }
        return scope;
    };
    linaccess::NativeTableFindArguments initial;
    initial.column=names.contains(grid->currentIndex().column())?grid->currentIndex().column():fields.front().second;
    initial.text=initialText;initial.mode=1;initial.direction=2;
    auto* dialog=linaccess::nativeTableFindDialog(this,fields,{},initial,
        [self,resolve,fieldName,scopeFields](linaccess::NativeTableFindArguments arguments)->QString {
            if(!self)return {};
            if(arguments.column<0)
                return self->findNextRecord(arguments.text,{},arguments.mode,arguments.sensitive,0,false,arguments.direction,{},false,{},false,scopeFields());
            (void)resolve(arguments.column);
            const auto field=fieldName(arguments.column);
            return self->findNextRecord(arguments.text,field,arguments.mode,arguments.sensitive,0,false,arguments.direction);
        },
        [self,grid,model,resolve,fieldName,scopeFields](linaccess::NativeTableFindArguments arguments,QString replacement)->QString {
            if(!self||!grid||!model)return {};
            ++nativeExecutionDepth();const auto execution=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
            if(self->findingRecord_||self->recordCommandRunning_||!self->commitControls())return "Ersetzen abgebrochen.";
            const bool allScope=arguments.column<0;
            if(allScope)arguments.column=grid->currentIndex().column();
            const auto cell=resolve(arguments.column);
            const auto field=fieldName(arguments.column);
            const auto scope=allScope?scopeFields():QStringList{};
            const auto identity=self->rowIds_.value(cell.row());
            if(identity.isNull())throw VbaRuntimeError(2046,"Kein gespeicherter Datensatz.");
            auto current=model->rawValue(cell.row(),cell.column());
            if(current.isNull())return "Der aktuelle Feldwert stimmt nicht mit dem Suchwert überein.";
            const auto output=linaccess::replaceNativeText(current.toString(),arguments.text,replacement,arguments.mode,
                arguments.sensitive?Qt::CaseSensitive:Qt::CaseInsensitive,false);
            if(!output.matched)return "Der aktuelle Feldwert stimmt nicht mit dem Suchwert überein.";
            if(!model->setData(cell,output.value,Qt::EditRole)||!self||!grid||!model)
                return "Feldänderung abgebrochen.";
            if(!self->saveRecord()||!self||self->closed_||self->openCancelled_)
                return "Speichern abgebrochen.";
            if(self->currentRecordIndex_<1||self->rowIds_.value(self->currentRecordIndex_-1)!=identity)
                throw VbaRuntimeError(2501,"Der Datensatz wurde während des Speicherns geändert.");
            const auto selected=resolve(arguments.column);
            if(grid->selectionModel()) {
                const QSignalBlocker blocked(grid->selectionModel());
                grid->selectionModel()->setCurrentIndex(selected,QItemSelectionModel::ClearAndSelect);
                grid->scrollTo(selected);
            }
            self->syncFormDatasheetSelection();
            self->setProperty("la_find_allowed_fields",scope);
            self->setProperty("la_find_match_field",allScope?QVariant(field):QVariant{});
            self->setProperty("la_find_match_id",allScope?identity:QVariant{});
            self->findState_.text=arguments.text;self->findState_.field=allScope?QString{}:field;self->findState_.mode=arguments.mode;
            self->findState_.sensitive=arguments.sensitive;self->findState_.direction=arguments.direction;
            self->findState_.formatted=false;self->findState_.wildcards=false;self->findState_.value.reset();
            self->findState_.formatControl.clear();self->findState_.advance=true;
            return "Feldwert ersetzt.";
        },
        [self,grid,model,resolve,fieldName,scopeFields,fields](linaccess::NativeTableFindArguments arguments,QString replacement)->QString {
            if(!self||!grid||!model)return {};
            ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
            if(self->findingRecord_||self->recordCommandRunning_||arguments.direction!=2||
               self->layout_.nativeQueryUpdateOnly||self->linkedSubform_||!self->subforms_.isEmpty()||
               !self->layout_.events.isEmpty()||self->physicalFormTable_.isEmpty()||
               self->layout_.recordSource.trimmed().compare(self->physicalFormTable_,Qt::CaseInsensitive)!=0)
                throw VbaRuntimeError(3251,"Alle ersetzen erfordert ein direktes bearbeitbares Tabellenformular.");
            QScopedValueRollback<bool> replacing(self->findingRecord_,true);
            if(!self->commitControls()||!self->saveRecord()||!self||self->closed_||self->openCancelled_)
                return "Ersetzen abgebrochen.";
            const bool allScope=arguments.column<0;
            const auto scope=allScope?scopeFields():QStringList{};
            const int restoreColumn=allScope?grid->currentIndex().column():arguments.column;
            self->checkPhysicalRecordSource();
            const auto primary=self->db_.primaryIndex(self->physicalFormTable_);
            struct Planned {int column;int ordinal;FormBulkTextEdit edit;};
            QVector<Planned> edits;qsizetype units=0;QStringList included;QString field;
            for(const auto& entry:fields) {
                const int col=entry.second;if(!allScope&&col!=arguments.column)continue;
                (void)resolve(col);const auto name=fieldName(col);
                if(included.contains(name))continue;
                const int sourceColumn=columnIndex(name,self->dataColumns_);
                bool key=false;for(int i=0;i<primary.count();++i)key|=primary.fieldName(i).compare(name,Qt::CaseInsensitive)==0;
                if(sourceColumn<0||key) {
                    if(allScope)continue;
                    throw VbaRuntimeError(3251,"Alle ersetzen ist für Schlüsselfelder nicht verfügbar.");
                }
                field=name;included<<name;
                const auto plan=checkedFormBulkPlan(self->recordRows_,self->rowIds_,sourceColumn,arguments,replacement);
                for(const auto& edit:plan) {
                    units+=edit.original.size()+edit.replaced.size();
                    if(edits.size()>=1000||units>32*1024*1024)
                        throw VbaRuntimeError(3251,"Alle ersetzen überschreitet die native Änderungsgrenze.");
                    const auto ordinal=self->rowIds_.indexOf(edit.id);
                    if(ordinal<0)throw VbaRuntimeError(2501,"Der Datensatz ist nicht mehr verfügbar.");
                    edits.append({col,static_cast<int>(ordinal),edit});
                }
            }
            if(included.isEmpty())throw VbaRuntimeError(2046,"Kein bearbeitbares Textfeld.");
            std::stable_sort(edits.begin(),edits.end(),[](const auto& a,const auto& b){return a.ordinal<b.ordinal;});
            if(edits.isEmpty())return "Keine passenden Feldwerte gefunden.";
            const auto initialIdentity=self->rowIds_.value(self->currentRecordIndex_-1);
            int saved=0;
            const auto partial=[&saved]{return QString("%1 Feldwerte ersetzt; Ersetzen abgebrochen.").arg(saved);};
            for(const auto& planned:edits) {
                const auto& edit=planned.edit;
                if(!self||!grid||!model||self->closed_||self->openCancelled_)return partial();
                const auto position=self->rowIds_.indexOf(edit.id);
                if(position<0)return partial();
                self->selectRecord(position+1);
                if(!self||!grid||!model||self->closed_||self->openCancelled_||self->currentRecordIndex_<1||
                   self->rowIds_.value(self->currentRecordIndex_-1)!=edit.id)return partial();
                QModelIndex target;
                try {target=resolve(planned.column);}catch(const VbaRuntimeError&){return partial();}
                const auto actual=model->rawValue(target.row(),target.column());
                if(actual.isNull()||actual.toString()!=edit.original)return partial();
                if(grid->selectionModel()) {const QSignalBlocker blocked(grid->selectionModel());grid->selectionModel()->setCurrentIndex(target,QItemSelectionModel::ClearAndSelect);}
                self->syncFormDatasheetSelection();
                if(!model->setData(target,edit.replaced,Qt::EditRole)||!self||!grid||!model||
                   self->currentRecordIndex_<1||self->rowIds_.value(self->currentRecordIndex_-1)!=edit.id)return partial();
                if(!self->saveRecord())return partial();
                ++saved;
                if(!self||self->closed_||self->openCancelled_||self->currentRecordIndex_<1||self->rowIds_.value(self->currentRecordIndex_-1)!=edit.id)return partial();
            }
            // Restore the ordinary selected physical record only on full
            // success. On refusal leave the actual failed correction draft
            // visible and report the already saved changes without replay.
            const auto initialPosition=self->rowIds_.indexOf(initialIdentity);
            if(initialPosition>=0) {
                self->selectRecord(initialPosition+1);
                if(self&&grid&&model&&self->currentRecordIndex_>0&&self->rowIds_.value(self->currentRecordIndex_-1)==initialIdentity) {
                    const auto selected=model->index(self->currentRecordIndex_-1,restoreColumn);
                    if(selected.isValid()&&!grid->isColumnHidden(selected.column())&&grid->selectionModel()) {
                        const QSignalBlocker blocked(grid->selectionModel());
                        grid->selectionModel()->setCurrentIndex(selected,QItemSelectionModel::ClearAndSelect);
                        grid->scrollTo(selected);
                    }
                    self->syncFormDatasheetSelection();
                }
            }
            if(self) {
                self->setProperty("la_find_allowed_fields",scope);self->setProperty("la_find_match_field",QVariant{});self->setProperty("la_find_match_id",QVariant{});
                self->findState_.text=arguments.text;self->findState_.field=allScope?QString{}:field;self->findState_.mode=arguments.mode;
                self->findState_.sensitive=arguments.sensitive;self->findState_.direction=arguments.direction;
                self->findState_.formatted=false;self->findState_.wildcards=false;self->findState_.value.reset();
                self->findState_.formatControl.clear();self->findState_.advance=false;
            }
            return QString("%1 Feldwerte ersetzt und gespeichert.").arg(saved);
        },true);
    if(dialog){dialog->setObjectName("access-form-replace-dialog");dialog->setProperty("la_replace_view","datasheet");connect(this,&QDialog::finished,dialog,&QDialog::reject);}
}
QString AccessFormPreview::findNextRecord(QString text,QString field,int mode,bool caseSensitive,int origin,bool requireValidation,int direction,std::optional<linaccess::VbaValue> sought,bool formatted,QString formatControl,bool wildcards,QStringList allowedFields) {
    using linaccess::VbaRuntimeError;
    ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    if(closed_ || openCancelled_ || layout_.kind!=linaccess::AccessDocumentKind::Form || (!directTable_&&(!readOnlyFindDatasheet(*this)||dirty_||insertionStarted_)) || !dataSourceAvailable_ || dataTruncated_)
        throw VbaRuntimeError(3251,"Die Suche ist für diese Datenquelle nicht verfügbar.");
    if(!allowedFields.isEmpty()&&(!field.isEmpty()||formatted||wildcards||sought))
        throw VbaRuntimeError(3251,"Scoped Find requires literal visible text fields.");
    if(origin<0 || origin>2 || direction<0 || direction>2) throw VbaRuntimeError(5,"Ungültiger Suchbeginn oder Suchrichtung.");
    if(formatted && (text.size()>16*1024*1024 || text.contains(QChar(0)) || !text.isValidUtf16())) throw VbaRuntimeError(3251,"Formatted search text is not representable");
    if(formatted && sought) throw VbaRuntimeError(3251,"Formatted search requires literal String input");
    if(wildcards) {if(sought) throw VbaRuntimeError(3251,"Wildcard search requires literal String input");(void)linaccess::nativeFindTextMatches({},text,mode,caseSensitive,true);}
    if(sought) {
        sought=linaccess::normalizeNativeFindValue(*sought);
        if(mode!=1) throw VbaRuntimeError(3251,"Typed FindRecord requires whole-field matching");
    }
    if(findingRecord_) throw VbaRuntimeError(3251,"Eine Suche wird bereits ausgeführt.");
    QScopedValueRollback<bool> searching(findingRecord_,true);
    const QPointer<AccessFormPreview> self(this); auto* search=&findState_;
    if(self->recordCommandRunning_ || self->dataTruncated_) throw VbaRuntimeError(3251,"Die Suche ist während dieses Vorgangs nicht verfügbar.");
    if(text.isEmpty()) throw VbaRuntimeError(2046,"Keine vorherige Suche vorhanden.");
    if(!self->commitControls() || !self || self->closed_ || self->openCancelled_) {
        if(requireValidation) throw VbaRuntimeError(2501,"FindRecord validation cancelled");
        return "Suche durch Formularvalidierung abgebrochen.";
    }
    if(search->text!=text || search->field!=field || search->mode!=mode || search->sensitive!=caseSensitive || search->direction!=direction || search->formatted!=formatted || search->wildcards!=wildcards || search->formatControl!=formatControl || !linaccess::sameNativeFindValue(search->value,sought) || self->property("la_find_allowed_fields").toStringList()!=allowedFields) {
        search->text=text; search->field=field; search->mode=mode; search->sensitive=caseSensitive; search->direction=direction; search->value=sought;search->formatted=formatted;search->wildcards=wildcards;search->formatControl=formatControl;search->advance=false;
        self->setProperty("la_find_allowed_fields",allowedFields);
        self->setProperty("la_find_match_field",QVariant{});
        self->setProperty("la_find_match_id",QVariant{});
    }
    QVector<int> columns,echoes,decimalPlaces,displayColumns;QStringList masks,controls;QVector<bool> precise;
    QPointer<FormDatasheetModel> displayed;
    if(formatted&&self->property("la_form_datasheet_active").toBool()) {
        auto* grid=self->findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        if(grid&&grid->isVisible()&&!formDatasheetHasTransientEditor(*grid)) {
            displayed=dynamic_cast<FormDatasheetModel*>(grid->model());
            if(displayed) {
                const auto names=displayed->columnNames();
                for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
                    const int col=grid->horizontalHeader()->logicalIndex(visual);
                    if(col<0||col>=names.size()||grid->isColumnHidden(col))continue;
                    const auto definition=std::find_if(self->layout_.controls.cbegin(),self->layout_.controls.cend(),[&](const auto& c){
                        return c.name==names[col]&&c.type=="TextBox"&&(formatControl.isEmpty()||c.name.compare(formatControl,Qt::CaseInsensitive)==0);
                    });
                    if(definition==self->layout_.controls.cend())continue;
                    const int column=columnIndex(definition->controlSource,self->dataColumns_);
                    if(column<0||(!field.isEmpty()&&self->dataColumns_[column].compare(field,Qt::CaseInsensitive)!=0)||
                       linaccess::nativeFindFieldKind(formFindType(column,self->dataColumns_,self->dataTypes_,self->dataColumnTypes_,self->directTable_))==linaccess::NativeFindFieldKind::Unsupported)continue;
                    columns<<column;displayColumns<<col;controls<<definition->name;
                }
            }
        }
    }
    if(formatted&&!displayed) {
        for(const auto& control:self->layout_.controls) {
            const int column=columnIndex(control.controlSource,self->dataColumns_);const auto widget=self->controls_.value(control.name.toCaseFolded());
            if(control.type!="TextBox" || !control.visible || !widget || !widget->isVisibleTo(self.data()) || !qobject_cast<QLineEdit*>(widget.data()) || column<0 || (!field.isEmpty() && self->dataColumns_[column].compare(field,Qt::CaseInsensitive)!=0) || (!formatControl.isEmpty() && control.name.compare(formatControl,Qt::CaseInsensitive)!=0)) continue;
            if(linaccess::nativeFindFieldKind(formFindType(column,self->dataColumns_,self->dataTypes_,self->dataColumnTypes_,self->directTable_))==linaccess::NativeFindFieldKind::Unsupported) continue;
            columns<<column;masks<<control.format;decimalPlaces<<control.decimalPlaces;controls<<control.name;precise<<widget->property("la_format_ever_set").toBool();echoes<<qobject_cast<QLineEdit*>(widget.data())->echoMode();
        }
    } else if(!formatted) for(int column=0;column<self->dataColumns_.size();++column) {
        const auto& name=self->dataColumns_[column];const auto type=formFindType(column,self->dataColumns_,self->dataTypes_,self->dataColumnTypes_,self->directTable_);
        if((field.isEmpty() || name.compare(field,Qt::CaseInsensitive)==0) && (sought ? linaccess::nativeFindSupports(*sought,type)&&(!linaccess::nativeBlankFindValue(*sought)||!field.isEmpty()||linaccess::nativeFindTextType(type)) : linaccess::nativeFindTextType(type))) columns<<column;
    }
    if(!allowedFields.isEmpty()) {
        QSet<int> visibleNow;
        if(self->property("la_form_datasheet_active").toBool()) {
            auto* grid=self->findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
            auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
            if(grid&&model&&grid->isVisible()) {
                const auto names=model->columnNames();
                const int row=self->currentRecordIndex_>0?self->currentRecordIndex_-1:self->recordRows_.size();
                for(int col=0;col<names.size();++col) {
                    const auto cell=model->index(row,col);
                    if(grid->isColumnHidden(col)||!model->plainTextColumn(cell)||!(cell.flags()&Qt::ItemIsEditable))continue;
                    for(const auto& control:self->layout_.controls)
                        if(control.name==names[col]) {visibleNow.insert(columnIndex(control.controlSource,self->dataColumns_));break;}
                }
            }
        } else {
            for(const auto& control:self->layout_.controls) {
                auto* line=qobject_cast<QLineEdit*>(self->controls_.value(control.name.toCaseFolded()).data());
                if(control.type=="TextBox"&&control.visible&&line&&line->isVisibleTo(self)&&line->isEnabled()&&!line->isReadOnly()&&
                   line->echoMode()==QLineEdit::Normal&&control.format.isEmpty()&&control.inputMask.isEmpty())
                    visibleNow.insert(columnIndex(control.controlSource,self->dataColumns_));
            }
        }
        QVector<int> visible;
        for(const auto& name:allowedFields) {
            const int column=columnIndex(name,self->dataColumns_);
            if(visibleNow.contains(column)&&columns.contains(column)&&!visible.contains(column))visible.append(column);
        }
        columns=std::move(visible);
        if(direction==0)std::reverse(columns.begin(),columns.end());
    }
    if(columns.isEmpty()) throw VbaRuntimeError(3265,"Das Suchfeld ist nicht mehr verfügbar.");
    if(!self->directTable_&&(!readOnlyFindDatasheet(*self)||self->dirty_||self->insertionStarted_))
        throw VbaRuntimeError(3251,"Read-only FindRecord projection changed");
    const bool virtualRow=self->directTable_&&self->currentRecordIndex_==0 && self->layout_.allowAdditions;
    const int count=self->recordRows_.size()+(virtualRow ? 1 : 0);
    if(!count) { return "Keine Datensätze vorhanden."; }
    const int current=self->currentRecordIndex_>0 ? self->currentRecordIndex_-1 : virtualRow ? count-1 : 0;
    const int step=direction==0 ? -1 : 1;
    int previousChoice=-1;
    if(!allowedFields.isEmpty()&&origin==0&&search->advance&&self->currentRecordIndex_>0&&
       !self->rowIds_.value(current).isNull()&&self->property("la_find_match_id")==self->rowIds_.value(current)) {
        previousChoice=columns.indexOf(columnIndex(self->property("la_find_match_field").toString(),self->dataColumns_));
    }
    const int start=origin==1 ? 0 : current+((origin==2 || (search->advance&&previousChoice<0)) ? step : 0);
    const int rowLimit=count+(previousChoice>=0&&direction==2?1:0);
    if((formatted || wildcards) && static_cast<qint64>(count)*columns.size()>1000000) throw VbaRuntimeError(3251,"Formatted search exceeds its native cell bound");
    QElapsedTimer clock;clock.start();
    int found=-1;QString foundField,foundControl;
    for(int offset=0;offset<rowLimit && found<0;++offset) {
        if((formatted || wildcards) && clock.hasExpired(5000)) throw VbaRuntimeError(3035,"Formatted search exceeds its native time bound");
        const qint64 candidateRow=static_cast<qint64>(start)+static_cast<qint64>(step)*offset;
        if(direction!=2 && (candidateRow<0 || candidateRow>=count)) break;
        const int row=static_cast<int>((candidateRow%count+count)%count);
        const int first=offset==0&&previousChoice>=0?previousChoice+1:0;
        const int last=offset==count&&previousChoice>=0?previousChoice+1:columns.size();
        for(int selection=first;selection<last;++selection) {
            if((formatted || wildcards) && clock.hasExpired(5000)) throw VbaRuntimeError(3035,"Formatted search exceeds its native time bound");
            const auto column=columns[selection];
            QVariant value=row<self->recordRows_.size() ? self->recordRows_[row][column] : QVariant{};
            std::optional<linaccess::VbaValue> editedValue;
            if(row==current && (self->dirty_ || virtualRow)) {
                for(const auto& control:self->layout_.controls) {
                    if(control.type=="ListBox" && control.multiSelect) continue;
                    if(columnIndex(control.controlSource,self->dataColumns_)!=column || (formatted && control.name!=controls[selection])) continue;
                    const auto pending=self->getFieldValue(control.name.toStdString()); editedValue=pending;
                    value=pending.kind==linaccess::VbaValue::Kind::Null ? QVariant{} : QVariant(QString::fromStdString(pending.asText())); break;
                }
            }
            if(sought&&linaccess::nativeBlankFindValue(*sought)) {
                const bool matches=editedValue?linaccess::nativeFindEqual(*editedValue,*sought):linaccess::nativeBlankFindMatches(value,*sought);
                if(matches){found=row;foundField=self->dataColumns_[column];break;}
                continue;
            }
            if((value.isNull()&&!formatted) || (value.metaType().id()==QMetaType::QByteArray && formFindType(column,self->dataColumns_,self->dataTypes_,self->dataColumnTypes_,self->directTable_)!="DECIMAL_EXACT")) continue;
            auto candidate=value.toString();
            if(formatted&&displayed) {
                // Search what the native datasource actually renders in
                // this visible field, not its hidden Form View widget or
                // an independently reconstructed numeric format.
                const auto cell=displayed->index(row,displayColumns[selection]);
                if(!cell.isValid())continue;
                candidate=displayed->data(cell,Qt::DisplayRole).toString();
                if(value.isNull()&&candidate.isEmpty())continue;
            } else if(formatted) {
                const auto type=formFindType(column,self->dataColumns_,self->dataTypes_,self->dataColumnTypes_,self->directTable_);const auto actual=editedValue ? *editedValue : linaccess::qtFieldValue(value,type);
                if(actual.kind==linaccess::VbaValue::Kind::Null) {
                    const auto literal=linaccess::accessExplicitNullDisplay(masks[selection].toStdString());
                    if(!literal||literal->empty())continue;
                    candidate=QString::fromStdString(*literal);
                } else candidate=!masks[selection].isEmpty() ? QString::fromStdString(linaccess::formatAccessTableNumber(actual,masks[selection].toStdString(),decimalPlaces[selection]).asText()) : precise[selection] && actual.kind==linaccess::VbaValue::Kind::Number ? QString::number(actual.number,'g',std::numeric_limits<double>::max_digits10) : linaccess::qtFieldText(editedValue ? self->boundFieldSqlValue(actual,self->dataColumns_[column],type) : value,type);
            }
            if(formatted) {
                if(candidate.contains(QChar(0)) || !candidate.isValidUtf16()) throw VbaRuntimeError(3251,"Formatted search cell is not representable");
                if(!displayed) {
                    if(echoes[selection]==QLineEdit::NoEcho) candidate.clear();
                    else if(echoes[selection]!=QLineEdit::Normal) candidate=QString(candidate.size(),QChar('*'));
                }
            }
            const auto cs=caseSensitive ? Qt::CaseSensitive : Qt::CaseInsensitive;
            bool matches=false;
            if(sought) {
                const auto typed=editedValue ? *editedValue : linaccess::qtFieldValue(value,formFindType(column,self->dataColumns_,self->dataTypes_,self->dataColumnTypes_,self->directTable_));
                matches=typed.kind!=linaccess::VbaValue::Kind::Null && linaccess::nativeFindEqual(linaccess::normalizeNativeFindValue(typed),*sought);
            } else matches=linaccess::nativeFindTextMatches(candidate,text,mode,caseSensitive,wildcards);
            if(matches) { found=row;foundField=self->dataColumns_[column];if(formatted)foundControl=controls[selection];break; }
        }
    }
    if(found<0) { return "Keine Übereinstimmung gefunden."; }
    if(found!=current&&!self->directTable_) {
        // A read-only query has no writable physical row id. Its real
        // loaded DAO snapshot has opaque per-row bookmarks instead. Reuse
        // the existing checked bookmark navigation rather than treating an
        // ordinal as a database key or fabricating a writable record.
        try {
            const auto snapshot=self->recordsetSnapshot();
            const auto bookmark=linaccess::daoBookmarkAt(snapshot,found);
            self->selectStoredBookmark(bookmark);
            if(!self||self->closed_||self->openCancelled_||self->dirty_||
               self->recordsetSnapshot()!=snapshot||self->currentRecordIndex_!=found+1)
                throw VbaRuntimeError(2501,"FindRecord snapshot target changed");
        } catch(const VbaRuntimeError&) {
            if(requireValidation)throw;
            return "Suche durch Formularnavigation abgebrochen.";
        }
    } else if(found!=current) {
        const auto id=self->rowIds_[found];
        if(!self->saveRecord() || !self || self->closed_ || self->openCancelled_) {
            if(requireValidation) throw VbaRuntimeError(2501,"FindRecord record save cancelled");
            return "Suche durch Formularvalidierung abgebrochen.";
        }
        const auto position=self->rowIds_.indexOf(id);
        if(position<0) {
            if(requireValidation) throw VbaRuntimeError(2501,"FindRecord target no longer available");
            return "Gefundener Datensatz ist nicht mehr verfügbar.";
        }
        self->selectRecord(position+1);
        if(!self || self->closed_ || self->currentRecordIndex_<1 || self->rowIds_.value(self->currentRecordIndex_-1)!=id) {
            if(requireValidation) throw VbaRuntimeError(2501,"FindRecord navigation cancelled by form event");
            return "Suche durch Formularereignis abgebrochen.";
        }
    }
    // Select the actual matching visible bound column, not merely its row.
    // The modeless Find dialog keeps keyboard focus and hidden fields are
    // never made visible as a side effect of a search.
    if(self->property("la_form_datasheet_active").toBool()) {
        auto* grid=self->findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
        if(grid&&model&&grid->isVisible()&&grid->selectionModel()&&!formDatasheetHasTransientEditor(*grid)) {
            const auto names=model->columnNames();
            const auto row=self->currentRecordIndex_==0?static_cast<int>(self->recordRows_.size()):self->currentRecordIndex_-1;
            const int fieldIndex=columnIndex(foundField,self->dataColumns_);
            for(int col=0;col<names.size()&&fieldIndex>=0;++col) {
                if(grid->isColumnHidden(col))continue;
                const auto control=std::find_if(self->layout_.controls.cbegin(),self->layout_.controls.cend(),[&](const auto& c) {
                    return c.name==names[col]&&(foundControl.isEmpty()||foundControl==c.name)&&
                        columnIndex(c.controlSource,self->dataColumns_)==fieldIndex;
                });
                if(control==self->layout_.controls.cend())continue;
                const auto cell=model->index(row,col);
                if(cell.isValid()) {
                    self->clearRecordSelection();
                    const QSignalBlocker blocked(grid->selectionModel());
                    grid->selectionModel()->setCurrentIndex(cell,QItemSelectionModel::ClearAndSelect);
                    grid->scrollTo(cell);
                }
                break;
            }
            self->syncFormDatasheetSelection();
        }
    }
    if(!allowedFields.isEmpty()&&!self->property("la_form_datasheet_active").toBool()) {
        for(const auto& control:self->layout_.controls) {
            auto* line=qobject_cast<QLineEdit*>(self->controls_.value(control.name.toCaseFolded()).data());
            const auto index=columnIndex(control.controlSource,self->dataColumns_);
            if(control.type!="TextBox"||!control.visible||!line||!line->isVisibleTo(self)||!line->isEnabled()||line->isReadOnly()||
               line->echoMode()!=QLineEdit::Normal||!control.format.isEmpty()||!control.inputMask.isEmpty()||index<0||
               self->dataColumns_[index].compare(foundField,Qt::CaseInsensitive)!=0)continue;
            const auto start=mode==1?0:line->text().indexOf(text,0,caseSensitive?Qt::CaseSensitive:Qt::CaseInsensitive);
            if(start>=0)line->setSelection(start,mode==1?line->text().size():text.size());
            break;
        }
    }
    if(!allowedFields.isEmpty()) {
        self->setProperty("la_find_match_field",foundField);
        self->setProperty("la_find_match_id",self->rowIds_.value(self->currentRecordIndex_-1));
    }
    search->advance=true;
    return self->currentRecordIndex_==0 ? "Aktueller neuer Datensatz gefunden." : QString("Datensatz %1 gefunden.").arg(self->currentRecordIndex_);
}
void AccessFormPreview::repeatFind(bool requireValidation) {
    ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    if(requireValidation && QApplication::activeModalWidget() && QApplication::activeModalWidget()!=window())throw linaccess::VbaRuntimeError(2046,"FindNext is blocked by a modal window");
    if(findState_.text.isEmpty()) throw linaccess::VbaRuntimeError(2046,"Keine vorherige Suche vorhanden.");
    const auto message=findNextRecord(findState_.text,findState_.field,findState_.mode,findState_.sensitive,0,requireValidation,findState_.direction,findState_.value,findState_.formatted,findState_.formatControl,findState_.wildcards,property("la_find_allowed_fields").toStringList());
    if(status_) status_->setText(message);
    if(findDialog_) if(auto* result=findDialog_->findChild<QLabel*>("access-find-result")) result->setText(message);
}
bool AccessFormPreview::zoomFocusedText() {
    ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    if(property("la_form_datasheet_active").toBool()&&!recordSelected_&&!closed_&&!closing_&&!openCancelled_&&!loading_&&!navigating_) {
        auto* focus=QApplication::focusWidget();
        QPointer<QTableView> grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        if(grid&&grid->isVisible())if(auto* editor=qobject_cast<QLineEdit*>(focus);editor&&grid->viewport()->isAncestorOf(editor)) {
            const auto target=editor->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
            auto* delegate=dynamic_cast<FormDatasheetDelegate*>(grid->itemDelegate());
            if(delegate&&target.isValid()&&currentRecordIndex_>0&&target.row()==currentRecordIndex_-1)
                return delegate->zoomCellEditor(editor,grid);
        }
        if(grid&&grid->isVisible()&&(focus==grid||focus==grid->viewport())&&!formDatasheetHasTransientEditor(*grid)) {
            QPointer<FormDatasheetModel> model=dynamic_cast<FormDatasheetModel*>(grid->model());
            const QPersistentModelIndex target(grid->currentIndex());
            if(!model||!target.isValid()||!model->plainTextColumn(target)||currentRecordIndex_<1||target.row()!=currentRecordIndex_-1||!dataSourceAvailable_)return false;
            if(auto* modal=QApplication::activeModalWidget();modal&&modal!=window()&&!modal->isAncestorOf(grid))return false;
            const auto field=model->columnNames().value(target.column());
            const auto original=model->rawValue(target.row(),target.column());
            if(!original.isNull()&&original.metaType().id()!=QMetaType::QString)return false;
            const bool readOnly=!(model->flags(target)&Qt::ItemIsEditable);
            const auto record=currentRecordIndex_;const auto identity=directTable_?rowIds_.value(record-1):QVariant{};
            if(directTable_&&identity.isNull())return false;
            const QPointer<AccessFormPreview> self(this);
            const auto result=linaccess::nativeCellZoom(grid,original.toString(),readOnly);
            if(!result||readOnly||(!result->modified&&result->text==original.toString()))return true;
            if(!self||!grid||!model||!target.isValid()||grid->model()!=model||grid->currentIndex()!=target||
               !property("la_form_datasheet_active").toBool()||closed_||closing_||openCancelled_||loading_||navigating_||
               currentRecordIndex_!=record||(directTable_&&rowIds_.value(record-1)!=identity)||
               model->columnNames().value(target.column())!=field||model->rawValue(target.row(),target.column())!=original||
               !(model->flags(target)&Qt::ItemIsEditable)||formDatasheetHasTransientEditor(*grid))
                throw linaccess::VbaRuntimeError(2501,"Datasheet Zoom target changed");
            // Use the ordinary form datasheet cell conversion, validation
            // and bound-record draft. Never create a second writer.
            if(!model->setData(target,result->text,Qt::EditRole))
                throw linaccess::VbaRuntimeError(2501,"Datasheet Zoom edit cancelled");
            return true;
        }
    }
    QPointer<QLineEdit> line=qobject_cast<QLineEdit*>(QApplication::focusWidget());
    const linaccess::AccessVisualControl* selected=nullptr;
    for(const auto& control:layout_.controls)
        if(line && controls_.value(control.name.toCaseFolded())==line) { selected=&control; break; }
    if(!selected || selected->type!="TextBox" || !line->isEnabled()) return false;
    if(auto* modal=QApplication::activeModalWidget(); modal && modal!=window() && !modal->isAncestorOf(line)) return false;
    const auto name=selected->name,binding=selected->onChange;
    const auto original=line->text(); const bool readOnly=line->isReadOnly();
    const auto previousZoom=line->property("la_native_zoom_open"); line->setProperty("la_native_zoom_open",true);
    const auto zoomScope=qScopeGuard([line,previousZoom] { if(line) line->setProperty("la_native_zoom_open",previousZoom); });
    const auto result=linaccess::nativeCellZoom(line,original,readOnly);
    if(!result || !line || closed_ || openCancelled_ || readOnly || line->isReadOnly() || !line->isEnabled()) return true;
    if(result->text==original && !result->modified) return true;
    ensureWritableControl(name.toStdString());
    if(result->text.size()>line->maxLength()) throw linaccess::VbaRuntimeError(3251,"Zoom text exceeds the native editor capacity");
    rememberControlEdit(line);
    if(!editOriginals_.contains(name)) throw linaccess::VbaRuntimeError(3251,"Zoom text cannot be buffered safely");
    clearDefaultError(line); bufferedTextControls_.insert(name); pendingControls_.insert(name);
    {
        QScopedValueRollback<bool> loading(loading_,true);
        setText(line,result->text,false); line->setProperty("la_null",false);
        line->setProperty("la_vba_kind",static_cast<int>(linaccess::VbaValue::Kind::Text));
    }
    // The modal editor was opened from this exact focused text box.
    // On asynchronous window backends Qt may not restore native focus
    // until after these synchronous edit events have finished.
    const auto previousApplying=line->property("la_native_zoom_applying");
    line->setProperty("la_native_zoom_applying",true);
    const auto applyingScope=qScopeGuard([line,previousApplying] { if(line) line->setProperty("la_native_zoom_applying",previousApplying); });
    markDirty(name,true);
    if(closed_ || openCancelled_ || line->property("la_insert_rejected").toBool() || !dispatchBufferedTextDirty(name,line)) return true;
    refreshCalculatedControls();
    if(!binding.isEmpty()) (void)runControlBinding(name,"Change",binding);
    return true;
}
void AccessFormPreview::printCurrentDocument() {
    if(closed_ || openCancelled_ || printingDocument_ || !isActiveWindow()) return;
    if(window()!=this) { if(status_) status_->setText("Der Druckkontext eingebetteter Formulare ist noch nicht implementiert."); return; }
    if(auto* modal=QApplication::activeModalWidget();modal && modal!=this) return;
    ++nativeExecutionDepth();
    const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    QScopedValueRollback<bool> printing(printingDocument_,true);
    try {
        if(layout_.kind==linaccess::AccessDocumentKind::Form && !commitControls()) return;
        if(closed_ || openCancelled_ || !isActiveWindow()) return;
        showDocumentPrintDialog();
    } catch(const std::exception& error) { if(status_) status_->setText(QString::fromUtf8(error.what())); }
}
bool AccessFormPreview::applyFormFieldShortcut(QLineEdit* line,bool insertFieldDefault,bool sheetCell,bool rollbackOnRejected) {
    ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
    const linaccess::AccessVisualControl* selected=nullptr;
    for(const auto& control:layout_.controls)
        if(line && controls_.value(control.name.toCaseFolded())==line) { selected=&control; break; }
    if(!selected || selected->type!="TextBox" || layout_.kind!=linaccess::AccessDocumentKind::Form
        || !directTable_ || !dataSourceAvailable_ || line->isReadOnly() || !line->isEnabled())
        throw linaccess::VbaRuntimeError(2046,insertFieldDefault?"Inserting the control default is unavailable":"Copying the previous field is unavailable");
    if(auto* modal=QApplication::activeModalWidget(); modal && modal!=window() && !modal->isAncestorOf(line)) return false;
    ensureWritableControl(selected->name.toStdString());
    const auto column=columnIndex(selected->controlSource,dataColumns_);
    if(column<0)throw linaccess::VbaRuntimeError(2046,"No bound field is available");
    QVariant value;
    if(insertFieldDefault) {
        if(selected->defaultValue.trimmed().isEmpty()) {
            if(physicalFormTable_.isEmpty()||layout_.nativeQueryUpdateOnly||linkedSubform_||layout_.recordSource.trimmed().compare(physicalFormTable_,Qt::CaseInsensitive)!=0)
                throw linaccess::VbaRuntimeError(2046,"No explicit control default is available on this source");
            checkPhysicalRecordSource();
            const auto initial=linaccess::nativeTableExplicitFieldDefault(db_,physicalFormTable_,dataColumns_[column]);
            if(!initial)throw linaccess::VbaRuntimeError(2046,"No explicit table field default is available");
            value=*initial;
        } else {
            // Only the existing pure control-default expression
            // evaluator is used; external references are not guessed.
            const auto initial=linaccess::nativeControlDefaultLiteral(selected->defaultValue);
            value=boundFieldSqlValue(initial,dataColumns_[column],dataTypes_.value(dataColumns_[column].toCaseFolded()));
        }
    } else {
        const auto row=currentRecordIndex_>0 ? currentRecordIndex_-2 : recordRows_.size()-1;
        if(row<0||row>=recordRows_.size())throw linaccess::VbaRuntimeError(2046,"No previous bound field is available");
        value=recordRows_[row][column];
    }
    if(value.metaType().id()==QMetaType::QByteArray) throw linaccess::VbaRuntimeError(3251,"Copying binary fields is not implemented");
    const auto text=linaccess::qtFieldText(value,dataTypes_.value(dataColumns_[column].toCaseFolded())); const bool null=value.isNull();
    if(text.size()>line->maxLength()) throw linaccess::VbaRuntimeError(3251,"Previous field exceeds the native editor capacity");
    if(line->text()==text && line->property("la_null").toBool()==null) {
        if(sheetCell&&pendingControls_.contains(selected->name)) {
            const bool committed=commitControl(selected->name);if(committed)updateDirtyFromRecord();
            else if(rollbackOnRejected&&pendingControls_.contains(selected->name))(void)undoControlEdit(selected->name);
            refreshFormDatasheet();if(!committed)return false;
        }
        return true;
    }
    const auto name=selected->name,binding=selected->onChange;
    rememberControlEdit(line);
    if(!editOriginals_.contains(name)) throw linaccess::VbaRuntimeError(3251,"Current field value cannot be buffered safely");
    clearDefaultError(line);
    bufferedTextControls_.insert(name); pendingControls_.insert(name);
    {
        QScopedValueRollback<bool> loading(loading_,true);
        setText(line,text,null); line->setProperty("la_null",null);
        line->setProperty("la_vba_kind",static_cast<int>(null ? linaccess::VbaValue::Kind::Null : linaccess::VbaValue::Kind::Text));
    }
    markDirty(name,true);
    if(closed_ || openCancelled_ || line->property("la_insert_rejected").toBool() || !dispatchBufferedTextDirty(name,line)) return false;
    refreshCalculatedControls();
    if(!binding.isEmpty()) (void)runControlBinding(name,"Change",binding);
    // Datasheet field shortcuts validate the chosen bound draft;
    // record saving remains separate. The active transient editor
    // is updated only after the actual field accepts its value.
    if(sheetCell&&!closed_&&!openCancelled_) {
        const bool committed=commitControl(name);if(committed)updateDirtyFromRecord();
        else if(rollbackOnRejected&&pendingControls_.contains(name))(void)undoControlEdit(name);
        refreshFormDatasheet();if(!committed)return false;
    }
    return !closed_&&!openCancelled_;
}
bool AccessFormPreview::handleDocumentKey(QKeyEvent* event) {
    if (closed_ || openCancelled_) return false;
    const auto modifiers=event->modifiers() & ~Qt::KeypadModifier;
    try {
        if(event->key()==Qt::Key_F6 && (modifiers==Qt::ControlModifier || modifiers==(Qt::ControlModifier|Qt::ShiftModifier))) {
            QWidget* owner=nullptr;
            for(auto* ancestor=parentWidget();ancestor;ancestor=ancestor->parentWidget())
                if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
            if(!owner) return false;
            cycleProjectDocuments(db_,owner,modifiers.testFlag(Qt::ShiftModifier),dynamic_cast<AccessFormPreview*>(window()));
            return true;
        }
        const char* projectCommand=nullptr;
        if(event->key()==Qt::Key_F11 && modifiers==Qt::NoModifier) projectCommand="focusDatabaseWindow";
        else if(event->key()==Qt::Key_O && modifiers==Qt::ControlModifier) projectCommand="chooseDatabase";
        else if(event->key()==Qt::Key_N && modifiers==Qt::ControlModifier) projectCommand="newDatabase";
        if(projectCommand) {
            if(isModal() || QApplication::activeModalWidget()) return true;
            QWidget* owner=nullptr;
            for(auto* ancestor=parentWidget();ancestor;ancestor=ancestor->parentWidget())
                if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
            if(!owner || owner->metaObject()->indexOfMethod((QByteArray(projectCommand)+"()").constData())<0) return false;
            if(event->key()!=Qt::Key_F11 && nativeExecutionDepth()!=0)
                throw linaccess::VbaRuntimeError(3251,"Project switching from executing native code is not implemented");
            ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
            if(!commitControls() || closed_ || openCancelled_) return true;
            (void)QMetaObject::invokeMethod(owner,projectCommand,Qt::DirectConnection);
            return true;
        }
        if(event->key()==Qt::Key_S&&modifiers==Qt::ControlModifier&&property("la_native_layout_revision").isValid()) {
            saveFormDatasheetLayout();return true;
        }
        if(event->key()==Qt::Key_P && modifiers==Qt::ControlModifier && layout_.kind==linaccess::AccessDocumentKind::Form) {
            printCurrentDocument(); return true;
        }
        if ((event->key()==Qt::Key_PageDown || event->key()==Qt::Key_PageUp) && modifiers==Qt::ControlModifier) {
            (void)dispatchPreviewDocumentCommand(*this,"runcommand",{linaccess::VbaValue::integer(event->key()==Qt::Key_PageDown ? 65 : 66)});
            return true;
        }
        if (event->key()==Qt::Key_F4 && modifiers==Qt::ShiftModifier) { repeatFind(); return true; }
        if (event->key()==Qt::Key_F && modifiers==Qt::ControlModifier) { openFindDialog(); return true; }
        if (event->key()==Qt::Key_H && modifiers==Qt::ControlModifier) { openReplaceDialog(); return true; }
        if (event->key()==Qt::Key_C && modifiers==Qt::ControlModifier && recordSelected_) {
            (void)dispatchPreviewDocumentCommand(*this,"runcommand",{linaccess::VbaValue::numeric(190)}); return true;
        }
        if ((event->key()==Qt::Key_Plus && (modifiers==Qt::ControlModifier || modifiers==(Qt::ControlModifier|Qt::ShiftModifier)))
            || (event->key()==Qt::Key_Equal && modifiers==(Qt::ControlModifier|Qt::ShiftModifier))) {
            (void)dispatchPreviewDocumentCommand(*this,"runcommand",{linaccess::VbaValue::numeric(28)}); return true;
        }
        if (event->key()==Qt::Key_Minus && modifiers==Qt::ControlModifier) {
            (void)dispatchPreviewDocumentCommand(*this,"runcommand",{linaccess::VbaValue::numeric(223)}); return true;
        }
        if(event->key()==Qt::Key_F2 && modifiers==Qt::ShiftModifier) return zoomFocusedText();
        const bool normalNewline=[&]{
            if(modifiers!=Qt::NoModifier||(event->key()!=Qt::Key_Return&&event->key()!=Qt::Key_Enter))return false;
            auto* line=qobject_cast<QLineEdit*>(QApplication::focusWidget());
            for(const auto& control:layout_.controls)if(line&&control.type=="TextBox"&&controls_.value(control.name.toCaseFolded())==line)return control.enterKeyBehavior;
            return false;
        }();
        if((event->key()==Qt::Key_Return||event->key()==Qt::Key_Enter)&&(modifiers==Qt::ControlModifier||normalNewline)) {
            ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
            auto* line=qobject_cast<QLineEdit*>(QApplication::focusWidget());
            const linaccess::AccessVisualControl* selected=nullptr;
            for(const auto& control:layout_.controls)
                if(line && controls_.value(control.name.toCaseFolded())==line) { selected=&control; break; }
            if(!selected||selected->type!="TextBox"||layout_.kind!=linaccess::AccessDocumentKind::Form||
               line->isReadOnly()||!line->isEnabled()||!selected->inputMask.isEmpty()||!selected->format.isEmpty())return true;
            if(auto* modal=QApplication::activeModalWidget();modal&&modal!=window()&&!modal->isAncestorOf(line))return true;
            const auto column=columnIndex(selected->controlSource,dataColumns_);
            if(column<0)return true;
            const auto type=dataTypes_.value(dataColumns_[column].toCaseFolded()).toUpper();
            if(type!="TEXT"&&!type.startsWith("VARCHAR")&&!type.startsWith("CHAR")&&type!="CLOB")return true;
            ensureWritableControl(selected->name.toStdString());
            if(line->text().size()-line->selectedText().size()+2>line->maxLength())
                throw linaccess::VbaRuntimeError(3251,"Newline exceeds the native editor capacity");
            rememberControlEdit(line);
            if(!editOriginals_.contains(selected->name))throw linaccess::VbaRuntimeError(3251,"Newline cannot be buffered safely");
            bufferedTextControls_.insert(selected->name);pendingControls_.insert(selected->name);
            line->insert(QStringLiteral("\r\n"));return true;
        }
        if(const auto clockText=linaccess::nativeClockKeyText(*event)) {
            ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
            auto* line=qobject_cast<QLineEdit*>(QApplication::focusWidget());
            const linaccess::AccessVisualControl* selected=nullptr;
            for(const auto& control:layout_.controls)
                if(line && controls_.value(control.name.toCaseFolded())==line) { selected=&control; break; }
            if(!selected || selected->type!="TextBox" || layout_.kind!=linaccess::AccessDocumentKind::Form
                || line->isReadOnly() || !line->isEnabled()) throw linaccess::VbaRuntimeError(2046,"Clock insertion is unavailable");
            if(auto* modal=QApplication::activeModalWidget(); modal && modal!=window() && !modal->isAncestorOf(line)) return true;
            ensureWritableControl(selected->name.toStdString());
            const auto& text=*clockText;
            if(line->text().size()-line->selectedText().size()+text.size()>line->maxLength())
                throw linaccess::VbaRuntimeError(3251,"Clock text exceeds the native editor capacity");
            rememberControlEdit(line);
            if(!editOriginals_.contains(selected->name)) throw linaccess::VbaRuntimeError(3251,"Clock insertion cannot be buffered safely");
            bufferedTextControls_.insert(selected->name); pendingControls_.insert(selected->name);
            line->insert(text);
            return true;
        }
        const bool insertFieldDefault=event->key()==Qt::Key_Space&&modifiers==(Qt::ControlModifier|Qt::AltModifier);
        if ((event->key()==Qt::Key_Apostrophe && modifiers==Qt::ControlModifier)||insertFieldDefault) {
            auto* focus=QApplication::focusWidget();
            auto* line=qobject_cast<QLineEdit*>(focus);
            bool sheetCell=false;
            if(property("la_form_datasheet_active").toBool()&&!recordSelected_) {
                auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
                if(grid&&grid->isVisible()&&(focus==grid||focus==grid->viewport())&&!formDatasheetHasTransientEditor(*grid)) {
                    const auto cell=grid->currentIndex();auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());
                    if(!model||!cell.isValid()||!(model->flags(cell)&Qt::ItemIsEditable)||
                       (model->isNewRow(cell.row())?0:cell.row()+1)!=currentRecordIndex_)
                        throw linaccess::VbaRuntimeError(2046,"Copying the previous datasheet field is unavailable");
                    const auto name=model->columnNames().value(cell.column());
                    line=qobject_cast<QLineEdit*>(controls_.value(name.toCaseFolded()).data());
                    sheetCell=true;
                }
            }
            (void)applyFormFieldShortcut(line,insertFieldDefault,sheetCell);return true;
        }
        if (event->key()==Qt::Key_Delete && modifiers==Qt::NoModifier && recordSelected_) {
            (void)dispatchPreviewDocumentCommand(*this,"runcommand",{linaccess::VbaValue::numeric(223)}); return true;
        }
        if (event->key()==Qt::Key_Escape && modifiers==Qt::NoModifier) {
            if (layout_.kind==linaccess::AccessDocumentKind::Report) { (void)close(); return true; }
            for (const auto& definition:layout_.controls) {
                auto* button=qobject_cast<QPushButton*>(controls_.value(definition.name.toCaseFolded()).data());
                if(definition.type!="CommandButton" || !button || !button->property("la_access_cancel").toBool() || !button->isVisible() || !button->isEnabled()) continue;
                const QPointer<QPushButton> guarded=button;
                auto* focus=QApplication::focusWidget();
                for(const auto& control:layout_.controls)
                    if(control.type=="TextBox" && controls_.value(control.name.toCaseFolded()).data()==focus) { (void)undoControlEdit(control.name); break; }
                if(guarded && !closed_ && !openCancelled_) guarded->click();
                return true;
            }
            undoKeyboardEdit();
            return true;
        }
        if ((event->key()==Qt::Key_Return || event->key()==Qt::Key_Enter) && modifiers==Qt::ShiftModifier) {
            QPointer<QTableView> sheet;
            QString field;QVariant identity;const int record=currentRecordIndex_;
            if(property("la_form_datasheet_active").toBool()&&record>0&&directTable_) {
                auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
                auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
                if(grid&&model&&grid->currentIndex().isValid()&&grid->currentIndex().row()==record-1&&
                   (QApplication::focusWidget()==grid||QApplication::focusWidget()==grid->viewport())) {
                    sheet=grid;field=model->columnNames().value(grid->currentIndex().column());identity=rowIds_.value(record-1);
                }
            }
            if(!saveRecord()){if(status_)status_->setText("Speichern abgebrochen");return true;}
            // Saving a physical existing row may refresh the grid model.
            // Re-select the exact accepted row and field only after proof.
            if(sheet&&!identity.isNull()&&!field.isEmpty()&&!closed_&&!openCancelled_&&property("la_form_datasheet_active").toBool()&&
               currentRecordIndex_>0&&rowIds_.value(currentRecordIndex_-1)==identity) {
                if(auto* model=dynamic_cast<FormDatasheetModel*>(sheet->model())) {
                    const auto cell=model->index(currentRecordIndex_-1,model->columnNames().indexOf(field));
                    if(cell.isValid()&&sheet->selectionModel()) {
                        const QSignalBlocker blocked(sheet->selectionModel());sheet->selectionModel()->setCurrentIndex(cell,QItemSelectionModel::ClearAndSelect);
                    }
                }
                syncFormDatasheetSelection();sheet->setFocus(Qt::OtherFocusReason);
            }
            return true;
        }
        if (event->key()==Qt::Key_F9 && modifiers==Qt::ShiftModifier) {
            (void)makePreviewFormObject(*this)->member("Requery",{}); return true;
        }
        if (event->key()==Qt::Key_F9 && modifiers==Qt::NoModifier) {
            ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
            requeryFocusedListControl();
            if(!closed_ && !openCancelled_) refreshCalculatedControls();
            return true;
        }
        if ((event->key()==Qt::Key_W || event->key()==Qt::Key_F4) && modifiers==Qt::ControlModifier) {
            (void)window()->close(); return true;
        }
        if (event->key()==Qt::Key_F2 && modifiers==Qt::NoModifier) {
            auto* line=qobject_cast<QLineEdit*>(QApplication::focusWidget());
            if (line && isAncestorOf(line)) {
                if (line->hasSelectedText()) line->setCursorPosition(line->text().size()); else line->selectAll();
                return true;
            }
        }
        if ((event->key()==Qt::Key_Return || event->key()==Qt::Key_Enter) && modifiers==Qt::NoModifier) {
            auto* focus=QApplication::focusWidget();
            if (auto* button=qobject_cast<QPushButton*>(focus); button && isAncestorOf(button)) { button->click(); return true; }
            if (!commitControls()) return true;
            for (const auto& control:layout_.controls) {
                auto* button=qobject_cast<QPushButton*>(controls_.value(control.name.toCaseFolded()).data());
                if (control.type=="CommandButton" && button && button->isDefault() && button->isEnabled() && button->isVisible()) {
                    button->click(); return true;
                }
            }
            (void)focusNextPrevChild(true); return true;
        }
    } catch (const std::exception& error) { if (status_) status_->setText(QString::fromUtf8(error.what())); return true; }
    return false;
}
bool AccessFormPreview::ownsKeyboardFocus() const {
    const auto* focus=QApplication::focusWidget();
    for (auto* ancestor=focus;ancestor;ancestor=ancestor->parentWidget())
        if (auto* document=dynamic_cast<const AccessFormPreview*>(ancestor)) {
            if (document!=this) return true; // Embedded documents dispatch their own events.
            break;
        }
    for (const auto& widget : controls_) {
        const auto* combo=qobject_cast<QComboBox*>(widget.data());
        if (widget && (widget==focus || (combo && combo->lineEdit()==focus))) return true;
    }
    return false;
}
bool AccessFormPreview::dispatchKeyboardEvent(QObject* watched,QKeyEvent* event) {
    if (deliveringKeyReplacement_ || !opened_ || closed_ || layout_.kind!=linaccess::AccessDocumentKind::Form) return false;
    if (event->type()==QEvent::KeyRelease && event->isAutoRepeat()) return false;
    const linaccess::AccessVisualControl* control=nullptr;
    for (const auto& definition : layout_.controls) {
        const auto widget=controls_.value(definition.name.toCaseFolded());
        const auto* combo=qobject_cast<QComboBox*>(widget.data());
        if (widget && (widget==watched || (combo && combo->lineEdit()==watched))) { control=&definition; break; }
    }
    const auto virtualKey=[&]() -> std::optional<int> {
        const auto key=event->key();
        if ((key>=Qt::Key_A && key<=Qt::Key_Z) || (key>=Qt::Key_0 && key<=Qt::Key_9) || key==Qt::Key_Space) return key;
        if (key>=Qt::Key_F1 && key<=Qt::Key_F24) return 112+key-Qt::Key_F1;
        static const QMap<int,int> codes{{Qt::Key_Backspace,8},{Qt::Key_Tab,9},{Qt::Key_Backtab,9},{Qt::Key_Return,13},{Qt::Key_Enter,13},
            {Qt::Key_Shift,16},{Qt::Key_Control,17},{Qt::Key_Alt,18},{Qt::Key_Pause,19},{Qt::Key_CapsLock,20},{Qt::Key_Escape,27},
            {Qt::Key_PageUp,33},{Qt::Key_PageDown,34},{Qt::Key_End,35},{Qt::Key_Home,36},{Qt::Key_Left,37},{Qt::Key_Up,38},
            {Qt::Key_Right,39},{Qt::Key_Down,40},{Qt::Key_Insert,45},{Qt::Key_Delete,46},{Qt::Key_NumLock,144},{Qt::Key_ScrollLock,145},
            {Qt::Key_Semicolon,186},{Qt::Key_Colon,186},{Qt::Key_Equal,187},{Qt::Key_Plus,187},{Qt::Key_Comma,188},
            {Qt::Key_Minus,189},{Qt::Key_Period,190},{Qt::Key_Slash,191},{Qt::Key_Question,191},{Qt::Key_QuoteLeft,192},
            {Qt::Key_BracketLeft,219},{Qt::Key_Backslash,220},{Qt::Key_BracketRight,221},{Qt::Key_Apostrophe,222}};
        const auto found=codes.constFind(key);
        return found==codes.cend() ? std::nullopt : std::optional<int>(*found);
    };
    const int shift=(event->modifiers().testFlag(Qt::ShiftModifier) ? 1 : 0)
        | (event->modifiers().testFlag(Qt::ControlModifier) ? 2 : 0) | (event->modifiers().testFlag(Qt::AltModifier) ? 4 : 0);
    const auto dispatch=[&](const QString& suffix,int code,bool character) {
        std::vector<linaccess::VbaValue> arguments{linaccess::VbaValue::numeric(code)};
        if (!character) arguments.push_back(linaccess::VbaValue::numeric(shift));
        const auto invoke=[&](bool form) {
            const auto binding=form ? layout_.events.value(("on"+suffix).toCaseFolded()) : !control ? QString{}
                : suffix=="KeyDown" ? control->onKeyDown : suffix=="KeyUp" ? control->onKeyUp : control->onKeyPress;
            if (binding.isEmpty()) return;
            if (!eventProcedure(binding)) throw linaccess::VbaRuntimeError(3251,"Keyboard macro/function bindings unsupported");
            const auto handler=form ? "Form_"+suffix : controlEventPrefix(control->name)+"_"+suffix;
            const auto result=executeProcedure(handler,arguments);
            eventResults_.insert(form ? ("On"+suffix).toCaseFolded() : ("control:"+control->name+":"+suffix).toCaseFolded(),result);
            if (failed(result)) throw linaccess::VbaRuntimeError(result.errorNumber ? result.errorNumber : 3251,"Keyboard handler failed");
        };
        if (layout_.keyPreview) { invoke(true); if (!closed_ && arguments.front().asNumber()!=0) invoke(false); }
        else { invoke(false); if (!closed_ && arguments.front().asNumber()!=0) invoke(true); }
        const auto value=arguments.front().asNumber();
        if (!std::isfinite(value) || value!=std::floor(value) || value<0 || value>255)
            throw linaccess::VbaRuntimeError(5,"Invalid keyboard event result");
        return static_cast<int>(value);
    };
    try {
        const auto key=virtualKey();
        const bool release=event->type()==QEvent::KeyRelease;
        const bool physicalBinding=!layout_.events.value(release ? "onkeyup" : "onkeydown").isEmpty()
            || (control && !(release ? control->onKeyUp : control->onKeyDown).isEmpty());
        if (key) {
            const int result=dispatch(release ? "KeyUp" : "KeyDown",*key,false);
            if (closed_ || result==0) return true;
            if (result!=*key) throw linaccess::VbaRuntimeError(3251,"Virtual key remapping unsupported");
        } else if (physicalBinding) throw linaccess::VbaRuntimeError(3251,"Native virtual-key mapping unsupported");
        if (event->type()==QEvent::KeyRelease) return false;
        if (event->text().isEmpty() || (shift&6)) return false;
        const bool keyPressBound=!layout_.events.value("onkeypress").isEmpty() || (control && !control->onKeyPress.isEmpty());
        if (!keyPressBound) return false;
        if (event->text().size()!=1) throw linaccess::VbaRuntimeError(3251,"Multi-unit KeyPress locale mapping unsupported");
        const auto unicode=event->text().front().unicode();
        if (unicode>127) throw linaccess::VbaRuntimeError(3251,"Non-ASCII KeyPress locale mapping unsupported");
        const auto character=dispatch("KeyPress",unicode,true);
        if (closed_ || character==0) return true;
        if (character!=unicode) {
            if (character>127) throw linaccess::VbaRuntimeError(3251,"Non-ASCII KeyPress replacement unsupported");
            auto* receiver=qobject_cast<QWidget*>(watched);
            if (!receiver) return true;
            const QString text{QChar(character)};
            const auto qtKey=character==13 ? Qt::Key_Return : character==9 ? Qt::Key_Tab : character==8 ? Qt::Key_Backspace : text.toUpper().front().unicode();
            QKeyEvent replacement(QEvent::KeyPress,qtKey,event->modifiers(),text,event->isAutoRepeat(),event->count());
            QScopedValueRollback<bool> guard(deliveringKeyReplacement_,true); QApplication::sendEvent(receiver,&replacement); return true;
        }
    } catch (const std::exception& error) {
        const auto* typed=dynamic_cast<const linaccess::VbaRuntimeError*>(&error);
        linaccess::VbaExecutionResult result; result.errorNumber=typed ? typed->number : 5;
        result.status=result.errorNumber==3251 ? linaccess::VbaExecutionStatus::Unsupported : linaccess::VbaExecutionStatus::Error;
        result.explanation=error.what(); eventResults_.insert("keyboarderror",result);
        if (status_) status_->setText(QString::fromUtf8(error.what())); return true;
    }
    return false;
}
void AccessFormPreview::keyPressEvent(QKeyEvent* event) {
    if ((!ownsKeyboardFocus() && dispatchKeyboardEvent(this,event)) || handleDocumentKey(event)) event->accept();
    else QDialog::keyPressEvent(event);
}
void AccessFormPreview::keyReleaseEvent(QKeyEvent* event) {
    if (!ownsKeyboardFocus() && dispatchKeyboardEvent(this,event)) event->accept(); else QDialog::keyReleaseEvent(event);
}
std::optional<AccessFormPreview::ReadOnlySortAnchor> AccessFormPreview::readOnlyQuerySortAnchor() const {
    // This reuses the already checked single-table projection grammar for
    // read-only row identity only. It must not enable writes or synthesize
    // a key for joined, parameterized or eventful sources. An active
    // filter can only narrow the same independently proved projection;
    // verify the selected primary key in the actual filtered rows too.
    if(directTable_||layout_.nativeQueryUpdateOnly||linkedSubform_||recordParameters_||
       layout_.allowEdits||layout_.allowAdditions||layout_.allowDeletions||!layout_.events.isEmpty()||
       layout_.timerInterval>0||dataTruncated_||!dataSourceAvailable_||!readOnlyFindDatasheet(*this)||
       currentRecordIndex_<1||currentRecordIndex_>recordRows_.size())return std::nullopt;
    try {
        const auto proof=linaccess::nativeFormQueryWriteProof(db_,layout_.recordSource.trimmed());
        if(proof.joined||proof.parameterized||proof.visibleFields.size()!=dataColumns_.size())return std::nullopt;
        for(int i=0;i<dataColumns_.size();++i)
            if(proof.visibleFields[i].compare(dataColumns_[i],Qt::CaseInsensitive)!=0)return std::nullopt;
        const auto primary=db_.primaryIndex(proof.table);
        if(primary.count()!=1)return std::nullopt;
        const auto physical=primary.fieldName(0);
        const auto type=linaccess::sqliteColumnTypes(db_,proof.table).value(physical.toCaseFolded()).toUpper();
        if(type!="INT"&&type!="INTEGER"&&type!="INTEGER4")return std::nullopt;
        int column=-1;
        for(int i=0;i<proof.physicalFields.size();++i)if(proof.physicalFields[i].compare(physical,Qt::CaseInsensitive)==0) {
            if(column>=0)return std::nullopt;
            column=i;
        }
        if(column<0)return std::nullopt;
        const auto selected=recordRows_[currentRecordIndex_-1].value(column);
        if(selected.isNull()||(selected.metaType().id()!=QMetaType::Int&&selected.metaType().id()!=QMetaType::LongLong))return std::nullopt;
        const qlonglong key=selected.toLongLong();int matches=0;
        for(const auto& row:recordRows_) {
            const auto value=row.value(column);
            if(value.isNull()||(value.metaType().id()!=QMetaType::Int&&value.metaType().id()!=QMetaType::LongLong))return std::nullopt;
            if(value.toLongLong()==key&&++matches>1)return std::nullopt;
        }
        if(matches!=1)return std::nullopt;
        return ReadOnlySortAnchor{dataColumns_[column],key};
    } catch(const std::exception&) {return std::nullopt;}
}

QString AccessFormPreview::currentFormDatasheetSortField() const {
    // One visible bound field and a stable navigation-mode record. Keep
    // native writable query overlays separate from proved read-only keys.
    if(!canChangeFormDatasheetPresentation()||linkedSubform_||layout_.nativeQueryUpdateOnly||
       dataTruncated_||recordSelected_||currentRecordIndex_<1)return {};
    if(directTable_) {
        if(currentRecordIndex_>rowIds_.size()||rowIds_.value(currentRecordIndex_-1).isNull())return {};
    } else if(!readOnlyQuerySortAnchor())return {};
    const auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    const auto* model=grid?dynamic_cast<const FormDatasheetModel*>(grid->model()):nullptr;
    const auto index=grid?grid->currentIndex():QModelIndex{};
    if(!grid||!model||!grid->isVisible()||!index.isValid()||index.row()+1!=currentRecordIndex_||
       grid->isColumnHidden(index.column())||grid->property("la_form_column_anchor").isValid()||
       grid->property("la_form_extend_selection").isValid())return {};
    const auto name=model->columnNames().value(index.column());
    for(const auto& control:layout_.controls)if(control.name==name&&control.type=="TextBox") {
        const int col=columnIndex(control.controlSource,dataColumns_);
        if(col<0)return {};
        const auto field=dataColumns_[col];
        auto type=dataTypes_.value(field.toCaseFolded());
        if(!directTable_)try {
            // The checked physical projection also establishes the
            // original field's type when SQL result metadata omits it.
            // This only authorizes the order operation; no value is
            // retyped and no writable query lane is opened.
            const auto proof=linaccess::nativeFormQueryWriteProof(db_,layout_.recordSource.trimmed());
            if(proof.joined||col>=proof.physicalFields.size()||proof.visibleFields.value(col).compare(field,Qt::CaseInsensitive)!=0)return {};
            type=linaccess::sqliteColumnTypes(db_,proof.table).value(proof.physicalFields[col].toCaseFolded());
        }catch(const std::exception&){return {};}
        if(type.isEmpty()||type.contains("BLOB",Qt::CaseInsensitive)||
           linaccess::nativeFindFieldKind(type)==linaccess::NativeFindFieldKind::Unsupported)return {};
        return field;
    }
    return {};
}

void AccessFormPreview::sortCurrentFormDatasheet(bool descending) {
    auto field=currentFormDatasheetSortField();
    if(field.isEmpty())throw linaccess::VbaRuntimeError(2046,"Sorting requires a stable bound datasheet field");
    const auto anchor=directTable_?std::optional<ReadOnlySortAnchor>{}:readOnlyQuerySortAnchor();
    if(!directTable_&&!anchor)throw linaccess::VbaRuntimeError(2046,"Read-only sort identity unavailable");
    const QPointer<QTableView> grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    const auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
    const auto selected=model?model->columnNames().value(grid->currentIndex().column()):QString{};
    field.replace(']',"]]");
    setOrderState('['+field+']'+(descending?" DESC":" ASC"),true,anchor);
    if(closed_||openCancelled_||!grid||currentRecordIndex_<1||selected.isEmpty())return;
    if(auto* live=dynamic_cast<FormDatasheetModel*>(grid->model())) {
        const int col=live->columnNames().indexOf(selected);
        if(col>=0&&!grid->isColumnHidden(col)) {
            const auto cell=live->index(currentRecordIndex_-1,col);
            if(cell.isValid()){grid->setCurrentIndex(cell);grid->scrollTo(cell);}
        }
    }
}

AccessFormPreview* AccessFormPreview::focusedReadOnlyDatasheetChild(QWidget* focus) const {
    if(!focus||closed_||closing_||openCancelled_||!isVisible()||!db_.isOpen())return nullptr;
    AccessFormPreview* target=nullptr;
    for(const auto& child:subforms_) {
        if(!child||child->closed_||child->closing_||child->openCancelled_||!child->isVisible()||
           child->linkedSubform_||child->layout_.nativeQueryUpdateOnly||child->layout_.allowEdits||
           child->layout_.allowAdditions||child->layout_.allowDeletions||!child->layout_.events.isEmpty()||
           child->layout_.timerInterval>0||child->db_.connectionName()!=db_.connectionName()||
           child->db_.databaseName()!=db_.databaseName()||!child->dataSourceAvailable_||child->dataTruncated_||
           !child->property("la_form_datasheet_active").toBool()||child->property("la_form_datasheet_editable").toBool())continue;
        auto* grid=child->findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        if(!grid||!grid->isVisible()||!dynamic_cast<FormDatasheetModel*>(grid->model())||
           (focus!=grid&&focus!=grid->viewport())||formDatasheetHasTransientEditor(*grid))continue;
        if(target)return nullptr;
        target=child;
    }
    return target;
}

bool AccessFormPreview::supportsFormDatasheetFilterCommand() const {
    // Clean ordinary direct datasheets can use the same proven filter
    // callbacks as Form View. Read-only projections retain the existing
    // event-free scope; embedded/linked events need their own proof.
    const auto binding=layout_.events.value("onapplyfilter").trimmed();
    const bool applyProcedure=!binding.isEmpty()&&eventProcedure(binding)&&!vba_.trimmed().isEmpty()&&
        linaccess::validateVbaProcedure(vba_.toUtf8().toStdString(),"Form_ApplyFilter").status!=linaccess::VbaExecutionStatus::ProcedureMissing;
    const bool directEvents=directTable_&&datasheetFilterEventBindings(layout_)&&
        (binding.isEmpty()||(applyProcedure&&activePreviewDocument()==this));
    return canChangeFormDatasheetPresentation()&&layout_.allowFilters&&!linkedSubform_&&
        !layout_.nativeQueryUpdateOnly&&!layout_.dataEntry&&!recordParameters_&&!pendingNamedFilter_&&
        !dataTruncated_&&layout_.timerInterval==0&&!property("la_user_filter_proposal").isValid()&&
        (directEvents||(layout_.events.isEmpty()&&!layout_.allowEdits&&!layout_.allowAdditions&&!layout_.allowDeletions&&readOnlyFindDatasheet(*this)));
}

QVariantMap AccessFormPreview::datasheetUserFilterContext(QTableView* grid) const {
    if(!grid||grid!=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly)||!grid->isVisible()||
       !directTable_||layout_.nativeQueryUpdateOnly||linkedSubform_||!canChangeFormDatasheetPresentation()||dataTruncated_)return {};
    const auto* model=dynamic_cast<const FormDatasheetModel*>(grid->model());if(!model)return {};
    const auto cell=grid->currentIndex();QString control,field;
    if(cell.isValid()&&!grid->isColumnHidden(cell.column())&&cell.row()+1==currentRecordIndex_) {
        control=model->columnNames().value(cell.column());
        for(const auto& item:layout_.controls)if(item.name==control){const int column=columnIndex(item.controlSource,dataColumns_);if(column>=0)field=dataColumns_[column];break;}
        if(field.isEmpty())return {};
    } else if(currentRecordIndex_>0)return {};
    const auto rowId=currentRecordIndex_>=1&&currentRecordIndex_<=rowIds_.size()?rowIds_[currentRecordIndex_-1]:QVariant{};
    return {{"source",layout_.recordSource},{"table",physicalFormTable_},{"identity",recordIdentity_},{"field",field},{"control",control},
        {"record",currentRecordIndex_},{"rowId",rowId},{"schema",loadedPhysicalSchemaVersion_}};
}

QString AccessFormPreview::currentFormDatasheetFilterCriterion(bool exclude) const {
    if(!supportsFormDatasheetFilterCommand()||recordSelected_||
       currentRecordIndex_<1||currentRecordIndex_>recordRows_.size())return {};
    const auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    const auto* model=grid?dynamic_cast<const FormDatasheetModel*>(grid->model()):nullptr;
    const auto cell=grid?grid->currentIndex():QModelIndex{};
    if(!grid||!model||!grid->isVisible()||!cell.isValid()||cell.row()+1!=currentRecordIndex_||
       grid->isColumnHidden(cell.column())||grid->property("la_form_column_anchor").isValid()||
       grid->property("la_form_extend_selection").isValid())return {};
    const auto name=model->columnNames().value(cell.column());
    for(const auto& control:layout_.controls)if(control.name==name&&control.type=="TextBox") {
        const int col=columnIndex(control.controlSource,dataColumns_);
        if(col<0||std::count_if(dataColumns_.cbegin(),dataColumns_.cend(),[&](const auto& other){return other.compare(dataColumns_[col],Qt::CaseInsensitive)==0;})!=1)return {};
        auto field=dataColumns_[col];auto type=formFindType(col,dataColumns_,dataTypes_,dataColumnTypes_,directTable_).toUpper();
        if(directTable_) {
            if(currentRecordIndex_>rowIds_.size()||rowIds_.value(currentRecordIndex_-1).isNull())return {};
        } else try {
            // Check the unchanged original single-table projection even
            // when a previous selection filter is already enabled.
            const auto proof=linaccess::nativeFormQueryWriteProof(db_,layout_.recordSource.trimmed());
            if(proof.joined||proof.parameterized||proof.visibleFields.size()!=dataColumns_.size()||proof.physicalFields.size()!=dataColumns_.size())return {};
            for(int i=0;i<dataColumns_.size();++i)
                if(proof.visibleFields[i].compare(dataColumns_[i],Qt::CaseInsensitive)!=0)return {};
            const auto physicalType=linaccess::sqliteColumnTypes(db_,proof.table).value(proof.physicalFields[col].toCaseFolded()).toUpper();
            if(!type.isEmpty()&&type!=physicalType)return {};
            type=physicalType;
        }catch(const std::exception&){return {};}
        return linaccess::nativeSelectionFilterCriterion(field,type,recordRows_[currentRecordIndex_-1].value(col),filterOn_?filter_:QString{},exclude);
    }
    return {};
}

QPair<bool,bool> AccessFormPreview::savedFormFilterSortState() const {
    const auto previous=property("la_form_removed_filter_sort").toMap();
    if(previous.contains("filter_on")&&previous.contains("order_on")&&
       previous.value("filter").toString()==filter_&&previous.value("order").toString()==orderBy_)
        return {previous.value("filter_on").toBool(),previous.value("order_on").toBool()};
    return {!filter_.trimmed().isEmpty(),!orderBy_.trimmed().isEmpty()};
}

void AccessFormPreview::changeFormDatasheetFilterSort(bool filterEnabled,bool sortEnabled,bool preserveAnchor,QLineEdit* normalEditor,const std::optional<QString>& replacementFilter,const std::optional<QString>& replacementOrder) {
    using linaccess::VbaRuntimeError;
    const auto nextFilter=replacementFilter.value_or(filter_),nextOrder=replacementOrder.value_or(orderBy_);
    if((normalEditor?normalFormFilterColumn(normalEditor)<0:!supportsFormDatasheetFilterCommand())||changingFilter_||changingOrder_||
       (filterEnabled&&nextFilter.trimmed().isEmpty())||(sortEnabled&&nextOrder.trimmed().isEmpty()))
        throw VbaRuntimeError(2046,"Filter/sort overlay unavailable");
    if(sortEnabled)(void)linaccess::accessOrderByClause(nextOrder,dataColumns_,directTable_?
        linaccess::accessDirectOrderQualifier(db_,layout_.recordSource.trimmed(),dataColumns_):QString{});
    const auto previousFilter=filterOn_,previousOrder=orderByOn_;const auto previousText=filter_,previousOrderText=orderBy_;
    if(previousFilter==filterEnabled&&previousOrder==sortEnabled&&previousText==nextFilter&&previousOrderText==nextOrder)return;
    const auto previousIndex=currentRecordIndex_;
    const auto previousId=previousIndex>0&&previousIndex<=rowIds_.size()?rowIds_[previousIndex-1]:QVariant{};
    const auto previousAnchor=directTable_?std::optional<ReadOnlySortAnchor>{}:readOnlyQuerySortAnchor();
    const auto anchor=preserveAnchor?previousAnchor:std::optional<ReadOnlySortAnchor>{};
    QScopedValueRollback<bool> changingFilter(changingFilter_,true),changingOrder(changingOrder_,true);
    if(!saveRecord())throw VbaRuntimeError(2501,"Filter/sort change cancelled");
    // The two user overlays form one read of the same original source.
    // No intermediate query, save or Current event is used to clear one.
    filter_=nextFilter;filterOn_=filterEnabled;orderBy_=nextOrder;orderByOn_=sortEnabled;
    const bool restored=loadRecords(anchor);
    if(!dataSourceAvailable_||!restored) {
        const auto error=dataSourceErrorNumber_?dataSourceErrorNumber_:!restored?2501:3146;
        filter_=previousText;filterOn_=previousFilter;orderBy_=previousOrderText;orderByOn_=previousOrder;(void)loadRecords(previousAnchor);
        if(dataSourceAvailable_&&!previousAnchor) {
            const int index=previousIndex==0?0:!previousId.isNull()?rowIds_.indexOf(previousId)+1:qMin(previousIndex,recordSelector_->count()-1);
            const QSignalBlocker blocked(recordSelector_);recordSelector_->setCurrentIndex(qMax(0,index));currentRecordIndex_=qMax(0,index);loadRecord();
        }
        throw VbaRuntimeError(error,"Filter/sort execution failed");
    }
    const QSignalBlocker textBlocked(filterEditor_),toggleBlocked(filterToggle_);
    filterEditor_->setText(filter_);filterToggle_->setChecked(filterOn_);
    if(opened_&&initialCurrentDispatched_)(void)formEvent("OnCurrent","Form_Current");
}

bool AccessFormPreview::canRunFormAdvancedCriteria() const {
    if(!directTable_||!dataSourceAvailable_||!layout_.allowFilters||layout_.nativeQueryUpdateOnly||layout_.dataEntry||recordParameters_||
       pendingNamedFilter_||linkedSubform_||!subforms_.isEmpty()||dataTruncated_||layout_.timerInterval>0||closed_||closing_||openCancelled_||
       dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()||!recordFieldEdits_.isEmpty())return false;
    const auto filterBinding=layout_.events.value("onfilter").trimmed(),applyBinding=layout_.events.value("onapplyfilter").trimmed();
    const auto valid=[&](const QString& binding,const char* procedure){return binding.isEmpty()||(eventProcedure(binding)&&!vba_.trimmed().isEmpty()&&
        linaccess::validateVbaProcedure(vba_.toUtf8().toStdString(),procedure).status!=linaccess::VbaExecutionStatus::ProcedureMissing);};
    if(!valid(filterBinding,"Form_Filter")||!valid(applyBinding,"Form_ApplyFilter"))return false;
    if(filter_.trimmed().isEmpty()&&orderBy_.trimmed().isEmpty())return true;
    const auto state=property("la_form_advanced_filter_state").toMap();
    const bool saved=state.value("source").toString()==layout_.recordSource&&state.value("schema").toLongLong()==loadedPhysicalSchemaVersion_;
    // An OnFilter procedure may explicitly clear an unrelated prior
    // filter, but no arbitrary OrderBy reconstruction is inferred.
    return (orderBy_.trimmed().isEmpty()||(saved&&state.value("order").toString()==orderBy_))&&
        (!filterBinding.isEmpty()||filter_.trimmed().isEmpty()||(saved&&state.value("filter").toString()==filter_));
}
void AccessFormPreview::runFormAdvancedCriteria(QLineEdit* normalEditor) {
    using namespace linaccess;
    const QPointer<QLineEdit> editor=normalEditor;
    const QPointer<QTableView> sheet=normalEditor?nullptr:findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    if(!canRunFormAdvancedCriteria()||(!editor&&!sheet))throw VbaRuntimeError(2046,"Advanced form filter unavailable");
    // A Filter/ApplyFilter callback can change presentation or the proposal.
    // The anchor deliberately proves source/row identity, not current focus.
    const auto capture=[&] {
        if(closed_||closing_||openCancelled_||!directTable_||!dataSourceAvailable_||!layout_.allowFilters||linkedSubform_||!subforms_.isEmpty()||
           dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()||!recordFieldEdits_.isEmpty()||activePreviewDocument()!=this||
           (normalEditor?(!editor||property("la_form_datasheet_active").toBool()):(!sheet||!sheet->isVisible())))return QVariantMap{};
        QSqlQuery schema(db_);if(!schema.exec("PRAGMA main.schema_version")||!schema.next()||schema.value(0).toLongLong()!=loadedPhysicalSchemaVersion_)return QVariantMap{};
        const auto rowId=currentRecordIndex_>0&&currentRecordIndex_<=rowIds_.size()?rowIds_[currentRecordIndex_-1]:QVariant{};
        return QVariantMap{{"database",db_.databaseName()},{"connection",db_.connectionName()},{"source",layout_.recordSource},{"table",physicalFormTable_},
            {"identity",recordIdentity_},{"schema",loadedPhysicalSchemaVersion_},{"view",property("la_form_datasheet_active")},{"record",currentRecordIndex_},{"rowId",rowId},
            {"filter",filter_},{"filter_on",filterOn_},{"order",orderBy_},{"order_on",orderByOn_}};
    };
    const auto before=capture();if(before.isEmpty())throw VbaRuntimeError(3420,"Advanced form filter source unavailable");
    const auto* initialModel=sheet?dynamic_cast<FormDatasheetModel*>(sheet->model()):nullptr;
    const auto selected=initialModel?initialModel->columnNames().value(sheet->currentIndex().column()):QString{};
    auto initialFilter=filter_;
    const auto filterBinding=layout_.events.value("onfilter").trimmed();
    if(!filterBinding.isEmpty()) {
        setProperty("la_user_filter_proposal",initialFilter);
        const auto restore=qScopeGuard([this]{setProperty("la_user_filter_proposal",QVariant{});});
        std::vector<VbaValue> args{VbaValue::integer(0),VbaValue::integer(1)};
        const auto outcome=runBoundEvent(filterBinding,"Form_Filter",&args);eventResults_.insert("onfilter",outcome);
        if(outcome.status!=VbaExecutionStatus::Completed)throw VbaRuntimeError(outcome.errorNumber?outcome.errorNumber:3251,"Advanced Filter event failed");
        if(args.front().kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Filter cancellation");
        if(outcome.cancelled||args.front().truthy())throw VbaRuntimeError(2501,"Advanced Filter event cancelled");
        if(capture()!=before)throw VbaRuntimeError(3420,"Advanced filter target changed during Filter event");
        initialFilter=property("la_user_filter_proposal").toString();
    }
    const auto saved=property("la_form_advanced_filter_state").toMap();
    const bool savedSource=saved.value("source").toString()==layout_.recordSource&&saved.value("schema").toLongLong()==loadedPhysicalSchemaVersion_;
    if(!initialFilter.trimmed().isEmpty()&&(!savedSource||saved.value("filter").toString()!=initialFilter||saved.value("order").toString()!=orderBy_))
        throw VbaRuntimeError(3251,"Advanced filter cannot reconstruct the previous expression");
    if(!orderBy_.trimmed().isEmpty()&&(!savedSource||saved.value("order").toString()!=orderBy_))
        throw VbaRuntimeError(3251,"Advanced filter cannot reconstruct the previous sort");
    QVariantList entries;
    if(!initialFilter.trimmed().isEmpty()||!orderBy_.trimmed().isEmpty())entries=saved.value("columns").toList();
    if(initialFilter.trimmed().isEmpty())for(auto& entry:entries){auto column=entry.toMap();column["criteria"]=QStringList{};entry=column;}
    QVector<NativeAdvancedFilterField> fields;
    for(int col=0;col<dataColumns_.size();++col) {
        const auto field=dataColumns_[col],type=formFindType(col,dataColumns_,dataTypes_,dataColumnTypes_,true).toUpper();
        if(std::count_if(dataColumns_.cbegin(),dataColumns_.cend(),[&](const auto& other){return other.compare(field,Qt::CaseInsensitive)==0;})!=1)
            throw VbaRuntimeError(3251,"Form advanced filter field identity is ambiguous");
        if(nativeFindFieldKind(type)==NativeFindFieldKind::Unsupported)continue;
        fields.append({field,col,nativeCriteriaDaoType(type),true});
    }
    const bool boundApply=!layout_.events.value("onapplyfilter").trimmed().isEmpty();
    // A direct MDB-style physical form creates a query of its actual
    // RecordSource, never of the controls' formatted presentation.
    QSqlQuery schema(db_);schema.prepare("SELECT sql FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE");schema.addBindValue(physicalFormTable_);
    if(!schema.exec()||!schema.next())throw VbaRuntimeError(3420,"Advanced form query table unavailable");
    const auto schemaText=schema.value(0).toString();schema.finish();
    QStringList physicalFields;const auto record=db_.record(physicalFormTable_);for(int i=0;i<record.count();++i)physicalFields.append(record.fieldName(i));
    if(physicalFields!=dataColumns_)throw VbaRuntimeError(3251,"Advanced form physical projection changed");
    const auto prove=[&]{if(capture()!=before)throw VbaRuntimeError(3420,"Advanced form query source changed");};
    QPointer<QWidget> projectOwner;for(auto* parent=parentWidget();parent;parent=parent->parentWidget())if(qobject_cast<QMainWindow*>(parent)){projectOwner=parent;break;}
    const auto projectGeneration=projectOwner?projectOwner->property("la_project_generation"):QVariant{};
    const auto proveQuery=[&] {
        prove();if(projectOwner&&projectOwner->property("la_project_generation")!=projectGeneration)throw VbaRuntimeError(3420,"Advanced form query project changed");
    };
    NativeAdvancedTableQueryStore store(db_,physicalFormTable_,schemaText,physicalFields,fields,proveQuery);
    bool savedAny=false;NativeAdvancedFilterIO io;
    io.save=[&](QWidget* dialog,const NativeAdvancedFilterResult& draft){const bool saved=store.save(dialog,draft);savedAny|=saved;return saved;};
    io.load=[&](QWidget* dialog){return store.load(dialog);};
    const auto result=nativeAdvancedFilterWindow(this,formName_,fields,entries,boundApply,io);
    if(savedAny&&projectOwner&&projectOwner->property("la_project_generation")==projectGeneration)
        (void)QMetaObject::invokeMethod(projectOwner,"refreshNativeQueryCatalog",Qt::DirectConnection,Q_ARG(QString,db_.connectionName()),Q_ARG(QString,db_.databaseName()));
    if(capture()!=before)throw VbaRuntimeError(3420,"Advanced form filter source changed");
    if(!result.applied) {
        if(boundApply)(void)prepareUserFilterEvent(result.valid?result.filter:initialFilter,2,capture);
        return;
    }
    QStringList order;for(const auto key:result.sort) {
        auto field=dataColumns_.value(key.first);if(field.isEmpty())throw VbaRuntimeError(3420,"Advanced form sort field changed");
        field.replace(']',"]]");
        order.append("["+field+"]"+(key.second==Qt::DescendingOrder?" DESC":" ASC"));
    }
    const auto orderText=order.join(", ");
    const auto actual=boundApply?prepareUserFilterEvent(result.filter,result.filter.isEmpty()&&orderText.isEmpty()?0:1,capture):result.filter;
    changeFormDatasheetFilterSort(!actual.isEmpty(),!orderText.isEmpty(),actual.isEmpty(),editor,actual,orderText);
    setProperty("la_form_removed_filter_sort",QVariant{});
    if(actual==result.filter&&filter_==result.filter&&orderBy_==orderText)setProperty("la_form_advanced_filter_state",QVariantMap{{"source",layout_.recordSource},{"schema",loadedPhysicalSchemaVersion_},{"filter",filter_},{"order",orderBy_},{"columns",result.columns}});
    else setProperty("la_form_advanced_filter_state",QVariant{});
    if(sheet&&!closed_&&!openCancelled_&&currentRecordIndex_>0&&!selected.isEmpty())
        if(auto* live=dynamic_cast<FormDatasheetModel*>(sheet->model())){const int column=live->columnNames().indexOf(selected);if(column>=0&&!sheet->isColumnHidden(column)){const auto cell=live->index(currentRecordIndex_-1,column);if(cell.isValid()){sheet->setCurrentIndex(cell);sheet->scrollTo(cell);}}}
}

void AccessFormPreview::runFormDatasheetFilterCommand(int command) {
    if(command==207||command==99){runFormTextFilterCommand(command,nullptr);return;}
    if(!supportsFormDatasheetFilterCommand())throw linaccess::VbaRuntimeError(2046,"Selection filter unavailable");
    const QPointer<QTableView> grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    const auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
    const auto selected=model?model->columnNames().value(grid->currentIndex().column()):QString{};
    if(!layout_.events.value("onapplyfilter").trimmed().isEmpty()) {
        const auto proposed=command==208||command==277?currentFormDatasheetFilterCriterion(command==277):filter_;
        runUserFilterEventCommand(command,proposed,[this,grid]{return grid?datasheetUserFilterContext(grid):QVariantMap{};});
    } else if(command==208||command==277) {
        const auto criteria=currentFormDatasheetFilterCriterion(command==277);
        if(criteria.isEmpty())throw linaccess::VbaRuntimeError(2046,"Choose a supported complete bound field to filter");
        // Equality keeps the selected source row; exclusion intentionally
        // removes it. Reapplying an old filter need not include today's row.
        const auto anchor=command==208&&!directTable_?readOnlyQuerySortAnchor():std::optional<ReadOnlySortAnchor>{};
        setFilterState(criteria,true,{},anchor);
        setProperty("la_form_removed_filter_sort",QVariant{});
    } else if(command==93&&!filterOn_&&!orderByOn_) {
        const auto [filterEnabled,sortEnabled]=savedFormFilterSortState();
        if(!filterEnabled&&!sortEnabled)throw linaccess::VbaRuntimeError(2046,"No saved filter/sort criteria");
        changeFormDatasheetFilterSort(filterEnabled,sortEnabled,!filterEnabled);
    } else if(command==144&&(filterOn_||orderByOn_)) {
        const QVariantMap previous{{"filter",filter_},{"order",orderBy_},{"filter_on",filterOn_},{"order_on",orderByOn_}};
        changeFormDatasheetFilterSort(false,false,true);
        setProperty("la_form_removed_filter_sort",previous);
    } else throw linaccess::VbaRuntimeError(2046,"Filter command unavailable");
    if(!closed_&&!openCancelled_&&grid&&currentRecordIndex_>=1&&!selected.isEmpty())
        if(auto* live=dynamic_cast<FormDatasheetModel*>(grid->model())) {
            const int column=live->columnNames().indexOf(selected);
            if(column>=0&&!grid->isColumnHidden(column)) {
                const auto cell=live->index(currentRecordIndex_-1,column);
                if(cell.isValid()){grid->setCurrentIndex(cell);grid->scrollTo(cell);}
            }
        }
}

bool AccessFormPreview::canRunFormDatasheetEditCommand(int command) const {
    const auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    const auto* model=grid?dynamic_cast<const FormDatasheetModel*>(grid->model()):nullptr;
    if(!grid||!model||!grid->isVisible()||!grid->selectionModel()||!dataSourceAvailable_||
       !property("la_form_datasheet_active").toBool()||closed_||closing_||openCancelled_||
       recordCommandRunning_||(QApplication::activeModalWidget()&&QApplication::activeModalWidget()!=this)||
       formDatasheetHasTransientEditor(*grid))return false;
    const auto rectangle=grid->property("la_form_extend_selection").toMap();
    const bool columnSelected=grid->property("la_form_column_anchor").isValid();
    const bool selected=recordSelected_||columnSelected||rectangle.value("selected").toBool();
    const auto cell=grid->currentIndex();
    if(command==292)return (dirty_||insertionStarted_)&&!loading_&&!navigating_&&!saving_;
    if(command>=65&&command<=68) {
        if(dataTruncated_||recordRows_.isEmpty()||loading_||navigating_||saving_)return false;
        const int rows=recordRows_.size();
        if(command==65)return currentRecordIndex_>0&&(currentRecordIndex_<rows||
            (directTable_&&layout_.allowAdditions&&model->isNewRow(rows)));
        if(command==66)return currentRecordIndex_==0||currentRecordIndex_>1;
        return true;
    }
    if(command==28)return directTable_&&layout_.allowAdditions&&!dataTruncated_&&
        model->isNewRow(recordRows_.size())&&!loading_&&!navigating_&&!saving_;
    if(command==97)return directTable_&&(layout_.allowEdits||layout_.allowAdditions)&&
        (dirty_||insertionStarted_)&&!loading_&&!navigating_&&!saving_;
    if(command==223) {
        if(!directTable_||!layout_.allowEdits||!layout_.allowDeletions||dataTruncated_||dirty_||insertionStarted_||
           loading_||navigating_||saving_||columnSelected||rectangle.value("selected").toBool()||
           currentRecordIndex_<1||currentRecordIndex_>rowIds_.size()||rowIds_.value(currentRecordIndex_-1).isNull())return false;
        if(grid->property("la_form_record_tail").isValid()||grid->property("la_form_record_all").toBool())
            return recordSelected_&&property("la_form_multi_delete_capable").toBool()&&linaccess::nativeFormMultiDeleteEventFree(layout_);
        return true;
    }
    if(command==163||command==164)return !currentFormDatasheetSortField().isEmpty();
    if(command==99)return directTable_&&!currentFormDatasheetFilterCriterion(false).isEmpty()&&canRunFormAdvancedCriteria();
    if(command==207)return directTable_&&!currentFormDatasheetFilterCriterion(false).isEmpty()&&formCriteriaWindowReady(layout_,vba_,filter_,property("la_filter_by_form_state").toMap(),loadedPhysicalSchemaVersion_);
    if(command==208||command==277)return !currentFormDatasheetFilterCriterion(command==277).isEmpty();
    if(command==93||command==144) {
        if(!supportsFormDatasheetFilterCommand())return false;
        if(command==144)return filterOn_||orderByOn_;
        const auto [filterEnabled,sortEnabled]=savedFormFilterSortState();
        return !filterOn_&&!orderByOn_&&((filterEnabled&&!filter_.trimmed().isEmpty())||sortEnabled);
    }
    if(command==30) {
        if(dataTruncated_||(!directTable_&&(!readOnlyFindDatasheet(*this)||dirty_||insertionStarted_)))return false;
        for(int column=0;column<dataColumns_.size();++column)
            if(linaccess::nativeFindFieldKind(formFindType(column,dataColumns_,dataTypes_,dataColumnTypes_,directTable_))!=linaccess::NativeFindFieldKind::Unsupported)return true;
        return false;
    }
    if(command==341)return !dataTruncated_&&!findState_.text.isEmpty();
    if(command==29) {
        if(!directTable_||dataTruncated_||!formDatasheetEditableCurrent()||currentRecordIndex_<1||recordSelected_)return false;
        for(int col=0;col<model->columnCount();++col) {
            const auto target=model->index(currentRecordIndex_-1,col);
            if(!grid->isColumnHidden(col)&&model->plainTextColumn(target)&&(target.flags()&Qt::ItemIsEditable))return true;
        }
        return false;
    }
    if(command==38) {
        if(!directTable_||!layout_.allowAdditions||linkedSubform_||partialDatasheetQuery_||
           dataTruncated_||loading_||navigating_||saving_)return false;
        for(const auto* event:{"beforeinsert","afterinsert","beforeupdate","afterupdate","ondirty"})
            if(!layout_.events.value(event).trimmed().isEmpty())return false;
        const auto* mime=QApplication::clipboard()->mimeData();if(!mime)return false;
        const bool record=mime->hasFormat(linaccess::nativeRecordMime),block=mime->hasFormat(linaccess::nativeGridMime);
        if(record&&block)return false;
        if(record||block)return true;
        // External append requires a header and records, not an ordinary
        // text value. Detailed type/field checks remain in PasteAppend.
        return mime->hasText()&&(mime->text().contains('\n')||mime->text().contains('\r'));
    }
    if(command==190)return selected&&grid->selectionModel()->hasSelection()&&!dirty_&&currentRecordIndex_>0&&currentRecordIndex_<=recordRows_.size();
    if(command==109) {
        const bool editable=property("la_form_datasheet_editable").toBool();
        const bool editableRange=property("la_form_multi_delete_capable").toBool()&&linaccess::nativeFormMultiDeleteEventFree(layout_);
        return !dirty_&&!dataTruncated_&&!recordRows_.isEmpty()&&model->columnCount()>0&&
            (!(editable||(directTable_&&(layout_.allowEdits||layout_.allowAdditions||layout_.allowDeletions)))||editableRange)&&
            model->rowCount()==recordRows_.size()+(editableRange&&model->isNewRow(recordRows_.size())?1:0)&&
            qint64(recordRows_.size())*model->columnCount()<=1000000;
    }
    if(command!=191||recordSelected_||columnSelected)return false;
    const auto* mime=QApplication::clipboard()->mimeData();
    if(!mime||mime->hasFormat(linaccess::nativeRecordMime))return false;
    const bool typed=mime->hasFormat(linaccess::nativeGridMime);
    if(rectangle.value("selected").toBool()) {
        const bool programmatic=rectangle.value("programmatic").toBool();
        const int top=programmatic?rectangle.value("rectTop").toInt():qMin(rectangle.value("row").toInt(),rectangle.value("endRow").toInt());
        const int height=programmatic?rectangle.value("rectHeight").toInt():qAbs(rectangle.value("row").toInt()-rectangle.value("endRow").toInt())+1;
        if(!property("la_form_column_range_capable").toBool()||!linaccess::nativeFormColumnRangeEventFree(layout_)||
           !canChangeFormDatasheetPresentation()||dataTruncated_||height!=1||top+1!=currentRecordIndex_||(!typed&&!mime->hasText()))return false;
        const auto cells=grid->selectionModel()->selectedIndexes();
        if(cells.isEmpty()||cells.size()>255)return false;
        for(const auto& index:cells)if(index.row()!=top||grid->isColumnHidden(index.column())||
            !(model->flags(index)&Qt::ItemIsEditable)||!model->navigationPasteColumn(index))return false;
        return true;
    }
    return rectangle.isEmpty()&&!typed&&mime->hasText()&&cell.isValid()&&
        ((currentRecordIndex_>0&&cell.row()+1==currentRecordIndex_)||(currentRecordIndex_==0&&model->isNewRow(cell.row())))&&
        (model->flags(cell)&Qt::ItemIsEditable)&&model->navigationPasteColumn(cell);
}

void AccessFormPreview::selectAllFormRecordsForCommand() {
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;
    const bool editable=property("la_form_datasheet_editable").toBool();
    const bool editableRange=property("la_form_multi_delete_capable").toBool()&&linaccess::nativeFormMultiDeleteEventFree(layout_);
    if(!grid||!model||!grid->isVisible()||!property("la_form_datasheet_active").toBool()||
       ((editable||(directTable_&&(layout_.allowEdits||layout_.allowAdditions||layout_.allowDeletions)))&&!editableRange)||
       dirty_||dataTruncated_||formDatasheetHasTransientEditor(*grid)||recordRows_.isEmpty()||
       model->rowCount()!=recordRows_.size()+(editableRange&&model->isNewRow(recordRows_.size())?1:0)||model->columnCount()<1)
        throw linaccess::VbaRuntimeError(3251,"Select all requires a complete supported form datasheet");
    if(qint64(recordRows_.size())*model->columnCount()>1000000)
        throw linaccess::VbaRuntimeError(3035,"Form datasheet selection exceeds its native cell limit");
    selectCurrentRecordForCommand();
    grid->setProperty("la_form_record_all",recordRows_.size()>1?QVariant(true):QVariant{});
    syncFormDatasheetSelection();
}

void AccessFormPreview::runFormDatasheetEditCommand(int command) {
    auto* active=activePreviewDocument();
    const bool focusedChild=active&&(active->focusedReadOnlyDatasheetChild(QApplication::focusWidget())==this||
        active->focusedReadOnlyDatasheetChild(active->focusWidget())==this);
    if(!canRunFormDatasheetEditCommand(command)||(active!=this&&!focusedChild))
        throw linaccess::VbaRuntimeError(2046,"Form datasheet edit command is unavailable");
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    if(command==292){if(!undoFormEdit())throw linaccess::VbaRuntimeError(2501,"Form Undo cancelled");return;}
    if(command>=65&&command<=68){const int actions[]{1,0,2,3};navigateFormRecord(actions[command-65],1);return;}
    if(command==28){navigateFormRecord(5,1);return;}
    if(command==97){if(!saveRecord())throw linaccess::VbaRuntimeError(2501,"Record save cancelled");return;}
    if(command==223){deleteCurrentRecord();return;}
    if(command==163||command==164){sortCurrentFormDatasheet(command==164);return;}
    if(command==99||command==207||command==208||command==277||command==93||command==144){runFormDatasheetFilterCommand(command);return;}
    if(command==30){openFindDialog(true);return;}
    if(command==29){openReplaceDialog();return;}
    if(command==341){repeatFind(true);return;}
    if(command==190){copyCurrentRecord();return;}
    if(command==38){pasteAppendRecord();return;}
    if(command==191) {
        const auto error=pasteCurrentFormRectangle(true);
        if(error)throw linaccess::VbaRuntimeError(error,"Form datasheet paste failed");
        return;
    }
    if(command==109){selectAllFormRecordsForCommand();return;}
    throw linaccess::VbaRuntimeError(2046,"Unsupported form datasheet edit command");
}

QLineEdit* AccessFormPreview::clipboardTextEditor(QWidget* candidate) const {
    if(closed_||closing_||openCancelled_)return nullptr;
    auto* editor=qobject_cast<QLineEdit*>(candidate);
    if(!editor||!isAncestorOf(editor)||!editor->isVisible())return nullptr;
    for(auto it=controls_.cbegin();it!=controls_.cend();++it)
        if(it.value().data()==editor)return editor;
    const auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    if(grid&&grid->isVisible()&&grid->isAncestorOf(editor)) {
        const auto target=editor->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
        if(target.isValid()&&target.model()==grid->model()&&target==grid->currentIndex())return editor;
    }
    return nullptr;
}

int AccessFormPreview::normalFormSearchColumn(QLineEdit* editor) const {
    // The existing Find/Replace controller supports direct, single-record
    // Form View and already dispatches normal control validation events.
    if(layout_.kind!=linaccess::AccessDocumentKind::Form||openingFormView_!=0||
       property("la_form_datasheet_active").toBool()||!directTable_||!dataSourceAvailable_||
       !subforms_.isEmpty()||linkedSubform_||layout_.nativeQueryUpdateOnly||layout_.dataEntry||recordParameters_||pendingNamedFilter_||
       dataTruncated_||layout_.timerInterval>0||closed_||closing_||openCancelled_||loading_||navigating_||
       recordCommandRunning_||formRecordsetEditor_||saving_||recordSelected_||!editor||clipboardTextEditor(editor)!=editor||!editor->isEnabled()||
       editor->echoMode()!=QLineEdit::Normal||!editor->inputMask().isEmpty()||
       (QApplication::activeModalWidget()&&QApplication::activeModalWidget()!=this))return -1;
    for(const auto& control:layout_.controls)if(control.type=="TextBox"&&controls_.value(control.name.toCaseFolded()).data()==editor) {
        const int col=columnIndex(control.controlSource,dataColumns_);
        if(col<0||std::count_if(dataColumns_.cbegin(),dataColumns_.cend(),[&](const auto& other){return other.compare(dataColumns_[col],Qt::CaseInsensitive)==0;})!=1)return -1;
        const auto type=formFindType(col,dataColumns_,dataTypes_,dataColumnTypes_,true);
        if(type.isEmpty()||linaccess::nativeFindFieldKind(type)==linaccess::NativeFindFieldKind::Unsupported)return -1;
        return col;
    }
    return -1;
}

QVariantMap AccessFormPreview::normalFormSearchContext(QLineEdit* editor) const {
    const int column=normalFormSearchColumn(editor);if(column<0)return {};
    const auto rowId=currentRecordIndex_>=1&&currentRecordIndex_<=rowIds_.size()?rowIds_[currentRecordIndex_-1]:QVariant{};
    return {{"source",layout_.recordSource},{"table",physicalFormTable_},{"identity",recordIdentity_},{"field",dataColumns_[column]},
        {"type",dataTypes_.value(dataColumns_[column].toCaseFolded())},{"record",currentRecordIndex_},{"rowId",rowId},{"schema",loadedPhysicalSchemaVersion_}};
}

int AccessFormPreview::normalFormRecordColumn(QLineEdit* editor) const {
    const int column=normalFormSearchColumn(editor);
    if(column<0||!linaccess::nativeFormRangeEventFree(layout_,true))return -1;
    // Native authored forms include ordinary unbound New/Save buttons.
    // Their Click is not invoked by a focused field's filter command.
    // Other button callbacks, including focus changes, remain excluded.
    for(const auto& c:layout_.controls)if(c.type=="CommandButton"&&c.controlSource.trimmed().isEmpty())
        for(const auto* binding:{&c.onChange,&c.onUndo,&c.onDirty,&c.onGotFocus,&c.onLostFocus,&c.onExit,&c.onEnter,
            &c.onNotInList,&c.afterUpdate,&c.beforeUpdate,&c.onDblClick,&c.onKeyDown,&c.onKeyPress,&c.onKeyUp,&c.onMouseDown,&c.onMouseUp,&c.onMouseMove})
            if(!binding->trimmed().isEmpty())return -1;
    return column;
}

int AccessFormPreview::normalFormFilterColumn(QLineEdit* editor) const {
    const auto binding=layout_.events.value("onapplyfilter").trimmed();
    const bool missingApply=!binding.isEmpty()&&(!eventProcedure(binding)||vba_.trimmed().isEmpty()||
        linaccess::validateVbaProcedure(vba_.toUtf8().toStdString(),"Form_ApplyFilter").status==linaccess::VbaExecutionStatus::ProcedureMissing);
    if(!layout_.allowFilters||dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()||!recordFieldEdits_.isEmpty()||
       property("la_user_filter_proposal").isValid()||missingApply)return -1;
    // Access 2003 Filter is a filter-window event, not the selection
    // command. With no ApplyFilter binding, the existing typed controller
    // already executes the ordinary Current callback after its clean reload.
    return normalFormSearchColumn(editor);
}

QString AccessFormPreview::normalFormSelectionFilterCriterion(QLineEdit* editor,bool exclude) const {
    const int col=normalFormFilterColumn(editor);
    if(col<0||currentRecordIndex_<1||currentRecordIndex_>recordRows_.size()||
       currentRecordIndex_>rowIds_.size()||rowIds_.value(currentRecordIndex_-1).isNull())return {};
    const auto type=formFindType(col,dataColumns_,dataTypes_,dataColumnTypes_,true).toUpper();
    const auto raw=recordRows_[currentRecordIndex_-1].value(col);
    if(editor->hasSelectedText()&&editor->selectedText()!=editor->text()) {
        // Access 2003 MDB partial selection: a prefix selection searches
        // the beginning of the field; a later selection searches anywhere.
        // Require an exact, unmasked physical text display, and do not
        // infer the legacy behavior of selected wildcard metacharacters.
        if(linaccess::nativeFindFieldKind(type)!=linaccess::NativeFindFieldKind::Text||raw.isNull()||
           raw.metaType().id()!=QMetaType::QString||raw.toString()!=editor->text())return {};
        auto selected=editor->selectedText();const auto start=editor->selectionStart();
        if(start<0||selected.isEmpty()||selected.size()>8192||!selected.isValidUtf16()||selected.contains(QChar::Null)||
           selected.contains('\r')||selected.contains('\n')||std::any_of(selected.cbegin(),selected.cend(),[](QChar c){return QStringView(u"*?#[]_%").contains(c);}))return {};
        auto field=dataColumns_[col];if(field.isEmpty()||!field.isValidUtf16()||field.contains(QChar::Null))return {};
        field.replace(']',"]]");selected.replace("'","''");
        const auto condition="["+field+"]"+(exclude?" NOT LIKE '":" LIKE '")+(start>0?"*":"")+selected+"*'";
        const auto combined=filterOn_&&!filter_.trimmed().isEmpty()?"("+filter_+") AND ("+condition+")":condition;
        return combined.size()<=32768?combined:QString{};
    }
    return linaccess::nativeSelectionFilterCriterion(dataColumns_[col],type,raw,filterOn_?filter_:QString{},exclude);
}

bool AccessFormPreview::canRunFormTextFilterCommand(int command,QLineEdit* editor) const {
    if(normalFormFilterColumn(editor)<0)return false;
    if(command==99)return canRunFormAdvancedCriteria();
    if(command==207) {
        // Initial native Filter By Form lane: a blank criteria view, or
        // a previously constructed native view whose exact filter text
        // and physical identity are still current. Do not silently drop
        // unparsed imported VBA criteria, or bypass a bound Filter event.
        return formCriteriaWindowReady(layout_,vba_,filter_,property("la_filter_by_form_state").toMap(),loadedPhysicalSchemaVersion_);
    }
    if(command==208||command==277)return !normalFormSelectionFilterCriterion(editor,command==277).isEmpty();
    if(command==144)return filterOn_||orderByOn_;
    if(command==93) {
        const auto [filterEnabled,sortEnabled]=savedFormFilterSortState();
        return !filterOn_&&!orderByOn_&&((filterEnabled&&!filter_.trimmed().isEmpty())||sortEnabled);
    }
    return false;
}

QString AccessFormPreview::prepareUserFilterEvent(const QString& proposed,int applyType,const std::function<QVariantMap()>& capture) {
    using linaccess::VbaRuntimeError;using linaccess::VbaValue;
    const auto binding=layout_.events.value("onapplyfilter").trimmed();
    if(!eventProcedure(binding)||property("la_user_filter_proposal").isValid())throw VbaRuntimeError(3251,"ApplyFilter event binding is unavailable");
    const auto context=capture();
    const auto oldFilter=filter_,oldOrder=orderBy_;const bool oldFilterOn=filterOn_,oldOrderOn=orderByOn_;
    if(context.isEmpty()||activePreviewDocument()!=this)throw VbaRuntimeError(2046,"Filter target unavailable");
    // The form still holds its prior active rows. Access exposes the
    // proposed criteria to the user ApplyFilter callback before redisplay.
    // Its Filter setter can amend the proposal without a nested reload.
    setProperty("la_user_filter_proposal",proposed);
    const auto restore=qScopeGuard([this]{setProperty("la_user_filter_proposal",QVariant{});});
    std::vector<VbaValue> args{VbaValue::integer(0),VbaValue::integer(static_cast<std::int16_t>(applyType))};
    const auto result=runBoundEvent(binding,"Form_ApplyFilter",&args);eventResults_.insert("onapplyfilter",result);
    if(result.status!=linaccess::VbaExecutionStatus::Completed)throw VbaRuntimeError(result.errorNumber?result.errorNumber:3251,"ApplyFilter event failed");
    if(args.front().kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Null filter cancellation");
    if(result.cancelled||args.front().truthy())throw VbaRuntimeError(2501,"ApplyFilter event cancelled");
    if(activePreviewDocument()!=this||capture()!=context||dirty_||insertionStarted_||
       !pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()||!recordFieldEdits_.isEmpty()||
       filter_!=oldFilter||orderBy_!=oldOrder||filterOn_!=oldFilterOn||orderByOn_!=oldOrderOn)
        throw VbaRuntimeError(3420,"Filter target changed during ApplyFilter");
    return property("la_user_filter_proposal").toString();
}

void AccessFormPreview::runUserFilterEventCommand(int command,const QString& proposed,const std::function<QVariantMap()>& capture,QLineEdit* normalEditor) {
    if(command!=208&&command!=277&&command!=93&&command!=144)throw linaccess::VbaRuntimeError(2046,"Unsupported ApplyFilter command");
    const bool remove=command==144,reapply=command==93;
    const auto saved=savedFormFilterSortState();const bool priorFilter=filterOn_,priorOrder=orderByOn_;
    if((remove&&!priorFilter&&!priorOrder)||(reapply&&(!saved.first&&!saved.second))||
       (!remove&&!reapply&&proposed.trimmed().isEmpty()))throw linaccess::VbaRuntimeError(2046,"Filter/sort command unavailable");
    const auto accepted=prepareUserFilterEvent(proposed,remove?0:1,capture);
    if(remove) {
        changeFormDatasheetFilterSort(false,false,true,normalEditor,accepted);
        const bool rememberFilter=priorFilter&&!accepted.trimmed().isEmpty();
        if(rememberFilter||priorOrder)setProperty("la_form_removed_filter_sort",QVariantMap{{"filter",accepted},{"order",orderBy_},{"filter_on",rememberFilter},{"order_on",priorOrder}});
        else setProperty("la_form_removed_filter_sort",QVariant{});
    } else if(reapply) {
        if(saved.first&&accepted.trimmed().isEmpty())throw linaccess::VbaRuntimeError(3251,"Empty ApplyFilter proposal is unsupported");
        // A sort-only saved selection has no active filter to amend. Do not
        // guess whether an edited inactive expression should become active.
        if(!saved.first&&accepted!=proposed)throw linaccess::VbaRuntimeError(3251,"Changing an inactive filter while reapplying sort is unsupported");
        changeFormDatasheetFilterSort(saved.first,saved.second,!saved.first,normalEditor,accepted);
    } else {
        if(accepted.trimmed().isEmpty())throw linaccess::VbaRuntimeError(3251,"Empty ApplyFilter proposal is unsupported");
        setFilterState(accepted,true);setProperty("la_form_removed_filter_sort",QVariant{});
    }
}

void AccessFormPreview::runFormTextFilterCommand(int command,QLineEdit* editor) {
    const bool datasheetWindow=(command==207||command==99)&&!editor;
    if(activePreviewDocument()!=this||!(datasheetWindow?canRunFormDatasheetEditCommand(command):canRunFormTextFilterCommand(command,editor)))
        throw linaccess::VbaRuntimeError(2046,"Form field filter command is unavailable");
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    if(command==99){runFormAdvancedCriteria(editor);return;}
    if(command==207) {
        using namespace linaccess;
        // Filter can legitimately hide or disable the focused control.
        // Observe the actual source and current record independently of
        // that presentation change, while retaining the clean overlay.
        const auto capture=[this] {
            if(closed_||closing_||openCancelled_||!directTable_||!dataSourceAvailable_||!layout_.allowFilters||linkedSubform_||!subforms_.isEmpty()||
               dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()||!recordFieldEdits_.isEmpty())return QVariantMap{};
            const auto rowId=currentRecordIndex_>0&&currentRecordIndex_<=rowIds_.size()?rowIds_[currentRecordIndex_-1]:QVariant{};
            return QVariantMap{{"source",layout_.recordSource},{"table",physicalFormTable_},{"identity",recordIdentity_},{"schema",loadedPhysicalSchemaVersion_},{"view",property("la_form_datasheet_active")},{"record",currentRecordIndex_},{"rowId",rowId},{"filter",filter_},{"filter_on",filterOn_},{"order",orderBy_},{"order_on",orderByOn_}};
        };
        const auto initial=capture();const auto* canvas=findChild<QWidget*>("access-form-canvas");
        const QPointer<QTableView> sheet=datasheetWindow?findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly):nullptr;
        if(initial.isEmpty()||(datasheetWindow?(!sheet||!sheet->isVisible()):(!canvas||canvas->width()>16384||canvas->height()>16384)))throw VbaRuntimeError(3251,"Filter By Form surface unavailable");
        const auto* initialModel=sheet?dynamic_cast<FormDatasheetModel*>(sheet->model()):nullptr;
        const auto selected=initialModel?initialModel->columnNames().value(sheet->currentIndex().column()):QString{};
        auto initialFilter=filter_;
        const auto filterBinding=layout_.events.value("onfilter").trimmed();
        if(!filterBinding.isEmpty()) {
            setProperty("la_user_filter_proposal",initialFilter);
            const auto restore=qScopeGuard([this]{setProperty("la_user_filter_proposal",QVariant{});});
            std::vector<VbaValue> args{VbaValue::integer(0),VbaValue::integer(0)};
            const auto result=runBoundEvent(filterBinding,"Form_Filter",&args);eventResults_.insert("onfilter",result);
            if(result.status!=linaccess::VbaExecutionStatus::Completed)throw VbaRuntimeError(result.errorNumber?result.errorNumber:3251,"Filter event failed");
            if(args.front().kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Filter cancellation");
            if(result.cancelled||args.front().truthy())throw VbaRuntimeError(2501,"Filter event cancelled");
            if(activePreviewDocument()!=this||capture()!=initial)throw VbaRuntimeError(3420,"Filter window source changed during Filter event");
            initialFilter=property("la_user_filter_proposal").toString();
        }
        const auto priorCriteria=property("la_filter_by_form_state").toMap();
        if(!initialFilter.trimmed().isEmpty()&&(initialFilter!=priorCriteria.value("filter").toString()||priorCriteria.value("source").toString()!=layout_.recordSource||priorCriteria.value("schema").toLongLong()!=loadedPhysicalSchemaVersion_))
            throw VbaRuntimeError(3251,"Filter window cannot reconstruct this existing expression");
        QVector<linaccess::NativeCriteriaField> fields;QVector<linaccess::NativeCriteriaLabel> labels;QSet<QString> used;QSize surfaceSize;
        if(sheet) {
            const auto* model=dynamic_cast<FormDatasheetModel*>(sheet->model());if(!model)throw VbaRuntimeError(3420,"Filter By Form datasheet source changed");
            auto* header=sheet->horizontalHeader();const int h=qMax(20,header->height());const int rowHeight=qMax(24,sheet->verticalHeader()->defaultSectionSize());int x=0;
            for(int visual=0;visual<header->count();++visual) {
                const int logical=header->logicalIndex(visual);if(sheet->isColumnHidden(logical))continue;
                const int width=qMax(20,header->sectionSize(logical));if(x+width>16384)throw VbaRuntimeError(3251,"Filter By Form datasheet surface exceeds bounds");
                const auto controlName=model->columnNames().value(logical);const auto control=std::find_if(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& entry){return entry.name==controlName;});
                labels.append({model->headerData(logical,Qt::Horizontal,Qt::DisplayRole).toString(),QRect(x,0,width,h),header->font(),Qt::AlignVCenter|Qt::AlignLeft,false});
                if(control!=layout_.controls.cend()&&control->type=="TextBox"&&control->visible&&control->inputMask.isEmpty()) {
                    const int col=columnIndex(control->controlSource,dataColumns_);if(col>=0) {
                        const auto field=dataColumns_[col];const auto key=control->name.toCaseFolded();const auto type=linaccess::nativeCriteriaDaoType(formFindType(col,dataColumns_,dataTypes_,dataColumnTypes_,true).toUpper());
                        if(type&&!used.contains(field.toCaseFolded())&&std::count_if(dataColumns_.cbegin(),dataColumns_.cend(),[&](const auto& name){return name.compare(field,Qt::CaseInsensitive)==0;})==1) {
                            used.insert(field.toCaseFolded());fields.append({key,field,QRect(x,h,width,rowHeight),sheet->font(),type,control->enabled});
                        }
                    }
                }
                x+=width;
            }
            surfaceSize=QSize(x,h+rowHeight+8);
        } else {
          surfaceSize=canvas->size();
          for(const auto& control:layout_.controls) {
            auto* widget=controls_.value(control.name.toCaseFolded()).data();if(!widget||!widget->isVisible()||!canvas->isAncestorOf(widget))continue;
            const QRect rect(widget->mapTo(canvas,QPoint{}),widget->size());
            if(auto* label=qobject_cast<QLabel*>(widget);label&&control.type=="Label") {labels.append({label->text(),rect,label->font(),label->alignment(),label->wordWrap()});continue;}
            auto* line=qobject_cast<QLineEdit*>(widget);const int col=columnIndex(control.controlSource,dataColumns_);
            if(control.type!="TextBox"||!line||line->echoMode()!=QLineEdit::Normal||!line->inputMask().isEmpty()||col<0)continue;
            const auto field=dataColumns_[col];const auto key=control.name.toCaseFolded();const auto type=linaccess::nativeCriteriaDaoType(formFindType(col,dataColumns_,dataTypes_,dataColumnTypes_,true).toUpper());
            if(!type||used.contains(field.toCaseFolded())||std::count_if(dataColumns_.cbegin(),dataColumns_.cend(),[&](const auto& name){return name.compare(field,Qt::CaseInsensitive)==0;})!=1)continue;
            used.insert(field.toCaseFolded());fields.append({key,field,rect,line->font(),type,line->isEnabled()});
          }
        }
        const auto saved=initialFilter.trimmed().isEmpty()?QVariantList{}:priorCriteria.value("rows").toList();
        const bool boundApply=!layout_.events.value("onapplyfilter").trimmed().isEmpty();
        // Direct physical sources share the actual saved-query store. Keep
        // the proposed sort separate until Apply; closing the draft must
        // not reorder the live form.
        QVector<NativeAdvancedFilterField> advancedFields;
        for(int col=0;col<dataColumns_.size();++col) {
            const auto field=dataColumns_[col],type=formFindType(col,dataColumns_,dataTypes_,dataColumnTypes_,true).toUpper();
            if(std::count_if(dataColumns_.cbegin(),dataColumns_.cend(),[&](const auto& other){return other.compare(field,Qt::CaseInsensitive)==0;})==1&&nativeFindFieldKind(type)!=NativeFindFieldKind::Unsupported)
                advancedFields.append({field,col,nativeCriteriaDaoType(type),true});
        }
        const auto currentSort=[&] {
            QVector<QPair<int,Qt::SortOrder>> keys;if(!orderByOn_||orderBy_.trimmed().isEmpty())return keys;
            QStringList names;auto text=accessOrderByClause(orderBy_,dataColumns_,accessDirectOrderQualifier(db_,layout_.recordSource.trimmed(),dataColumns_),&names);
            if(!text.startsWith(" ORDER BY "))throw VbaRuntimeError(3251,"Form sort unavailable");
            text.remove(0,10);
            for(int i=0;i<names.size();++i) {
                const auto prefix=sqlIdentifier(names[i]);if(!text.startsWith(prefix))throw VbaRuntimeError(3251,"Form sort field cannot be represented");
                text.remove(0,prefix.size());auto direction=Qt::AscendingOrder;
                if(text.startsWith(" DESC")){direction=Qt::DescendingOrder;text.remove(0,5);}else if(text.startsWith(" ASC"))text.remove(0,4);
                const auto physical=columnIndex(names[i],dataColumns_);if(physical<0)throw VbaRuntimeError(3420,"Form sort field changed");
                keys.append({physical,direction});if(i+1<names.size()){if(!text.startsWith(','))throw VbaRuntimeError(3251,"Form order list unavailable");text.remove(0,1);}
            }
            if(!text.isEmpty())throw VbaRuntimeError(3251,"Unexpected form sort suffix");return keys;
        };
        std::optional<QVector<QPair<int,Qt::SortOrder>>> pendingSort;std::unique_ptr<NativeAdvancedTableQueryStore> store;NativeCriteriaIO io;bool savedAny=false;
        QPointer<QWidget> projectOwner;for(auto* parent=parentWidget();parent;parent=parent->parentWidget())if(qobject_cast<QMainWindow*>(parent)){projectOwner=parent;break;}
        const bool hadOwner=bool(projectOwner);const auto generation=projectOwner?projectOwner->property("la_project_generation"):QVariant{};
        const auto proveQuery=[&] {
            QSqlQuery liveSchema(db_);if(activePreviewDocument()!=this||capture()!=initial||
               (hadOwner&&(!projectOwner||projectOwner->property("la_project_generation")!=generation))||
               !liveSchema.exec("PRAGMA main.schema_version")||!liveSchema.next()||liveSchema.value(0).toLongLong()!=loadedPhysicalSchemaVersion_)
                throw VbaRuntimeError(3420,"Filter By Form query source changed");
        };
        QSqlQuery schema(db_);schema.prepare("SELECT sql FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE");schema.addBindValue(physicalFormTable_);
        if(schema.exec()&&schema.next()) {
            const auto schemaText=schema.value(0).toString();schema.finish();QStringList physicalFields;const auto physical=db_.record(physicalFormTable_);
            for(int i=0;i<physical.count();++i)physicalFields.append(physical.fieldName(i));
            if(physicalFields==dataColumns_&&!advancedFields.isEmpty()) {
                store=std::make_unique<NativeAdvancedTableQueryStore>(db_,physicalFormTable_,schemaText,physicalFields,advancedFields,proveQuery);
                io.save=[&](QWidget* dialog,const NativeCriteriaWindowResult& draft){
                    const auto advanced=advancedFromCriteriaRows(advancedFields,fields,draft.rows,pendingSort?*pendingSort:currentSort());
                    const bool wrote=store->save(dialog,advanced);savedAny|=wrote;return wrote;
                };
                io.load=[&](QWidget* dialog)->std::optional<QVariantList>{
                    const auto entries=store->load(dialog);if(!entries)return std::nullopt;
                    const auto advanced=compileNativeAdvancedColumns(advancedFields,*entries);
                    const auto rows=criteriaRowsFromAdvanced(advanced,fields);
                    pendingSort=advanced.sort;return rows;
                };
            }
        }
        const auto result=linaccess::nativeFilterCriteriaWindow(this,formName_,surfaceSize,fields,labels,saved,boundApply,io);
        if(savedAny&&projectOwner&&projectOwner->property("la_project_generation")==generation)
            (void)QMetaObject::invokeMethod(projectOwner,"refreshNativeQueryCatalog",Qt::DirectConnection,Q_ARG(QString,db_.connectionName()),Q_ARG(QString,db_.databaseName()));
        const auto proposed=result.filter;const auto accepted=result.rows;
        if(activePreviewDocument()!=this||capture()!=initial)throw VbaRuntimeError(3420,"Filter By Form source changed");
        if(!result.applied) {
            if(boundApply) {
                // A user close has its own documented ApplyType; no
                // filter reload or row mutation occurs in this lane.
                (void)prepareUserFilterEvent(result.valid?proposed:initialFilter,2,capture);
            }
            return;
        }
        const auto actual=boundApply?prepareUserFilterEvent(proposed,proposed.isEmpty()&&(!pendingSort||pendingSort->isEmpty())?0:1,capture):proposed;
        if(pendingSort) {
            QStringList terms;for(const auto key:*pendingSort){
                auto field=dataColumns_.value(key.first);if(field.isEmpty())throw VbaRuntimeError(3420,"Loaded form sort field changed");field.replace(']',"]]");
                terms.append("["+field+"]"+(key.second==Qt::DescendingOrder?" DESC":" ASC"));
            }
            const auto order=terms.join(", ");
            changeFormDatasheetFilterSort(!actual.isEmpty(),!order.isEmpty(),actual.isEmpty(),editor,actual,order);
        } else setFilterState(actual,!actual.isEmpty());
        setProperty("la_form_removed_filter_sort",QVariant{});
        if(sheet&&!closed_&&!openCancelled_&&currentRecordIndex_>0&&!selected.isEmpty())
            if(auto* live=dynamic_cast<FormDatasheetModel*>(sheet->model())) {const int column=live->columnNames().indexOf(selected);if(column>=0&&!sheet->isColumnHidden(column)){const auto cell=live->index(currentRecordIndex_-1,column);if(cell.isValid()){sheet->setCurrentIndex(cell);sheet->scrollTo(cell);}}}
        if(actual==proposed)setProperty("la_filter_by_form_state",QVariantMap{{"filter",proposed},{"source",layout_.recordSource},{"schema",loadedPhysicalSchemaVersion_},{"rows",accepted}});
        else setProperty("la_filter_by_form_state",QVariant{});
        return;
    }
    if(!layout_.events.value("onapplyfilter").trimmed().isEmpty()) {
        const auto proposed=command==208||command==277?normalFormSelectionFilterCriterion(editor,command==277):filter_;
        const QPointer<QLineEdit> target=editor;
        runUserFilterEventCommand(command,proposed,[this,target]{return target?normalFormSearchContext(target):QVariantMap{};},editor);
        return;
    }
    if(command==208||command==277) {
        const auto criterion=normalFormSelectionFilterCriterion(editor,command==277);
        if(criterion.isEmpty())throw linaccess::VbaRuntimeError(2046,"Choose a supported complete bound field to filter");
        setFilterState(criterion,true);
        setProperty("la_form_removed_filter_sort",QVariant{});
    } else if(command==93) {
        const auto [filterEnabled,sortEnabled]=savedFormFilterSortState();
        changeFormDatasheetFilterSort(filterEnabled,sortEnabled,!filterEnabled,editor);
    } else if(command==144) {
        const QVariantMap previous{{"filter",filter_},{"order",orderBy_},{"filter_on",filterOn_},{"order_on",orderByOn_}};
        changeFormDatasheetFilterSort(false,false,true,editor);
        setProperty("la_form_removed_filter_sort",previous);
    }
}

bool AccessFormPreview::canRunFormTextRecordCommand(int command,QLineEdit* editor) const {
    if(command==99||command==207||command==208||command==277||command==93||command==144)return canRunFormTextFilterCommand(command,editor);
    const bool search=command==29||command==30||command==341;
    // These are already supported by the ordinary form record controller,
    // including its bound save, navigation and delete event sequence. The
    // separate user Filter/Sort event pipeline remains outside this lane.
    const bool lifecycle=(command>=65&&command<=68)||command==28||command==97||command==223;
    const int column=(search||lifecycle)?normalFormSearchColumn(editor):normalFormRecordColumn(editor);if(column<0)return false;
    const int rows=recordRows_.size();
    const bool current=currentRecordIndex_>=1&&currentRecordIndex_<=rows&&currentRecordIndex_<=rowIds_.size()&&!rowIds_.value(currentRecordIndex_-1).isNull();
    if(command==163||command==164)return current;
    if(command==30)return rows>0;
    if(command==341)return !findState_.text.isEmpty();
    if(command==29) {
        if(!current||!layout_.allowEdits||editor->isReadOnly()||!linaccess::nativeFindTextType(dataTypes_.value(dataColumns_[column].toCaseFolded())))return false;
        for(const auto& control:layout_.controls)if(control.type=="TextBox"&&controls_.value(control.name.toCaseFolded()).data()==editor)
            return control.visible&&control.format.isEmpty()&&control.inputMask.isEmpty();
        return false;
    }
    if(command>=65&&command<=68) {
        if(rows==0)return false;
        if(command==65)return currentRecordIndex_>0&&(currentRecordIndex_<rows||layout_.allowAdditions);
        if(command==66)return currentRecordIndex_==0||currentRecordIndex_>1;
        return true;
    }
    if(command==28)return layout_.allowAdditions;
    if(command==97)return (currentRecordIndex_==0?layout_.allowAdditions:layout_.allowEdits)&&
        (dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()||!recordFieldEdits_.isEmpty());
    if(command==223)return current&&layout_.allowEdits&&layout_.allowDeletions&&!dirty_&&!insertionStarted_&&
        pendingControls_.isEmpty()&&bufferedTextControls_.isEmpty()&&recordFieldEdits_.isEmpty();
    return false;
}

void AccessFormPreview::runFormTextRecordCommand(int command,QLineEdit* editor) {
    if(activePreviewDocument()!=this||!canRunFormTextRecordCommand(command,editor))
        throw linaccess::VbaRuntimeError(2046,"Form record command is unavailable");
    if(command==99||command==207||command==208||command==277||command==93||command==144){runFormTextFilterCommand(command,editor);return;}
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    if(command==163||command==164) {
        const int col=normalFormRecordColumn(editor);
        if(col<0)throw linaccess::VbaRuntimeError(2046,"Sorting requires an active bound field control");
        auto name=dataColumns_[col];name.replace(']',"]]");setOrderState('['+name+']'+(command==164?" DESC":" ASC"),true);return;
    }
    if(command>=65&&command<=68){const int actions[]{1,0,2,3};navigateFormRecord(actions[command-65],1);return;}
    if(command==28){navigateFormRecord(5,1);return;}
    if(command==97){if(!saveRecord())throw linaccess::VbaRuntimeError(2501,"Record save cancelled");return;}
    if(command==223){deleteCurrentRecord();return;}
    if(command==30){openFindDialog(true,editor);return;}
    if(command==29){openReplaceDialog(editor);return;}
    if(command==341){repeatFind(true);return;}
    throw linaccess::VbaRuntimeError(2046,"Unsupported Form View command");
}

bool AccessFormPreview::canRunFormTextEditCommand(int command,QLineEdit* editor) const {
    if(!editor||clipboardTextEditor(editor)!=editor||!editor->isEnabled())return false;
    if(command==189||command==190)
        return editor->echoMode()==QLineEdit::Normal&&editor->hasSelectedText()&&(command==190||!editor->isReadOnly());
    const auto* mime=QApplication::clipboard()->mimeData();
    return command==191&&!editor->isReadOnly()&&mime&&mime->hasText()&&mime->text().isValidUtf16()&&!mime->text().contains(QChar::Null);
}

int AccessFormPreview::editFormTextSelection(int command,QLineEdit* editor) {
    if(!canRunFormTextEditCommand(command,editor))return 2046;
    // The real editor owns its text change and Access bound-control
    // notifications; this command must not bypass or duplicate them.
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    const QPointer<AccessFormPreview> guarded=this;
    if(command==189)editor->cut();
    else if(command==190)editor->copy();
    else editor->paste();
    return guarded&&!closed_&&!openCancelled_?0:2501;
}

void AccessFormPreview::runFormTextEditCommand(int command,QLineEdit* editor) {
    if(activePreviewDocument()!=this)throw linaccess::VbaRuntimeError(2046,"Form text editor is not active");
    const auto error=editFormTextSelection(command,editor);
    if(error)throw linaccess::VbaRuntimeError(error,"Form text editor command is unavailable");
}

int AccessFormPreview::cutFocusedFormText() {
    return editFormTextSelection(189,clipboardTextEditor(QApplication::focusWidget()));
}

int AccessFormPreview::pasteCurrentFormRectangle(bool menuTarget) {
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    if(closed_||closing_||openCancelled_)return 2046;
    const auto* focus=QApplication::focusWidget();
    if(auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());!menuTarget&&editor&&isAncestorOf(editor))
        return editFormTextSelection(191,editor);
    if(!grid||!grid->isVisible()||!property("la_form_datasheet_active").toBool()||
        !grid->selectionModel()||formDatasheetHasTransientEditor(*grid)||(!menuTarget&&focus!=grid&&focus!=grid->viewport()))return 2046;
    const auto pasteRect=grid->property("la_form_extend_selection").toMap();
    if(!pasteRect.value("selected").toBool()) {
        // Ordinary navigation-mode paste uses the existing checked
        // single-field buffer, including the current virtual new row.
        if(recordSelected_||grid->property("la_form_column_anchor").isValid()||!pasteRect.isEmpty())return 2046;
        const auto* mime=QApplication::clipboard()->mimeData();
        auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());const auto cell=grid->currentIndex();
        if(!mime||!mime->hasText()||mime->hasFormat(linaccess::nativeGridMime)||mime->hasFormat(linaccess::nativeRecordMime)||
           !model||!cell.isValid()||
           !((currentRecordIndex_>0&&cell.row()+1==currentRecordIndex_)||(currentRecordIndex_==0&&model->isNewRow(cell.row())))||
           !(model->flags(cell)&Qt::ItemIsEditable)||!model->navigationPasteColumn(cell))return 2046;
        const auto text=mime->text();
        if(!text.isValidUtf16()||text.contains(QChar::Null)||text.contains('\t')||text.contains('\r')||text.contains('\n'))return 13;
        ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
        const QPointer<AccessFormPreview> guarded=this;
        const bool ok=model->setData(cell,text,Qt::EditRole);
        if(!ok&&guarded&&!closed_&&status_)status_->setText("Feld konnte nicht eingefügt werden.");
        return ok&&guarded&&!closed_&&!openCancelled_?0:2501;
    }
    const auto refuse=[&](int error){if(status_)status_->setText("Feldbereich konnte nicht eingefügt werden.");return error;};
    const auto* mime=QApplication::clipboard()->mimeData();
    const bool typed=mime&&mime->hasFormat(linaccess::nativeGridMime);
    auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());
    const bool programmatic=pasteRect.value("programmatic").toBool();
    const int top=programmatic?pasteRect.value("rectTop").toInt():qMin(pasteRect.value("row").toInt(),pasteRect.value("endRow").toInt());
    const int left=programmatic?pasteRect.value("rectLeft").toInt():qMin(pasteRect.value("column").toInt(),pasteRect.value("endColumn").toInt());
    const int height=programmatic?pasteRect.value("rectHeight").toInt():qAbs(pasteRect.value("row").toInt()-pasteRect.value("endRow").toInt())+1;
    const int width=programmatic?pasteRect.value("rectWidth").toInt():qAbs(pasteRect.value("column").toInt()-pasteRect.value("endColumn").toInt())+1;
    if(!model||!mime||(!typed&&!mime->hasText())||mime->hasFormat(linaccess::nativeRecordMime)||
       !property("la_form_column_range_capable").toBool()||!linaccess::nativeFormColumnRangeEventFree(layout_)||
       !canChangeFormDatasheetPresentation()||recordSelected_||grid->property("la_form_column_anchor").isValid()||
       dataTruncated_||top<0||top>=recordRows_.size()||top+1!=currentRecordIndex_||height!=1||left<0||width<1||width>255||
       grid->selectionModel()->selectedIndexes().size()!=width) {
        return refuse(3251);
    }
    const auto text=mime->text();
    QStringList incoming,fields,typedNames,physicalNames,types;QSet<int> physicalFields;QVector<int> visible;
    QVector<QVariant> typedRow,typedStorage;std::vector<linaccess::VbaValue> typedValues;
    bool valid=typed||(text.size()<=4*1024*1024&&text.isValidUtf16()&&!text.contains(QChar::Null));
    if(typed)try {
        const auto rows=linaccess::nativeGridDecodeBlock(mime->data(linaccess::nativeGridMime),&typedNames);
        valid=rows.size()==1&&rows.front().size()==width&&typedNames.size()==width;
        if(valid)typedRow=rows.front();
    }catch(const std::exception&){valid=false;}
    else if(valid)try {
        const auto utf8=text.toUtf8();const auto rows=linaccess::parseTsvDetailed(std::string_view(utf8.constData(),utf8.size()));
        valid=rows.size()==1&&rows.front().size()==static_cast<std::size_t>(width);
        if(valid)for(const auto& part:rows.front()) {
            const auto cell=QString::fromUtf8(part.value.data(),part.value.size());
            // A plain nonempty field is unambiguous in this
            // lane. Empty/Null and multiline transport are
            // separate typed clipboard requirements.
            if(cell.isEmpty()||cell.contains(QChar::Null)||cell.contains('\r')||cell.contains('\n')||cell.contains('\t')) {valid=false;break;}
            incoming.append(cell);
        }
    }catch(const std::exception&){valid=false;}
    for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
        const int logical=grid->horizontalHeader()->logicalIndex(visual);if(!grid->isColumnHidden(logical))visible.append(logical);
    }
    if(left+width>visible.size())valid=false;
    if(valid)for(int col=left;col<left+width;++col) {
        const auto index=model->index(top,visible[col]);const auto name=model->columnNames().value(visible[col]);
        if(!grid->selectionModel()->isSelected(index)||!(model->flags(index)&Qt::ItemIsEditable)||!model->navigationPasteColumn(index)) {valid=false;break;}
        int field=-1;
        for(const auto& control:layout_.controls)if(control.name==name) {
            if(field>=0||control.type!="TextBox"){valid=false;break;}
            field=columnIndex(control.controlSource,dataColumns_);
        }
        if(!valid||field<0||physicalFields.contains(field)){valid=false;break;}
        physicalFields.insert(field);fields.append(name);
        const auto physical=dataColumns_.at(field);physicalNames.append(physical);
        const auto type=dataTypes_.value(physical.toCaseFolded());types.append(type);
        if(typed)try {
            const int offset=col-left;const auto& raw=typedRow.at(offset);
            if(typedNames.value(offset).compare(physical,Qt::CaseInsensitive)!=0)
                throw linaccess::VbaRuntimeError(13,"Typed rectangle field name mismatch");
            linaccess::VbaValue value;
            if(raw.isNull())value=linaccess::VbaValue{};
            else if(type=="CURRENCY_TICKS"&&raw.metaType()==QMetaType::fromType<linaccess::NativeGridCurrency>())
                value=linaccess::VbaValue::currency(raw.value<linaccess::NativeGridCurrency>().units);
            else if((type=="INTEGER1"||type=="INTEGER2"||type=="INTEGER4")&&raw.metaType().id()==QMetaType::LongLong)
                value=linaccess::qtFieldValue(raw,type);
            else if((type=="DATE"||type=="DATETIME")&&raw.metaType().id()==QMetaType::QString)
                value=linaccess::qtFieldValue(raw,type);
            else if((type=="TEXT"||type.startsWith("VARCHAR")||type.startsWith("CHAR")||type=="CLOB")&&raw.metaType().id()==QMetaType::QString)
                value=linaccess::VbaValue::string(raw.toString().toUtf8().toStdString());
            else throw linaccess::VbaRuntimeError(13,"Typed rectangle field storage mismatch");
            const auto storage=boundFieldSqlValue(value,physical,type);
            if(raw.isNull()!=storage.isNull()||(!raw.isNull()&&
                ((type=="CURRENCY_TICKS"&&storage.toLongLong()!=raw.value<linaccess::NativeGridCurrency>().units)||
                 (type!="CURRENCY_TICKS"&&storage!=raw))))
                throw linaccess::VbaRuntimeError(13,"Typed rectangle would change source value");
            typedValues.push_back(std::move(value));typedStorage.append(storage);
        }catch(const std::exception&){valid=false;break;}
    }
    const auto identity=rowIds_.value(top);
    if(!valid||identity.isNull()||fields.size()!=width||(typed?typedValues.size()!=static_cast<std::size_t>(width):incoming.size()!=width))return refuse(13);
    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
    const QPointer<AccessFormPreview> guarded=this;const QPointer<QTableView> sheet=grid;const QPointer<FormDatasheetModel> guardedModel=model;
    const auto sameRecord=[&]{
        return guarded&&sheet&&guardedModel&&sheet->model()==guardedModel&&!closed_&&!openCancelled_&&
            currentRecordIndex_==top+1&&rowIds_.value(top)==identity&&property("la_form_column_range_capable").toBool();
    };
    clearRecordSelection();
    for(int i=0;i<fields.size();++i) {
        if(!sameRecord()){valid=false;break;}
        const auto index=guardedModel->index(top,guardedModel->columnNames().indexOf(fields[i]));
        if(!index.isValid()||!(guardedModel->flags(index)&Qt::ItemIsEditable)||!guardedModel->navigationPasteColumn(index)){valid=false;break;}
        if(typed)try {
            setFieldValue(fields[i].toUtf8().toStdString(),typedValues[i]);
            if(!sameRecord()){valid=false;break;}
            const auto actual=boundFieldSqlValue(getFieldValue(fields[i].toUtf8().toStdString()),physicalNames[i],types[i]);
            if(actual.isNull()!=typedStorage[i].isNull()||actual!=typedStorage[i]){valid=false;break;}
        }catch(const std::exception&){valid=false;break;}
        else if(!guardedModel->setData(index,incoming[i],Qt::EditRole)){valid=false;break;}
    }
    if(valid&&typed&&sameRecord())refreshFormDatasheet();
    if(!valid) {
        if(sameRecord()) {
            (void)undoFormEdit();if(guarded&&!closed_)return refuse(2501);
        }
        return 2501;
    }
    return sameRecord()?0:2501;
}

bool AccessFormPreview::eventFilter(QObject* watched,QEvent* event) {
    const auto surface=watched->objectName();
    // Access 2003's Filter For field is part of the bound control's
    // shortcut menu, not a second filter editor or a record write.
    if(event->type()==QEvent::ContextMenu&&activePreviewDocument()==this) {
        auto* editor=qobject_cast<QLineEdit*>(watched);int col=normalFormFilterColumn(editor);
        QTableView* sheet=nullptr;
        if(col<0&&directTable_&&surface=="access-form-datasheet-viewport") {
            auto* candidate=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
            auto* rightClick=static_cast<QContextMenuEvent*>(event);
            if(candidate&&watched==candidate->viewport()&&candidate->isVisible()&&
               (rightClick->reason()!=QContextMenuEvent::Mouse||candidate->indexAt(rightClick->pos())==candidate->currentIndex())&&
               !currentFormDatasheetFilterCriterion(false).isEmpty()) {
                const auto proof=datasheetUserFilterContext(candidate);col=columnIndex(proof.value("field").toString(),dataColumns_);
                if(col>=0)sheet=candidate;
            }
        }
        if(col>=0&&currentRecordIndex_>0&&currentRecordIndex_<=rowIds_.size()&&!rowIds_[currentRecordIndex_-1].isNull()) {
            const auto type=formFindType(col,dataColumns_,dataTypes_,dataColumnTypes_,true).toUpper();
            const int daoType=linaccess::nativeCriteriaDaoType(type);
            const auto context=sheet?datasheetUserFilterContext(sheet):normalFormSearchContext(editor);
            if(daoType&&!context.isEmpty()) {
                const QPointer<QLineEdit> target=editor;const QPointer<QTableView> grid=sheet;
                const QPointer<AccessFormPreview> document=this;
                // Parent a grid popup to the form, not the table: its input
                // must never be confused with a transient cell editor.
                auto* menu=sheet?new QMenu(this):editor->createStandardContextMenu();menu->setParent(sheet?static_cast<QWidget*>(this):editor,menu->windowFlags());menu->setAttribute(Qt::WA_DeleteOnClose);menu->setObjectName("access-form-filter-context");if(!sheet)menu->addSeparator();
                const QPointer<QMenu> popup=menu;auto recorded=std::make_shared<QVariantMap>(context);
                const auto capture=[this,target,grid,document]{if(!document)return QVariantMap{};return grid?datasheetUserFilterContext(grid):target?normalFormSearchContext(target):QVariantMap{};};
                const auto valid=[this,target,grid,document,recorded,capture]{return document&&activePreviewDocument()==this&&
                    (grid?(supportsFormDatasheetFilterCommand()&&!currentFormDatasheetFilterCriterion(false).isEmpty()):target&&normalFormFilterColumn(target)>=0)&&capture()==*recorded;};
                for(const auto& item:QVector<QPair<int,QString>>{{208,"Auswahlbasierter Filter"},{277,"Auswahlausschließender Filter"},{144,"Filter/Sortierung entfernen"}}) {
                    auto* action=menu->addAction(item.second);action->setEnabled(sheet?canRunFormDatasheetEditCommand(item.first):canRunFormTextFilterCommand(item.first,editor));
                    action->setObjectName("access-context-filter-"+QString::number(item.first));
                    connect(action,&QAction::triggered,this,[this,valid,target,grid,command=item.first] {
                        if(!valid())return;try{if(grid)runFormDatasheetEditCommand(command);else runFormTextFilterCommand(command,target);}catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText("Filter nicht angewendet ("+QString::number(error.number)+").");}
                    });
                }
                auto* entry=new QWidgetAction(menu);auto* row=new QWidget(menu);auto* layout=new QHBoxLayout(row);layout->setContentsMargins(8,3,8,3);
                auto* label=new QLabel("Filtern nach:",row);auto* input=new linaccess::NativeFilterForInput(row);input->setObjectName("access-form-filter-for-input");input->setAccessibleName("Filtern nach");input->setMaxLength(8192);label->setBuddy(input);layout->addWidget(label);layout->addWidget(input);entry->setDefaultWidget(row);menu->addAction(entry);
                const QPointer<linaccess::NativeFilterForInput> expression=input;
                input->submit=[this,valid,target,grid,document,popup,expression,recorded,capture,daoType](bool close) {
                    if(!document||!popup||!expression)return;
                    if(!valid()){popup->close();return;}
                    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                    try {
                        const int column=grid?columnIndex(recorded->value("field").toString(),dataColumns_):normalFormFilterColumn(target);if(column<0)throw linaccess::VbaRuntimeError(2046,"Filter For field unavailable");
                        const auto criterion=QString::fromStdString(linaccess::nativeBuildCriteria({linaccess::VbaValue::string(dataColumns_[column].toStdString()),linaccess::VbaValue::integer(daoType),linaccess::VbaValue::string(expression->text().toStdString())}).asText());
                        const auto proposed=filterOn_&&!filter_.trimmed().isEmpty()?"("+filter_+") AND ("+criterion+")":criterion;
                        if(proposed.size()>32768)throw linaccess::VbaRuntimeError(3251,"Filter criteria too large");
                        if(!layout_.events.value("onapplyfilter").trimmed().isEmpty())
                            runUserFilterEventCommand(208,proposed,capture,target);
                        else {setFilterState(proposed,true);setProperty("la_form_removed_filter_sort",QVariant{});}
                        if(!document||!popup||!expression)return;
                        if(grid&&!closed_&&!openCancelled_&&currentRecordIndex_>0) {
                            if(auto* live=dynamic_cast<FormDatasheetModel*>(grid->model())) {
                                const int column=live->columnNames().indexOf(recorded->value("control").toString());
                                if(column>=0&&!grid->isColumnHidden(column)) {const auto cell=live->index(currentRecordIndex_-1,column);if(cell.isValid()){grid->setCurrentIndex(cell);grid->scrollTo(cell);}}
                            }
                        }
                        if(close||(!target&&!grid)||closed_){popup->close();return;}
                        *recorded=capture();if(recorded->isEmpty()){popup->close();return;}
                        expression->clear();expression->setFocus();
                    }catch(const linaccess::VbaRuntimeError& error) {
                        if(document&&status_)status_->setText("Filter nicht angewendet ("+QString::number(error.number)+").");
                        if(popup&&close&&(error.number==2501||error.number==3420||error.number==2046))popup->close();
                    }catch(const std::exception&){if(document&&status_)status_->setText("Filter nicht angewendet.");}
                };
                menu->popup(static_cast<QContextMenuEvent*>(event)->globalPos());event->accept();return true;
            }
        }
    }
    if(surface=="access-form-continuous"||surface=="access-form-continuous-viewport") {
        auto* list=findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);
        if(!list||(watched!=list&&watched!=list->viewport())||!property("la_form_continuous_active").toBool())return QDialog::eventFilter(watched,event);
        if(watched==list->viewport()&&event->type()==QEvent::MouseButtonPress)clearRecordSelection();
        if(watched==list&&event->type()==QEvent::KeyPress) {
            auto* key=static_cast<QKeyEvent*>(event);const auto modifiers=key->modifiers()&~Qt::KeypadModifier;
            const bool recordShortcut=(key->key()==Qt::Key_Minus&&modifiers==Qt::ControlModifier)||
                (key->key()==Qt::Key_Plus&&(modifiers==Qt::ControlModifier||modifiers==(Qt::ControlModifier|Qt::ShiftModifier)))||
                (key->key()==Qt::Key_Equal&&modifiers==(Qt::ControlModifier|Qt::ShiftModifier));
            if(recordShortcut||(recordSelected_&&((key->key()==Qt::Key_Delete&&modifiers==Qt::NoModifier)||
               (key->key()==Qt::Key_C&&modifiers==Qt::ControlModifier)))) {
                if(linkedSubform_) {
                    // A keyboard event on the embedded continuous row list
                    // belongs to that child, not the active top-level window.
                    // Keep the existing checked record commands; never
                    // dispatch the selected child's delete to its master.
                    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                    try {
                        if(key->key()==Qt::Key_C)copyCurrentRecord();
                        else if(key->key()==Qt::Key_Delete||key->key()==Qt::Key_Minus)deleteCurrentRecord();
                        else navigateFormRecord(5,1);
                    } catch(const linaccess::VbaRuntimeError& error) {
                        if(status_)status_->setText("Datensatzbefehl nicht durchgeführt ("+QString::number(error.number)+").");
                    } catch(const std::exception&) {
                        if(status_)status_->setText("Datensatzbefehl nicht durchgeführt.");
                    }
                } else (void)handleDocumentKey(key);
                event->accept();return true;
            }
            if(recordSelected_&&key->key()==Qt::Key_Escape&&modifiers==Qt::NoModifier){clearRecordSelection();event->accept();return true;}
            if(recordSelected_&&key->key()!=Qt::Key_Control&&key->key()!=Qt::Key_Shift&&key->key()!=Qt::Key_Alt)clearRecordSelection();
        }
        return QDialog::eventFilter(watched,event);
    }
    if(surface=="access-form-datasheet-column-header") {
        auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        if(!grid||watched!=grid->horizontalHeader()->viewport())return QDialog::eventFilter(watched,event);
        auto* header=grid->horizontalHeader();auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());
        const auto rankOf=[&](int logical) {
            int rank=0;
            for(int visual=0;visual<header->count();++visual) {
                const int column=header->logicalIndex(visual);if(grid->isColumnHidden(column))continue;
                if(column==logical)return rank;
                ++rank;
            }
            return -1;
        };
        const auto canSelectColumns=[&] {
            return model&&canChangeFormDatasheetPresentation()&&!dataTruncated_&&currentRecordIndex_>0&&
                currentRecordIndex_<=recordRows_.size()&&recordRows_.size()<=1000000&&
                ((!property("la_form_datasheet_editable").toBool()&&
                  (!directTable_||(!layout_.allowEdits&&!layout_.allowAdditions&&!layout_.allowDeletions)))||
                 (property("la_form_column_range_capable").toBool()&&linaccess::nativeFormColumnRangeEventFree(layout_)));
        };
        const auto selecting=watched->property("la_form_header_selection_drag").toMap();
        if(!selecting.isEmpty()) {
            auto* guide=header->viewport()->findChild<QRubberBand*>("access-form-column-move-guide",Qt::FindDirectChildrenOnly);
            const auto stop=[&]{watched->setProperty("la_form_header_selection_drag",QVariant{});if(guide)guide->hide();};
            const auto stable=[&] {
                return canSelectColumns()&&currentRecordIndex_==selecting.value("record").toInt()&&
                    header->offset()==selecting.value("offset").toInt()&&
                    grid->property("la_form_header_serial").toULongLong()==selecting.value("serial").toULongLong()&&
                    grid->property("la_form_column_anchor").isValid()&&
                    grid->property("la_form_column_anchor").toInt()==selecting.value("anchor").toInt();
            };
            const auto block=selecting.value("blockMove").toBool();
            const auto blockStart=qMin(selecting.value("anchor").toInt(),selecting.value("tail").toInt());
            const auto blockEnd=qMax(selecting.value("anchor").toInt(),selecting.value("tail").toInt());
            const auto dropBoundary=[&](const QPoint& point) {
                // Commit only a fully visible, canonical header order.
                if(!stable()||!header->sectionsMovable()||!header->viewport()->rect().contains(point)||
                    grid->property("la_form_column_tail").toInt()!=selecting.value("tail").toInt()||
                    model->columnNames()!=selecting.value("names").toStringList()||blockStart<0||blockEnd>=header->count())return -1;
                for(int i=0;i<header->count();++i)if(header->logicalIndex(i)!=i||grid->isColumnHidden(i))return -1;
                const int logical=header->logicalIndexAt(point);if(logical<0)return -1;
                const int boundary=logical+(point.x()>=header->sectionViewportPosition(logical)+header->sectionSize(logical)/2?1:0);
                return boundary>=blockStart&&boundary<=blockEnd+1?-1:boundary;
            };
            if(event->type()==QEvent::Hide||event->type()==QEvent::UngrabMouse||event->type()==QEvent::Leave||
                event->type()==QEvent::MouseButtonPress||event->type()==QEvent::MouseButtonDblClick)stop();
            else if(event->type()==QEvent::MouseButtonRelease) {
                const auto* mouse=static_cast<QMouseEvent*>(event);
                if(mouse->button()==Qt::LeftButton) {
                    const int boundary=block&&selecting.value("moved").toBool()?dropBoundary(mouse->position().toPoint()):-1;
                    stop();
                    if(boundary>=0)try {
                        auto candidate=layout_;auto names=model->columnNames();
                        const auto selected=names.value(grid->currentIndex().column());
                        const auto count=blockEnd-blockStart+1;const auto moving=names.mid(blockStart,count);
                        for(int i=0;i<count;++i)names.removeAt(blockStart);
                        const int insertion=boundary>blockEnd?boundary-count:boundary;
                        if(insertion<0||insertion>names.size())throw linaccess::VbaRuntimeError(3251,"Invalid column block insertion");
                        for(int i=0;i<moving.size();++i)names.insert(insertion+i,moving[i]);
                        for(int i=0;i<names.size();++i) {
                            auto field=std::find_if(candidate.controls.begin(),candidate.controls.end(),[&](const auto& entry){return entry.name==names[i];});
                            if(field==candidate.controls.end())throw linaccess::VbaRuntimeError(3251,"Datasheet order evidence changed");
                            field->datasheetColumnOrder=i+1;
                        }
                        commitFormDatasheetColumns(std::move(candidate),selected);
                    }catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText("Spaltenansicht nicht geändert ("+QString::number(error.number)+").");}
                    event->accept();return true;
                }
            } else if(event->type()==QEvent::MouseMove) {
                const auto* mouse=static_cast<QMouseEvent*>(event);
                if(!stable()||!mouse->buttons().testFlag(Qt::LeftButton))stop();
                else if(!block) {
                    const int end=rankOf(header->logicalIndexAt(mouse->position().toPoint()));
                    if(end>=0&&qint64(qAbs(end-selecting.value("anchor").toInt())+1)*recordRows_.size()<=1000000) {
                        grid->setProperty("la_form_column_tail",end);syncFormDatasheetSelection();
                    }
                } else {
                    auto gesture=selecting;
                    if((mouse->position().toPoint()-selecting.value("origin").toPoint()).manhattanLength()>=QApplication::startDragDistance())gesture.insert("moved",true);
                    watched->setProperty("la_form_header_selection_drag",gesture);
                    const int boundary=gesture.value("moved").toBool()?dropBoundary(mouse->position().toPoint()):-1;
                    if(boundary>=0) {
                        if(!guide){guide=new QRubberBand(QRubberBand::Line,header->viewport());guide->setObjectName("access-form-column-move-guide");guide->setAttribute(Qt::WA_TransparentForMouseEvents);}
                        const int x=boundary==header->count()?header->sectionViewportPosition(boundary-1)+header->sectionSize(boundary-1):header->sectionViewportPosition(boundary);
                        guide->setGeometry(qBound(0,x,qMax(0,header->viewport()->width()-2)),0,2,header->viewport()->height());guide->show();guide->raise();
                    } else if(guide)guide->hide();
                }
                event->accept();return true;
            }
        }
        if(event->type()==QEvent::MouseButtonPress||event->type()==QEvent::MouseButtonDblClick) {
            const auto* mouse=static_cast<QMouseEvent*>(event);
            if(mouse->button()!=Qt::LeftButton)return QDialog::eventFilter(watched,event);
            const auto pending=grid->property("la_form_pending_gesture").toMap();
            if(!pending.isEmpty())finishFormDatasheetHeaderGesture(grid,pending);
            if(!model||!canChangeFormDatasheetPresentation()){event->accept();return true;}
            updateFormDatasheetHeaderInteraction();
            const auto serial=grid->property("la_form_header_serial").toULongLong()+1;grid->setProperty("la_form_header_serial",serial);
            const auto names=model->columnNames();const int logical=header->logicalIndexAt(mouse->position().toPoint());
            if(logical<0||logical>=names.size())return QDialog::eventFilter(watched,event);
            const auto pick=mouse->position().toPoint();const int sectionLeft=header->sectionViewportPosition(logical);
            const int gripMargin=qMax(2,header->style()->pixelMetric(QStyle::PM_HeaderGripMargin,nullptr,header));
            const bool interior=event->type()==QEvent::MouseButtonPress&&mouse->modifiers()==Qt::NoModifier&&
                pick.x()-sectionLeft>gripMargin&&sectionLeft+header->sectionSize(logical)-pick.x()>gripMargin;
            const int rank=rankOf(logical);
            if(interior&&rank>=0&&canSelectColumns()) {
                const auto oldAnchor=grid->property("la_form_column_anchor");const int tail=grid->property("la_form_column_tail").toInt();
                const bool already=oldAnchor.isValid()&&rank>=qMin(oldAnchor.toInt(),tail)&&rank<=qMax(oldAnchor.toInt(),tail);
                if(already&&oldAnchor.toInt()!=tail) {
                    // The second drag moves the contiguous selected block
                    // as a single checked presentation operation, not a row write.
                    watched->setProperty("la_form_header_selection_drag",QVariantMap{{"anchor",oldAnchor},{"tail",tail},{"record",currentRecordIndex_},{"offset",header->offset()},{"serial",serial},{"blockMove",true},{"names",names},{"origin",pick},{"moved",false}});
                    event->accept();return true;
                }
                if(!already) {
                    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                    const QPointer<AccessFormPreview> guarded=this;const QPointer<QTableView> sheet=grid;const QPointer<FormDatasheetModel> guardedModel=model;
                    const int record=currentRecordIndex_;
                    const auto stable=[&]{return guarded&&sheet&&guardedModel&&sheet->model()==guardedModel&&canSelectColumns()&&
                        currentRecordIndex_==record&&sheet->property("la_form_header_serial").toULongLong()==serial;};
                    grid->setFocus(Qt::MouseFocusReason);
                    if(stable()) {
                        clearRecordSelection();
                        if(stable()) {
                            {const QSignalBlocker blocked(grid->selectionModel());grid->selectionModel()->setCurrentIndex(
                                model->index(record-1,logical),QItemSelectionModel::ClearAndSelect);}
                            grid->setProperty("la_form_column_anchor",rank);grid->setProperty("la_form_column_tail",rank);
                            watched->setProperty("la_form_header_selection_drag",QVariantMap{{"anchor",rank},{"record",record},{"offset",header->offset()},{"serial",serial}});
                            syncFormDatasheetSelection();
                        }
                    }
                    event->accept();return true;
                }
                // A subsequent drag of an already selected single
                // column uses the existing checked layout gesture.
            }
            if(event->type()==QEvent::MouseButtonDblClick) {
                // A double-click at the drag handle is the Access Best Fit
                // path, using the same proven native visible-text command.
                const int x=mouse->position().toPoint().x(),left=header->sectionViewportPosition(logical);
                const int right=left+header->sectionSize(logical),margin=header->style()->pixelMetric(QStyle::PM_HeaderGripMargin,nullptr,header);
                int target=-1;
                if(std::abs(x-right)<=qMax(2,margin))target=logical;
                else if(std::abs(x-left)<=qMax(2,margin)&&header->visualIndex(logical)>0)target=header->logicalIndex(header->visualIndex(logical)-1);
                if(target>=0&&target<names.size()) {
                    watched->setProperty("la_form_header_gesture",QVariant{});
                    try{setFormDatasheetColumnProperty(names[target],"columnwidth",linaccess::VbaValue::integer(-2));}
                    catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText("Spaltenbreite nicht geändert ("+QString::number(error.number)+").");}
                    event->accept();return true;
                }
            }
            QStringList order;QVariantList widths;
            for(int i=0;i<names.size();++i){order.append(names.value(header->logicalIndex(i)));widths.append(grid->columnWidth(i));}
            const auto point=mouse->position().toPoint();const int left=header->sectionViewportPosition(logical);
            const int margin=qMax(2,header->style()->pixelMetric(QStyle::PM_HeaderGripMargin,nullptr,header));
            const bool click=event->type()==QEvent::MouseButtonPress&&mouse->modifiers()==Qt::NoModifier&&
                point.x()-left>margin&&left+header->sectionSize(logical)-point.x()>margin;
            watched->setProperty("la_form_header_gesture",QVariantMap{{"names",names},{"order",order},{"widths",widths},{"pressed",logical},{"record",currentRecordIndex_},{"serial",serial},{"click",click},{"origin",point}});
        } else if(event->type()==QEvent::MouseMove) {
            auto gesture=watched->property("la_form_header_gesture").toMap();const auto* mouse=static_cast<QMouseEvent*>(event);
            if(gesture.value("click").toBool()&&(!mouse->buttons().testFlag(Qt::LeftButton)||
                (mouse->position().toPoint()-gesture.value("origin").toPoint()).manhattanLength()>=QApplication::startDragDistance())) {
                gesture.insert("click",false);watched->setProperty("la_form_header_gesture",gesture);
            }
        } else if(event->type()==QEvent::MouseButtonRelease) {
            const auto* mouse=static_cast<QMouseEvent*>(event);
            if(mouse->button()==Qt::LeftButton) {
                auto gesture=watched->property("la_form_header_gesture").toMap();watched->setProperty("la_form_header_gesture",QVariant{});
                if(!gesture.isEmpty()) {
                    const auto point=mouse->position().toPoint();
                    if(gesture.value("click").toBool()&&(header->logicalIndexAt(point)!=gesture.value("pressed").toInt()||
                       (point-gesture.value("origin").toPoint()).manhattanLength()>=QApplication::startDragDistance()||
                       mouse->modifiers()!=Qt::NoModifier))gesture.insert("click",false);
                    grid->setProperty("la_form_pending_gesture",gesture);
                    const QPointer<AccessFormPreview> self=this;const QPointer<QTableView> sheet=grid;
                    QTimer::singleShot(0,this,[self,sheet,gesture]{if(self&&sheet)self->finishFormDatasheetHeaderGesture(sheet,gesture);});
                }
            }
        } else if(event->type()==QEvent::Hide)watched->setProperty("la_form_header_gesture",QVariant{});
        return QDialog::eventFilter(watched,event);
    }
    if(surface=="access-form-datasheet"||surface=="access-form-datasheet-viewport"||surface=="access-form-datasheet-row-selector") {
        auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        if(!grid||(watched!=grid&&watched!=grid->viewport()&&watched!=grid->verticalHeader()->viewport()))return QDialog::eventFilter(watched,event);
        if(watched==grid->viewport()) {
            auto* viewport=grid->viewport();
            auto* sheetModel=dynamic_cast<FormDatasheetModel*>(grid->model());
            const auto rankOf=[&](int logical) {
                int rank=0;for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
                    const int col=grid->horizontalHeader()->logicalIndex(visual);if(grid->isColumnHidden(col))continue;
                    if(col==logical)return rank;
                    ++rank;
                }
                return -1;
            };
            const auto canSelectCells=[&] {
                return sheetModel&&canChangeFormDatasheetPresentation()&&!dataTruncated_&&!recordRows_.isEmpty()&&
                    ((!property("la_form_datasheet_editable").toBool()&&
                      (!directTable_||(!layout_.allowEdits&&!layout_.allowAdditions&&!layout_.allowDeletions)))||
                     (property("la_form_column_range_capable").toBool()&&linaccess::nativeFormColumnRangeEventFree(layout_)));
            };
            const auto cellDrag=viewport->property("la_form_cell_selection_drag").toMap();
            if(!cellDrag.isEmpty()) {
                const auto stop=[&]{viewport->setProperty("la_form_cell_selection_drag",QVariant{});};
                if(event->type()==QEvent::Hide||event->type()==QEvent::UngrabMouse||event->type()==QEvent::Leave||
                    event->type()==QEvent::MouseButtonPress||event->type()==QEvent::MouseButtonDblClick)stop();
                else if(event->type()==QEvent::MouseButtonRelease) {
                    const auto* mouse=static_cast<QMouseEvent*>(event);
                    if(mouse->button()==Qt::LeftButton){stop();event->accept();return true;}
                } else if(event->type()==QEvent::MouseMove) {
                    const auto* mouse=static_cast<QMouseEvent*>(event);
                    auto rectangle=grid->property("la_form_extend_selection").toMap();
                    const int row=cellDrag.value("row").toInt(),column=cellDrag.value("column").toInt();
                    if(!canSelectCells()||!mouse->buttons().testFlag(Qt::LeftButton)||recordSelected_||
                       currentRecordIndex_!=row+1||!rectangle.value("programmatic").toBool()||!rectangle.value("selected").toBool()||
                       rectangle.value("row").toInt()!=row||rectangle.value("column").toInt()!=column||
                       grid->property("la_form_header_serial").toULongLong()!=cellDrag.value("serial").toULongLong())stop();
                    else {
                        const auto end=grid->indexAt(mouse->position().toPoint());const int endColumn=rankOf(end.column());
                        if(end.isValid()&&end.row()<recordRows_.size()&&endColumn>=0&&
                            qint64(qAbs(end.row()-row)+1)*(qAbs(endColumn-column)+1)<=1000000) {
                            rectangle.insert("rectTop",qMin(row,end.row()));rectangle.insert("rectLeft",qMin(column,endColumn));
                            rectangle.insert("rectHeight",qAbs(end.row()-row)+1);rectangle.insert("rectWidth",qAbs(endColumn-column)+1);
                            grid->setProperty("la_form_extend_selection",rectangle);syncFormDatasheetSelection();
                        }
                    }
                    event->accept();return true;
                }
            }
            if(event->type()==QEvent::MouseButtonPress) {
                const auto* mouse=static_cast<QMouseEvent*>(event);const auto point=mouse->position().toPoint();
                const auto cell=grid->indexAt(point);const auto bounds=grid->visualRect(cell);
                // Access uses the left field edge for selection, distinct
                // from an ordinary click in the editor or lookup/checkbox.
                if(mouse->button()==Qt::LeftButton&&mouse->modifiers()==Qt::NoModifier&&canSelectCells()&&
                   cell.isValid()&&cell.row()<recordRows_.size()&&rankOf(cell.column())>=0&&bounds.contains(point)&&
                   point.x()-bounds.left()<=3&&!sheetModel->lookupColumn(cell)&&!cell.data(Qt::CheckStateRole).isValid()) {
                    const int target=cell.row()+1;const auto sourceRow=recordRows_.value(target-1);
                    const auto identity=directTable_?rowIds_.value(target-1):QVariant{};
                    const auto field=sheetModel->columnNames().value(cell.column());
                    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                    const QPointer<AccessFormPreview> guarded=this;const QPointer<QTableView> sheet=grid;const QPointer<FormDatasheetModel> guardedModel=sheetModel;
                    clearRecordSelection();
                    if(target!=currentRecordIndex_)selectRecord(target);
                    if(guarded&&sheet&&guardedModel&&sheet->model()==guardedModel&&canSelectCells()&&
                       currentRecordIndex_==target&&recordRows_.value(target-1)==sourceRow&&
                       (identity.isNull()||rowIds_.value(target-1)==identity)) {
                        const int logical=guardedModel->columnNames().indexOf(field);const int rank=rankOf(logical);
                        if(rank>=0) {
                            sheet->setFocus(Qt::MouseFocusReason);
                            if(guarded&&sheet&&guardedModel&&sheet->model()==guardedModel&&canSelectCells()&&currentRecordIndex_==target&&
                               guardedModel->columnNames().value(logical)==field&&rankOf(logical)==rank&&recordRows_.value(target-1)==sourceRow) {
                                {const QSignalBlocker blocked(sheet->selectionModel());sheet->selectionModel()->setCurrentIndex(
                                    guardedModel->index(target-1,logical),QItemSelectionModel::ClearAndSelect);}
                                sheet->setProperty("la_form_extend_selection",QVariantMap{{"row",target-1},{"column",rank},{"selected",true},
                                    {"programmatic",true},{"rectTop",target-1},{"rectLeft",rank},{"rectHeight",1},{"rectWidth",1}});
                                sheet->viewport()->setProperty("la_form_cell_selection_drag",QVariantMap{{"row",target-1},{"column",rank},
                                    {"serial",sheet->property("la_form_header_serial")}});
                                syncFormDatasheetSelection();
                            }
                        }
                    }
                    event->accept();return true;
                }
            }
            const auto handled=viewport->property("la_checkbox_press_handled").toBool();
            const auto gesture=viewport->property("la_checkbox_gesture").toMap();
            const auto clear=[&] {
                viewport->setProperty("la_checkbox_press_handled",false);
                viewport->setProperty("la_checkbox_gesture",QVariant{});
            };
            auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());
            const auto* delegate=dynamic_cast<const FormDatasheetDelegate*>(grid->itemDelegate());
            if(event->type()==QEvent::Hide||event->type()==QEvent::UngrabMouse)clear();
            else if(event->type()==QEvent::MouseButtonPress||event->type()==QEvent::MouseButtonDblClick) {
                clear();const auto* mouse=static_cast<QMouseEvent*>(event);
                const auto point=mouse->position().toPoint();const auto index=grid->indexAt(point);
                if(mouse->button()==Qt::LeftButton&&property("la_form_datasheet_active").toBool()&&model&&delegate&&
                   index.isValid()&&(model->flags(index)&Qt::ItemIsUserCheckable)&&delegate->checkboxIndicator(*grid,index).contains(point)) {
                    const bool fresh=model->isNewRow(index.row());
                    const int target=fresh?0:index.row()+1;
                    const auto identity=fresh?QVariant{}:rowIds_.value(index.row());
                    const auto field=model->columnNames().value(index.column());
                    viewport->setProperty("la_checkbox_press_handled",true);
                    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                    const QPointer<AccessFormPreview> self(this);const QPointer<QTableView> sheet(grid);
                    if(!field.isEmpty()&&(fresh||(!identity.isNull()&&directTable_))) {
                        clearRecordSelection();
                        if(target!=currentRecordIndex_)selectRecord(target);
                        // Even a refused save or transient view refresh
                        // must consume this checkbox's opening release.
                        if(self&&sheet)sheet->viewport()->setProperty("la_checkbox_press_handled",true);
                        if(self&&sheet&&!closed_&&!openCancelled_&&property("la_form_datasheet_active").toBool()) {
                            const bool same=fresh?currentRecordIndex_==0:currentRecordIndex_>0&&rowIds_.value(currentRecordIndex_-1)==identity;
                            auto* updated=dynamic_cast<FormDatasheetModel*>(grid->model());
                            if(same&&updated) {
                                const int row=fresh?static_cast<int>(recordRows_.size()):currentRecordIndex_-1;
                                const int col=updated->columnNames().indexOf(field);const auto cell=updated->index(row,col);
                                if(cell.isValid()&&(updated->flags(cell)&Qt::ItemIsUserCheckable)) {
                                    grid->setFocus(Qt::MouseFocusReason);
                                    {const QSignalBlocker blocked(grid->selectionModel());grid->selectionModel()->setCurrentIndex(cell,QItemSelectionModel::ClearAndSelect);}
                                    grid->viewport()->setProperty("la_checkbox_press_handled",true);
                                    grid->viewport()->setProperty("la_checkbox_gesture",QVariantMap{{"fresh",fresh},{"identity",identity},{"record",currentRecordIndex_},{"field",field}});
                                }
                            }
                        }
                    }
                    event->accept();return true;
                }
            } else if(event->type()==QEvent::MouseButtonRelease&&handled) {
                clear();const auto* mouse=static_cast<QMouseEvent*>(event);
                if(mouse->button()==Qt::LeftButton&&!gesture.isEmpty()&&model&&delegate&&
                   property("la_form_datasheet_active").toBool()&&currentRecordIndex_==gesture.value("record").toInt()) {
                    const bool fresh=gesture.value("fresh").toBool();
                    const auto point=mouse->position().toPoint();const auto index=grid->indexAt(point);
                    const bool same=fresh?currentRecordIndex_==0&&model->isNewRow(index.row()):
                        currentRecordIndex_>0&&index.row()==currentRecordIndex_-1&&rowIds_.value(index.row())==gesture.value("identity");
                    if(index.isValid()&&same&&model->columnNames().value(index.column())==gesture.value("field").toString()&&
                       (model->flags(index)&Qt::ItemIsUserCheckable)&&delegate->checkboxIndicator(*grid,index).contains(point)) {
                        const int state=index.data(Qt::CheckStateRole).toInt();
                        const int next=(model->flags(index)&Qt::ItemIsUserTristate)?(state+1)%3:state==Qt::Checked?Qt::Unchecked:Qt::Checked;
                        ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                        (void)model->setData(index,next,Qt::CheckStateRole);
                    }
                }
                event->accept();return true;
            }
        }
        // Grid focus isn't a bound control GotFocus. Handle only the
        // record-selector/record command path here; the delegate retains
        // its ordinary cell editing and keyboard behavior.
        if(watched==grid->verticalHeader()->viewport()) {
            auto* header=grid->verticalHeader();auto* selector=header->viewport();
            const auto recordDrag=selector->property("la_form_record_drag").toMap();
            if(!recordDrag.isEmpty()) {
                const auto cancelDrag=[&]{selector->setProperty("la_form_record_drag",QVariant{});};
                if(event->type()==QEvent::Hide||event->type()==QEvent::UngrabMouse||event->type()==QEvent::Leave||
                    event->type()==QEvent::MouseButtonPress||event->type()==QEvent::MouseButtonDblClick)cancelDrag();
                else if(event->type()==QEvent::MouseButtonRelease) {
                    const auto* mouse=static_cast<QMouseEvent*>(event);
                    if(mouse->button()==Qt::LeftButton){cancelDrag();event->accept();return true;}
                } else if(event->type()==QEvent::MouseMove) {
                    const auto* mouse=static_cast<QMouseEvent*>(event);
                    auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());
                    const bool permitted=property("la_form_datasheet_active").toBool()&&recordSelected_&&model&&
                        ((!property("la_form_datasheet_editable").toBool()&&(!directTable_||(!layout_.allowEdits&&!layout_.allowAdditions&&!layout_.allowDeletions)))||
                         (property("la_form_multi_delete_capable").toBool()&&linaccess::nativeFormMultiDeleteEventFree(layout_)))&&
                        !dirty_&&!dataTruncated_&&!formDatasheetHasTransientEditor(*grid)&&
                        currentRecordIndex_==recordDrag.value("anchor").toInt()+1&&
                        grid->property("la_form_header_serial").toULongLong()==recordDrag.value("serial").toULongLong()&&
                        header->offset()==recordDrag.value("offset").toInt()&&
                        mouse->buttons().testFlag(Qt::LeftButton);
                    if(!permitted)cancelDrag();
                    else {
                        const int anchor=currentRecordIndex_-1;
                        const int end=header->logicalIndexAt(mouse->position().toPoint());
                        // A drag through visible record selectors never
                        // includes the virtual new-record slot or navigates
                        // the current record to the endpoint.
                        if(end>=0&&end<recordRows_.size()&&!model->isNewRow(end)&&
                            qint64(qAbs(end-anchor)+1)*model->columnCount()<=1000000) {
                            grid->setProperty("la_form_record_tail",end==anchor?QVariant{}:QVariant(end));
                            syncFormDatasheetSelection();
                        }
                        event->accept();return true;
                    }
                }
            }
            const auto gesture=selector->property("la_form_row_gesture").toMap();
            auto* guide=grid->viewport()->findChild<QRubberBand*>("access-form-row-height-guide",Qt::FindDirectChildrenOnly);
            const auto cancel=[&] {selector->setProperty("la_form_row_gesture",QVariant{});selector->unsetCursor();if(guide)guide->hide();};
            const auto handleAt=[&](const QPoint& point) {
                const int y=point.y(),row=header->logicalIndexAt(point);
                if(row<0)return -1;
                const int top=header->sectionViewportPosition(row),bottom=top+header->sectionSize(row);
                const int margin=qMax(2,header->style()->pixelMetric(QStyle::PM_HeaderGripMargin,nullptr,header));
                if(std::abs(y-bottom)<=margin)return row;
                if(row>0&&std::abs(y-top)<=margin)return row-1;
                return -1;
            };
            const auto valid=[&] {
                return !gesture.isEmpty()&&canChangeFormDatasheetPresentation()&&
                    grid->property("la_form_header_serial").toULongLong()==gesture.value("serial").toULongLong()&&
                    currentRecordIndex_==gesture.value("record").toInt()&&
                    header->defaultSectionSize()==gesture.value("height").toInt()&&
                    header->offset()==gesture.value("offset").toInt()&&
                    layout_.datasheetRowHeight.value_or(-1)==gesture.value("property").toInt();
            };
            if(event->type()==QEvent::Hide||event->type()==QEvent::UngrabMouse)cancel();
            else if(event->type()==QEvent::Leave&&gesture.isEmpty())selector->unsetCursor();
            else if(event->type()==QEvent::MouseButtonPress||event->type()==QEvent::MouseButtonDblClick) {
                const auto* mouse=static_cast<QMouseEvent*>(event);
                if(mouse->button()==Qt::LeftButton) {
                    const int row=handleAt(mouse->position().toPoint());
                    if(!gesture.isEmpty())cancel();
                    if(row>=0&&property("la_form_datasheet_active").toBool()) {
                        // A resize grip is not a record-selector click.
                        // Preserve the draft and active record even if the
                        // resize operation cannot proceed.
                        if(event->type()==QEvent::MouseButtonPress&&canChangeFormDatasheetPresentation()&&
                           header->sectionSize(row)==header->defaultSectionSize()) {
                            const int y=mouse->position().toPoint().y();
                            selector->setProperty("la_form_row_gesture",QVariantMap{
                                {"start",y},{"height",header->defaultSectionSize()},{"record",currentRecordIndex_},
                                {"offset",header->offset()},{"property",layout_.datasheetRowHeight.value_or(-1)},
                                {"serial",grid->property("la_form_header_serial")}});
                            selector->setCursor(Qt::SizeVerCursor);
                        }
                        event->accept();return true;
                    }
                }
            } else if(event->type()==QEvent::MouseMove) {
                const auto* mouse=static_cast<QMouseEvent*>(event);
                const int y=mouse->position().toPoint().y();
                if(!gesture.isEmpty()) {
                    if(!mouse->buttons().testFlag(Qt::LeftButton)||!valid()){cancel();event->accept();return true;}
                    // Display a guide while dragging. No individual row
                    // is resized: Access RowHeight affects every row.
                    if(!guide){guide=new QRubberBand(QRubberBand::Line,grid->viewport());guide->setObjectName("access-form-row-height-guide");guide->setAttribute(Qt::WA_TransparentForMouseEvents);}
                    const int mapped=grid->viewport()->mapFromGlobal(selector->mapToGlobal(QPoint(0,y))).y();
                    guide->setGeometry(0,qBound(0,mapped,qMax(0,grid->viewport()->height()-2)),grid->viewport()->width(),2);
                    guide->show();guide->raise();event->accept();return true;
                }
                if(handleAt(mouse->position().toPoint())>=0&&canChangeFormDatasheetPresentation())selector->setCursor(Qt::SizeVerCursor);
                else selector->unsetCursor();
            } else if(event->type()==QEvent::MouseButtonRelease&&!gesture.isEmpty()) {
                const auto* mouse=static_cast<QMouseEvent*>(event);
                if(mouse->button()==Qt::LeftButton) {
                    const bool permitted=valid();cancel();
                    if(permitted) {
                        const int delta=mouse->position().toPoint().y()-gesture.value("start").toInt();
                        const int size=gesture.value("height").toInt()+delta;
                        if(delta!=0)try {
                            if(size<1||size>32767/15)throw linaccess::VbaRuntimeError(6,"Dragged row height exceeds Integer twips");
                            setFormDatasheetRowHeight(linaccess::VbaValue::integer(static_cast<std::int16_t>(size*15)));
                        }catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText("Zeilenhöhe nicht geändert ("+QString::number(error.number)+").");}
                    }
                    event->accept();return true;
                }
            }
        }
        if(property("la_form_datasheet_active").toBool()) {
            if(watched==grid->verticalHeader()->viewport()&&event->type()==QEvent::MouseButtonPress) {
                const auto* mouse=static_cast<QMouseEvent*>(event);
                if(mouse->button()==Qt::LeftButton) {
                    const int row=grid->verticalHeader()->logicalIndexAt(mouse->position().toPoint());
                    auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());
                    if(model&&row>=0&&row<model->rowCount()) {
                        ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                        clearRecordSelection();
                        try {
                            if(model->isNewRow(row))selectRecord(0);
                            else {
                                const auto identity=directTable_?rowIds_.value(row):QVariant{};
                                selectRecord(row+1);
                                // A dirty row can refuse navigation; never
                                // mark the wrong record after a failed save.
                                const bool same=directTable_ ? currentRecordIndex_>0&&!identity.isNull()&&rowIds_.value(currentRecordIndex_-1)==identity : currentRecordIndex_==row+1;
                                if(!same) {syncFormDatasheetSelection();event->accept();return true;}
                                selectCurrentRecordForCommand();
                            }
                        }catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText("Datensatz nicht markiert ("+QString::number(error.number)+").");}
                        catch(const std::exception&){if(status_)status_->setText("Datensatz nicht markiert.");}
                        syncFormDatasheetSelection();
                        if(!closed_&&!openCancelled_)grid->setFocus(Qt::OtherFocusReason);
                        if(recordSelected_&&currentRecordIndex_==row+1&&!dirty_&&!dataTruncated_&&
                            mouse->modifiers()==Qt::NoModifier&&
                            ((!property("la_form_datasheet_editable").toBool()&&(!directTable_||(!layout_.allowEdits&&!layout_.allowAdditions&&!layout_.allowDeletions)))||
                             (property("la_form_multi_delete_capable").toBool()&&linaccess::nativeFormMultiDeleteEventFree(layout_)))) {
                            // Start a range only after the actual row press
                            // selected the correct current stored record.
                            grid->verticalHeader()->viewport()->setProperty("la_form_record_drag",QVariantMap{
                                {"anchor",row},{"serial",grid->property("la_form_header_serial")},{"offset",grid->verticalHeader()->offset()}});
                        }
                    }
                    event->accept();return true;
                }
            }
            if(watched==grid->viewport()&&event->type()==QEvent::MouseButtonPress)clearRecordSelection();
            if(watched==grid&&event->type()==QEvent::KeyPress) {
                auto* key=static_cast<QKeyEvent*>(event);
                const auto modifiers=key->modifiers()&~Qt::KeypadModifier;
                // A proved, explicitly selected single-record rectangle
                // can receive matching plain TSV through the same checked
                // form field buffer. No separate SQL writer or save.
                const auto pasteRect=grid->property("la_form_extend_selection").toMap();
                if(key->key()==Qt::Key_V&&modifiers==Qt::ControlModifier&&pasteRect.value("selected").toBool()&&
                    !formDatasheetHasTransientEditor(*grid)) {
                    (void)pasteCurrentFormRectangle();
                    key->accept();return true;
                }
                // In navigation mode a single selected TextBox field can
                // receive plain clipboard text through the existing edit
                // buffer, not a second SQL writer or immediate record save.
                if(key->key()==Qt::Key_V&&modifiers==Qt::ControlModifier&&
                    !recordSelected_&&!grid->property("la_form_column_anchor").isValid()&&
                    !grid->property("la_form_extend_selection").isValid()&&!formDatasheetHasTransientEditor(*grid)) {
                    (void)pasteCurrentFormRectangle();
                    key->accept();return true;
                }
                // Access 2003 column selection in navigation mode.
                // Keep it independent of record selection/deletion and
                // the active record in this complete read-only lane.
                const bool columnSelected=grid->property("la_form_column_anchor").isValid();
                const bool columnContext=!property("la_form_datasheet_editable").toBool()&&
                    (!directTable_||(!layout_.allowEdits&&!layout_.allowAdditions&&!layout_.allowDeletions))&&
                    !dirty_&&!dataTruncated_&&!formDatasheetHasTransientEditor(*grid)&&currentRecordIndex_>0&&
                    currentRecordIndex_<=recordRows_.size();
                const bool storedRangeContext=columnContext||
                    (property("la_form_column_range_capable").toBool()&&linaccess::nativeFormColumnRangeEventFree(layout_)&&
                     !dirty_&&!dataTruncated_&&!formDatasheetHasTransientEditor(*grid)&&currentRecordIndex_>0&&
                     currentRecordIndex_<=recordRows_.size());
                auto extend=grid->property("la_form_extend_selection").toMap();
                if(key->key()==Qt::Key_F8&&modifiers==Qt::NoModifier&&storedRangeContext) {
                    if(extend.isEmpty()||extend.value("programmatic").toBool()) {
                        clearRecordSelection();
                        int rank=0;
                        for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
                            const int logical=grid->horizontalHeader()->logicalIndex(visual);
                            if(grid->isColumnHidden(logical))continue;
                            if(logical==grid->currentIndex().column()) {
                                const int row=currentRecordIndex_-1;
                                grid->setProperty("la_form_extend_selection",QVariantMap{{"row",row},{"column",rank},
                                    {"endRow",row},{"endColumn",rank},{"selected",false},{"history",QVariantList{}},{"status",status_?status_->text():QString{}}});
                                if(status_)status_->setText("EXT");syncFormDatasheetSelection();break;
                            }
                            ++rank;
                        }
                    }
                    // Recursive word/field/record escalation on repeated
                    // F8 is distinct from this navigation rectangle lane.
                    key->accept();return true;
                }
                if(!extend.isEmpty()&&storedRangeContext) {
                    if(!extend.value("programmatic").toBool()&&modifiers==Qt::NoModifier&&(key->key()==Qt::Key_Left||key->key()==Qt::Key_Right||key->key()==Qt::Key_Up||key->key()==Qt::Key_Down)) {
                        QVector<int> visible;
                        for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
                            const int logical=grid->horizontalHeader()->logicalIndex(visual);if(!grid->isColumnHidden(logical))visible.append(logical);
                        }
                        if(!visible.isEmpty()) {
                            const int oldRow=extend.value("endRow").toInt(),oldColumn=extend.value("endColumn").toInt();
                            const int endRow=qBound(0,oldRow+(key->key()==Qt::Key_Down?1:key->key()==Qt::Key_Up?-1:0),int(recordRows_.size())-1);
                            const int endColumn=qBound(0,oldColumn+(key->key()==Qt::Key_Right?1:key->key()==Qt::Key_Left?-1:0),int(visible.size())-1);
                            auto history=extend.value("history").toList();
                            if((endRow!=oldRow||endColumn!=oldColumn)&&history.size()<4096&&
                                qint64(qAbs(endRow-extend.value("row").toInt())+1)*(qAbs(endColumn-extend.value("column").toInt())+1)<=1000000) {
                                history.append(QVariantMap{{"row",oldRow},{"column",oldColumn},{"selected",extend.value("selected")}});
                                extend.insert("history",history);extend.insert("endRow",endRow);extend.insert("endColumn",endColumn);extend.insert("selected",true);
                                grid->setProperty("la_form_extend_selection",extend);syncFormDatasheetSelection();
                                grid->scrollTo(grid->model()->index(endRow,visible[endColumn]));
                            }
                        }
                        key->accept();return true;
                    }
                    if(!extend.value("programmatic").toBool()&&key->key()==Qt::Key_F8&&modifiers==Qt::ShiftModifier) {
                        auto history=extend.value("history").toList();
                        if(!history.isEmpty()) {
                            const auto previous=history.takeLast().toMap();
                            extend.insert("history",history);extend.insert("endRow",previous.value("row"));extend.insert("endColumn",previous.value("column"));extend.insert("selected",previous.value("selected"));
                            grid->setProperty("la_form_extend_selection",extend);syncFormDatasheetSelection();
                        }
                        key->accept();return true;
                    }
                    if(key->key()==Qt::Key_C&&modifiers==Qt::ControlModifier&&extend.value("selected").toBool()) {
                        try{copyCurrentRecord();}catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText(QString("Bereich nicht kopiert (%1).").arg(error.number));}
                        key->accept();return true;
                    }
                    if(key->key()==Qt::Key_Escape&&modifiers==Qt::NoModifier){clearRecordSelection();key->accept();return true;}
                }
                if(!extend.isEmpty()&&key->key()!=Qt::Key_Control&&key->key()!=Qt::Key_Shift&&key->key()!=Qt::Key_Alt)clearRecordSelection();
                if(key->key()==Qt::Key_Space&&modifiers==Qt::ControlModifier&&storedRangeContext) {
                    if(columnSelected)clearRecordSelection();
                    else {
                        clearRecordSelection();
                        int rank=0;
                        for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
                            const int logical=grid->horizontalHeader()->logicalIndex(visual);
                            if(grid->isColumnHidden(logical))continue;
                            if(logical==grid->currentIndex().column()) {
                                if(recordRows_.size()<=1000000) {
                                    grid->setProperty("la_form_column_anchor",rank);grid->setProperty("la_form_column_tail",rank);
                                    syncFormDatasheetSelection();
                                }
                                break;
                            }
                            ++rank;
                        }
                    }
                    key->accept();return true;
                }
                if(columnSelected&&storedRangeContext&&modifiers==Qt::ShiftModifier&&(key->key()==Qt::Key_Left||key->key()==Qt::Key_Right)) {
                    int visible=0;for(int column=0;column<grid->model()->columnCount();++column)if(!grid->isColumnHidden(column))++visible;
                    if(visible>0) {
                        const int anchor=grid->property("la_form_column_anchor").toInt();
                        const int tail=qBound(0,grid->property("la_form_column_tail").toInt()+(key->key()==Qt::Key_Right?1:-1),visible-1);
                        if(qint64(qAbs(tail-anchor)+1)*recordRows_.size()<=1000000) {
                            grid->setProperty("la_form_column_tail",tail);syncFormDatasheetSelection();
                        }
                    }
                    key->accept();return true;
                }
                if(columnSelected&&key->key()==Qt::Key_C&&modifiers==Qt::ControlModifier) {
                    try{copyCurrentRecord();}catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText(QString("Spalten nicht kopiert (%1).").arg(error.number));}
                    key->accept();return true;
                }
                if(columnSelected&&key->key()==Qt::Key_Escape&&modifiers==Qt::NoModifier) {
                    clearRecordSelection();key->accept();return true;
                }
                if(columnSelected&&key->key()!=Qt::Key_Control&&key->key()!=Qt::Key_Shift&&key->key()!=Qt::Key_Alt)clearRecordSelection();
                // Access 2003: Ctrl+A or Ctrl+Shift+Space selects
                // all stored records when a complete supported sheet owns focus.
                if(((key->key()==Qt::Key_A&&modifiers==Qt::ControlModifier)||
                    (key->key()==Qt::Key_Space&&modifiers==(Qt::ControlModifier|Qt::ShiftModifier)))&&
                    !formDatasheetHasTransientEditor(*grid)&&
                    (!property("la_form_datasheet_editable").toBool()||property("la_form_multi_delete_capable").toBool())) {
                    try {(void)dispatchPreviewDocumentCommand(*this,"runcommand",{linaccess::VbaValue::numeric(109)});}
                    catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText(QString("Datensätze nicht markiert (%1).").arg(error.number));}
                    key->accept();return true;
                }
                // Access 2003: Shift+Space toggles the current record;
                // Shift+Up/Down extends an existing record selection.
                if(key->key()==Qt::Key_Space&&modifiers==Qt::ShiftModifier&&!formDatasheetHasTransientEditor(*grid)) {
                    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                    try {
                        if(recordSelected_) {
                            clearRecordSelection();
                            for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
                                const int column=grid->horizontalHeader()->logicalIndex(visual);
                                if(!grid->isColumnHidden(column)) {grid->setCurrentIndex(grid->model()->index(currentRecordIndex_-1,column));break;}
                            }
                        } else selectCurrentRecordForCommand();
                    }catch(const linaccess::VbaRuntimeError& error){if(status_)status_->setText(QString("Datensatz nicht markiert (%1).").arg(error.number));}
                    key->accept();return true;
                }
                if(recordSelected_&&modifiers==Qt::ShiftModifier&&(key->key()==Qt::Key_Up||key->key()==Qt::Key_Down)&&
                    !formDatasheetHasTransientEditor(*grid)&&
                    ((!property("la_form_datasheet_editable").toBool()&&(!directTable_||(!layout_.allowEdits&&!layout_.allowAdditions&&!layout_.allowDeletions)))||
                     (property("la_form_multi_delete_capable").toBool()&&linaccess::nativeFormMultiDeleteEventFree(layout_)))&&
                    !dirty_&&!dataTruncated_&&currentRecordIndex_>0&&currentRecordIndex_<=recordRows_.size()) {
                    // Anchor the actual current record. The selected endpoint
                    // is view state, not record navigation or a dirty buffer.
                    // A select-all has no directional endpoint. Retain the
                    // full selection until a separately defined navigation
                    // or record-selection command changes it.
                    if(grid->property("la_form_record_all").toBool()){key->accept();return true;}
                    const int anchor=currentRecordIndex_-1;
                    const auto previous=grid->property("la_form_record_tail");
                    const int end=qBound(0,(previous.isValid()?previous.toInt():anchor)+(key->key()==Qt::Key_Down?1:-1),int(recordRows_.size())-1);
                    const int first=qMin(anchor,end),last=qMax(anchor,end);
                    if(qint64(last-first+1)*grid->model()->columnCount()<=1000000) {
                        grid->setProperty("la_form_record_tail",end==anchor?QVariant{}:QVariant(end));
                        syncFormDatasheetSelection();grid->scrollTo(grid->model()->index(end,grid->currentIndex().column()));
                    }
                    key->accept();return true;
                }
                if(key->key()==Qt::Key_F2&&modifiers==Qt::ShiftModifier) {
                    if(handleDocumentKey(key)){key->accept();return true;}
                }
                if((key->key()==Qt::Key_Return||key->key()==Qt::Key_Enter)&&modifiers==Qt::ShiftModifier&&
                   property("la_form_datasheet_active").toBool()&&!formDatasheetHasTransientEditor(*grid)) {
                    (void)handleDocumentKey(key);key->accept();return true;
                }
                if(((key->key()==Qt::Key_Apostrophe&&modifiers==Qt::ControlModifier)||
                    (key->key()==Qt::Key_Space&&modifiers==(Qt::ControlModifier|Qt::AltModifier)))&&
                   property("la_form_datasheet_active").toBool()&&!formDatasheetHasTransientEditor(*grid)) {
                    (void)handleDocumentKey(key);key->accept();return true;
                }
                if(const auto text=linaccess::nativeClockKeyText(*key);text&&property("la_form_datasheet_active").toBool()) {
                    if(!recordSelected_&&!formDatasheetHasTransientEditor(*grid)) {
                        const QPersistentModelIndex target(grid->currentIndex());
                        if(target.isValid()&&(target.flags()&Qt::ItemIsEditable)&&
                           target.row()==(currentRecordIndex_==0?recordRows_.size():currentRecordIndex_-1)) {
                            grid->edit(target);
                            for(auto* line:grid->viewport()->findChildren<QLineEdit*>())
                                if(line->isVisible()&&line->isEnabled()&&!line->isReadOnly()&&
                                   line->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>()==target&&
                                   target==grid->currentIndex()&&text->size()<=line->maxLength()) {
                                    line->selectAll();line->insert(*text);break;
                                }
                        }
                    }
                    key->accept();return true;
                }
                if(key->key()==Qt::Key_F2&&modifiers==Qt::NoModifier&&!recordSelected_&&
                   property("la_form_datasheet_active").toBool()&&!formDatasheetHasTransientEditor(*grid)) {
                    const QPersistentModelIndex target(grid->currentIndex());
                    if(target.isValid()&&(target.flags()&Qt::ItemIsEditable)&&target.row()==(currentRecordIndex_==0?recordRows_.size():currentRecordIndex_-1)) {
                        grid->edit(target);
                        for(auto* line:grid->viewport()->findChildren<QLineEdit*>())
                            if(line->isVisible()&&line->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>()==target) {
                                // Enter Edit mode with an insertion point, not
                                // the entire field automatically selected.
                                line->setCursorPosition(line->text().size());
                                key->accept();return true;
                            }
                    }
                }
                const bool openLookup=(key->key()==Qt::Key_F4&&modifiers==Qt::NoModifier)||(key->key()==Qt::Key_Down&&modifiers==Qt::AltModifier);
                const bool refreshLookup=key->key()==Qt::Key_F9&&modifiers==Qt::NoModifier;
                if((openLookup||refreshLookup)&&property("la_form_datasheet_active").toBool()&&!recordSelected_) {
                    auto* model=dynamic_cast<FormDatasheetModel*>(grid->model());const auto cell=grid->currentIndex();
                    if(model&&model->lookupColumn(cell)&&(model->isNewRow(cell.row())?0:cell.row()+1)==currentRecordIndex_) {
                        if(refreshLookup) {(void)handleDocumentKey(key);key->accept();return true;}
                        if(model->lookupEditor(cell)) {
                            const auto field=model->columnNames().value(cell.column());
                            positionFormDatasheetLookupEditor();
                            auto* combo=dynamic_cast<AccessComboBox*>(controls_.value(field.toCaseFolded()).data());
                            if(combo&&combo->parentWidget()==grid->viewport()&&combo->isVisible()&&combo->isEnabled()&&!combo->property("la_access_input_readonly").toBool()) {
                                combo->setFocus(Qt::ShortcutFocusReason);combo->showPopup();
                            }
                            key->accept();return true;
                        }
                    }
                }
                if(key->key()==Qt::Key_S&&modifiers==Qt::ControlModifier&&property("la_native_layout_revision").isValid()) {
                    (void)handleDocumentKey(key);key->accept();return true;
                }
                const bool recordShortcut=(key->key()==Qt::Key_Minus&&modifiers==Qt::ControlModifier)||
                    (key->key()==Qt::Key_Plus&&(modifiers==Qt::ControlModifier||modifiers==(Qt::ControlModifier|Qt::ShiftModifier)))||
                    (key->key()==Qt::Key_Equal&&modifiers==(Qt::ControlModifier|Qt::ShiftModifier));
                if(recordShortcut||(recordSelected_&&((key->key()==Qt::Key_Delete&&modifiers==Qt::NoModifier)||
                   (key->key()==Qt::Key_C&&modifiers==Qt::ControlModifier)))) {
                    (void)handleDocumentKey(key);event->accept();return true;
                }
                if(recordSelected_&&key->key()==Qt::Key_Escape&&modifiers==Qt::NoModifier) {
                    clearRecordSelection();event->accept();return true;
                }
                if(key->key()==Qt::Key_Escape&&modifiers==Qt::NoModifier&&
                   property("la_form_datasheet_active").toBool()&&!formDatasheetHasTransientEditor(*grid)) {
                    // A second Escape from navigation mode undoes the
                    // remaining record draft, not a closed cell editor.
                    (void)handleDocumentKey(key);event->accept();return true;
                }
                if(recordSelected_&&key->key()!=Qt::Key_Control&&key->key()!=Qt::Key_Shift&&key->key()!=Qt::Key_Alt)clearRecordSelection();
            }
        }
        return QDialog::eventFilter(watched,event);
    }
    if (auto* document=dynamic_cast<AccessFormPreview*>(watched); document && document!=this
        && (event->type()==QEvent::KeyPress || event->type()==QEvent::KeyRelease)) return QDialog::eventFilter(watched,event);
    // The canvas is filtered exclusively for its blank-area action.
    // Forwarded keyboard/focus events belong to the existing control/form
    // path; intercepting them here would dispatch the same key twice.
    if(watched->objectName()=="access-form-canvas"){
        if(event->type()==QEvent::MouseButtonDblClick&&layout_.kind==linaccess::AccessDocumentKind::Form){
            const auto* mouse=static_cast<QMouseEvent*>(event);const auto* canvas=qobject_cast<QWidget*>(watched);
            if(canvas&&mouse->button()==Qt::LeftButton&&!canvas->childAt(mouse->position().toPoint())&&opened_&&!closed_&&!openCancelled_&&!loading_&&!layout_.events.value("ondblclick").trimmed().isEmpty()){
                ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                (void)formEvent("OnDblClick","Form_DblClick");return true;
            }
        }
        return QDialog::eventFilter(watched,event);
    }
    if (event->type()==QEvent::Shortcut) {
        if(auto* label=qobject_cast<QLabel*>(watched);label && label->buddy()) {
            ++nativeExecutionDepth(); const auto execution=qScopeGuard([] { --nativeExecutionDepth(); disposeClosedForms(); });
            try {
                if(!commitControls() || closed_ || openCancelled_) { event->accept(); return true; }
            } catch(const std::exception& error) {
                if(status_) status_->setText(QString::fromUtf8(error.what()));
                event->accept(); return true;
            }
        }
    }
    if (event->type()==QEvent::FocusIn) {
        if(auto* line=qobject_cast<QLineEdit*>(watched);line && !line->isReadOnly() && !line->property("la_default_error").toInt()) for(const auto& control:layout_.controls) if(controls_.value(control.name.toCaseFolded()).data()==line && formattedControlValues_.contains(control.name.toCaseFolded())) {
            const QSignalBlocker blocked(line);
            line->setText(line->property(line->property("la_short_date_mask").toBool()?"la_short_date_edit_text":"la_format_raw_text").toString());break;
        }
        if (watched!=recordSelector_&&watched->objectName()!="access-current-record-marker") clearRecordSelection();
        rememberControlEdit(watched);
    }
    if ((event->type()==QEvent::KeyPress || event->type()==QEvent::KeyRelease)
        && dispatchKeyboardEvent(watched,static_cast<QKeyEvent*>(event))) { event->accept(); return true; }
    if (event->type()==QEvent::KeyPress && !prepareComboAutoExpandInput(watched,static_cast<QKeyEvent*>(event))) { event->accept(); return true; }
    if(event->type()==QEvent::KeyPress&&property("la_form_datasheet_active").toBool()) {
        auto* key=static_cast<QKeyEvent*>(event);const auto modifiers=key->modifiers()&~Qt::KeypadModifier;
        const bool tab=(key->key()==Qt::Key_Tab||key->key()==Qt::Key_Backtab)&&(modifiers==Qt::NoModifier||modifiers==Qt::ShiftModifier);
        if(tab) {
            auto* combo=dynamic_cast<AccessComboBox*>(watched);
            if(!combo&&qobject_cast<QLineEdit*>(watched))combo=dynamic_cast<AccessComboBox*>(watched->parent());
            auto* grid=dynamic_cast<FormDatasheetView*>(findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly));
            auto* model=grid?dynamic_cast<FormDatasheetModel*>(grid->model()):nullptr;const auto cell=grid?grid->currentIndex():QModelIndex{};
            if(combo&&grid&&model&&model->lookupEditor(cell)&&combo->parentWidget()==grid->viewport()&&!combo->view()->isVisible()&&
                (model->isNewRow(cell.row())?0:cell.row()+1)==currentRecordIndex_) {
                const auto field=model->columnNames().value(cell.column());
                if(controls_.value(field.toCaseFolded()).data()==combo) {
                    ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                    if(commitControl(field)&&!closed_&&!openCancelled_) {
                        grid->setFocus(Qt::TabFocusReason);grid->moveLookupFocus(key->key()==Qt::Key_Tab&&modifiers!=Qt::ShiftModifier);
                    }
                    key->accept();return true;
                }
            }
        }
    }
    if (event->type()==QEvent::KeyPress && handleDocumentKey(static_cast<QKeyEvent*>(event))) { event->accept(); return true; }
    if (event->type()==QEvent::KeyPress) {
        const auto* key=static_cast<QKeyEvent*>(event); const auto modifiers=key->modifiers() & ~Qt::KeypadModifier;
        if ((key->key()==Qt::Key_Tab || key->key()==Qt::Key_Backtab) && (modifiers==Qt::NoModifier || modifiers==Qt::ShiftModifier)
            && advanceTabFocus(key->key()==Qt::Key_Tab && modifiers==Qt::NoModifier)) { event->accept(); return true; }
    }

    if (event->type()==QEvent::MouseButtonDblClick) {
        const auto binding=watched->property("la_access_dblclick").toString();
        if (!binding.isEmpty()) {
            const auto* mouse=static_cast<QMouseEvent*>(event);
            // Access 2003 defines DblClick as two left-button clicks in
            // Form view. Other buttons must not run an action binding.
            if(mouse->button()!=Qt::LeftButton||layout_.kind!=linaccess::AccessDocumentKind::Form||closed_||openCancelled_||loading_)
                return QDialog::eventFilter(watched,event);
            const auto name=watched->property("la_access_control_name").toString();
            if(auto* list=dynamic_cast<AccessListBox*>(controls_.value(name.toCaseFolded()).data())){
                // The first click must have established the row before a
                // single-selection drill-down can act on its Value. Never
                // synthesize a selection or use an old row for blank space,
                // canceled validation or a different double-click target.
                if(watched!=list->viewport()||list->property("la_access_input_readonly").toBool())return true;
                const auto hit=list->indexAt(mouse->position().toPoint());
                if(!hit.isValid()||pendingControls_.contains(name)||list->property("la_insert_rejected").toBool())return true;
                if(!list->multiSelectMode()&&(!list->rowSelected(hit.row())||list->currentIndex().row()!=hit.row()))return true;
                ++nativeExecutionDepth();const auto executing=qScopeGuard([]{--nativeExecutionDepth();disposeClosedForms();});
                (void)runControlBinding(name,"DblClick",binding);
                return true; // No second native list action after its binding.
            }
            const auto result=runControlBinding(name,"DblClick",binding);
            if (result.cancelled || failed(result)) return true;
        }
    }
    return QDialog::eventFilter(watched,event);
}
linaccess::VbaExecutionResult AccessFormPreview::runControlBinding(const QString& control,const QString& event,const QString& binding) {
    if (binding.trimmed().isEmpty()) return {linaccess::VbaExecutionStatus::Completed,{}};
    const auto result=runBoundEvent(binding,controlEventPrefix(control)+"_"+event);
    eventResults_.insert(("control:"+control+":"+event).toCaseFolded(),result); return result;
}

linaccess::VbaExecutionResult AccessFormPreview::executeProcedure(const QString& name,std::vector<linaccess::VbaValue>& arguments) {
    PreviewVbaHost host(*this);
    return linaccess::executeVbaProcedureWithArguments(vba_.toUtf8().toStdString(),name.toUtf8().toStdString(),host,arguments);
}
linaccess::VbaValue AccessFormPreview::evalExpression(std::string_view expression) {
    PreviewVbaHost host(*this); return host.eval(expression);
}
linaccess::VbaExecutionResult AccessFormPreview::runHandler(const QString& handler) {
    if (vba_.isEmpty()) return {};
    std::vector<linaccess::VbaValue> arguments;
    const auto result = executeProcedure(handler,arguments);
    if (result.status == linaccess::VbaExecutionStatus::Unsupported
        || result.status == linaccess::VbaExecutionStatus::Error) {
        const auto message = handler + " (Zeile " + QString::number(result.line)
            + "): " + QString::fromStdString(result.explanation);
        if (status_) status_->setText(message);
        else QMessageBox::critical(this, "VBA", message);
    }
    return result;
}
linaccess::VbaExecutionResult AccessFormPreview::runBoundEvent(const QString& binding,const QString& handler,std::vector<linaccess::VbaValue>* arguments) {
    const QPointer<AccessFormPreview> self=this;
    const auto previousAllowed=property("la_bound_event_can_cancel"),previousCancelled=property("la_bound_event_cancelled"),previousActive=property("la_bound_event_active"),previousName=property("la_bound_event_name");
    setProperty("la_bound_event_name",handler);setProperty("la_bound_event_active",true);
    static const QSet<QString> cancellable{"open","unload","nodata","dirty","beforeinsert","beforeupdate","dblclick","undo","exit","applyfilter"};
    setProperty("la_bound_event_can_cancel",cancellable.contains(handler.section('_',-1).toCaseFolded()));setProperty("la_bound_event_cancelled",false);
    const auto restore=qScopeGuard([self,previousAllowed,previousCancelled,previousActive,previousName] {if(self) {self->setProperty("la_bound_event_name",previousName);self->setProperty("la_bound_event_active",previousActive);self->setProperty("la_bound_event_can_cancel",previousAllowed);self->setProperty("la_bound_event_cancelled",previousCancelled);}});
    linaccess::VbaExecutionResult result;
    if(eventProcedure(binding)) result=arguments?executeProcedure(handler,*arguments):runHandler(handler);
    else if(binding.trimmed().startsWith('=')) {
        PreviewVbaHost host(*this);
        result=linaccess::executeVbaEventExpression(vba_.toUtf8().toStdString(),binding.toUtf8().toStdString(),host);
    } else {
        try {
            (void)makePreviewApplicationObject(*this)->member("DoCmd",{}).object->member("RunMacro",{linaccess::VbaValue::string(binding.trimmed().toUtf8().toStdString())});
            result.status=linaccess::VbaExecutionStatus::Completed;
        } catch(const linaccess::VbaExecutionStopped&) {result.status=linaccess::VbaExecutionStatus::Completed;result.exitSub=true;}
          catch(const linaccess::VbaRuntimeError& error) {result.status=linaccess::VbaExecutionStatus::Error;result.errorNumber=error.number;result.explanation=error.what();result.errorSource=error.source;result.errorHelpFile=error.helpFile;result.errorHelpContext=error.helpContext;}
          catch(const std::exception& error) {result.status=linaccess::VbaExecutionStatus::Error;result.errorNumber=5;result.explanation=error.what();}
    }
    if(self) {
        result.cancelled=result.cancelled || property("la_bound_event_cancelled").toBool();
        if(failed(result) && status_) status_->setText("Ereignisfehler "+QString::number(result.errorNumber)+": "+QString::fromStdString(result.explanation));
    }
    return result;
}
linaccess::VbaExecutionResult AccessFormPreview::formEvent(const QString& property,const QString& handler) {
    const auto binding=layout_.events.value(property.toCaseFolded());
    if(binding.trimmed().isEmpty()) return {};

    auto name = handler;
    if (layout_.kind==linaccess::AccessDocumentKind::Report && name.startsWith("Form_")) name.replace(0,5,"Report_");
    if(linkedSubform_ && linkedSubform_->currentEvent && property.compare("OnCurrent",Qt::CaseInsensitive)==0) {
        if(currentRecordIndex_<=0 || !dataSourceAvailable_ || recordCommandRunning_)return {};
        AccessFormPreview* parent=nullptr;for(auto* widget=parentWidget();widget;widget=widget->parentWidget())if((parent=dynamic_cast<AccessFormPreview*>(widget)))break;
        if(!parent)return {};
        // Bound child event may update VBA state or database data, but cannot
        // reenter navigation/edit/close of its current parent or itself.
        QScopedValueRollback<bool> childGuard(recordCommandRunning_,true),parentGuard(parent->recordCommandRunning_,true);
        const auto result=runBoundEvent(binding,name);eventResults_.insert(property.toCaseFolded(),result);return result;
    }
    const auto result = runBoundEvent(binding,name);
    eventResults_.insert(property.toCaseFolded(),result);
    return result;
}
