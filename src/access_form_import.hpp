#pragma once

#include <QString>
#include <QByteArray>
#include <QStringList>
#include <QVector>
#include <QMap>
#include <optional>

namespace linaccess {
// A deliberately partial, source-only decoder for Access SaveAsText form
// definitions. Opaque Access layout binaries and complete rendering semantics
// remain outside this decoder; native runtime adapters implement bounded features.
struct AccessFormDraft {
    QString recordSource;
    QStringList controlSources;
    QStringList eventNames;
};

AccessFormDraft parseAccessFormText(const QString& text);

// Access 2000/2003 SaveAsText uses TWIPs (1/1440 inch) for geometry.
// This preserves the layout and event metadata for controls we can draw; it
// does not claim to reproduce the proprietary Access rendering engine.
struct AccessControlFont {
    std::optional<QString> name;
    std::optional<int> size;
    std::optional<int> weight;
    std::optional<bool> italic;
    std::optional<bool> underline;
};

struct AccessVisualControl {
    QString type;
    QString name;
    QString eventProcPrefix;
    QString caption;
    QString tag;
    QString controlTipText;
    QString controlSource;
    QString defaultValue;
    QString validationRule;
    QString validationText;
    QString inputMask;
    bool autoTab{};
    bool enterKeyBehavior{};
    bool tripleState{};
    QString format;
    int decimalPlaces{255};
    AccessControlFont font;
    int textAlign{};
    std::optional<qint32> foreColor;
    std::optional<qint32> backColor;
    int backStyle{1};
    qint32 lineBorderColor{};
    int lineBorderWidth{},lineBorderStyle{1};
    QByteArray embeddedPicture;
    bool pictureDataSeen{},pictureDataInvalid{};
    // SaveAsText preserves the Access 2003 rule stream. Its undocumented
    // binary representation is not interpreted as a live format condition.
    QByteArray conditionalFormatData;
    bool conditionalFormatSeen{},conditionalFormatInvalid{};
    int pictureSizeMode{},pictureType{};
    int optionValue{1};
    int optionGroupIndex{-1};
    int attachedControlIndex{-1};
    int tabPageIndex{-1};
    int tabOwnerIndex{-1};
    int tabStyle{};
    std::optional<int> pageOrder;
    bool pageLeftKnown{},pageTopKnown{};
    QString rowSource;
    QString rowSourceType;
    int boundColumn{1};
    int columnCount{1};
    bool columnHeads{};
    int listRows{16};
    int listWidthTwips{}; // zero means Auto
    bool limitToList{};
    bool autoExpand{true};
    int multiSelect{};
    QString columnWidths;
    QString sourceObject;
    QString linkMasterFields;
    QString linkChildFields;
    bool nativeLinkedEditExisting{},nativeLinkedAddNew{},nativeLinkedDeleteExisting{};
    QString section;
    QString onClick;
    QString onChange;
    QString onUndo;
    QString onDirty;
    QString onGotFocus;
    QString onLostFocus;
    QString onExit;
    QString onEnter;
    QString onNotInList;
    QString afterUpdate;
    QString beforeUpdate;
    QString onDblClick;
    QString onKeyDown;
    QString onKeyPress;
    QString onKeyUp;
    QString onMouseDown;
    QString onMouseUp;
    QString onMouseMove;
    QString className;
    QString oleClass;
    int left{};
    int top{};
    int width{1701};
    int height{283};
    bool visible{true};
    bool enabled{true};
    bool locked{};
    bool defaultButton{};
    bool cancelButton{};
    bool canGrow{};
    bool canShrink{};
    bool hideDuplicates{};
    int runningSum{};
    bool tabStop{true};
    int tabIndex{};
    int displayWhen{}; // 0 always, 1 print only, 2 screen only
    // Preserve datasheet properties independently from form geometry and Visible.
    QString nativeDatasheetLabel;
    std::optional<int> datasheetColumnOrder,datasheetColumnWidth;
    std::optional<bool> datasheetColumnHidden;
};

enum class AccessDocumentKind { Form, Report };
struct AccessReportGroup {
    std::optional<QString> controlSource;
    std::optional<bool> sortOrder,groupHeader,groupFooter;
    std::optional<int> groupOn,groupInterval,keepTogether;
};
struct AccessReportGroupSection {QString section;int level{};bool header{},levelProven{},repeatHeader{};int forceNewPage{};};
struct AccessReportPageBreak {QString section,name;int top{},left{};bool topKnown{},visible{true},supported{true};};
struct AccessFormLayout {
    AccessDocumentKind kind{AccessDocumentKind::Form};
    QString caption;
    QString tag;
    QString recordSource;
    int width{9000};
    QString filter;
    bool filterOnLoad{};
    QString orderBy;
    bool orderByOnLoad{};
    bool modal{};
    bool popup{};
    bool autoCenter{};
    bool autoResize{true};
    std::optional<int> windowLeft,windowTop,windowRight,windowBottom;
    bool controlBox{true};
    bool closeButton{true};
    int minMaxButtons{3};
    int windowBorderStyle{2};
    bool keyPreview{};
    bool navigationButtons{true};
    bool recordSelectors{true};
    bool dividingLines{true};
    int scrollBars{3};
    int timerInterval{};
    int cycle{};
    int recordsetType{};
    int defaultView{},viewsAllowed{};
    std::optional<int> datasheetRowHeight;
    AccessControlFont datasheetFont;
    std::optional<int> datasheetGridlinesBehavior;
    std::optional<qint32> datasheetGridlinesColor;
    bool nativeQueryUpdateOnly{},nativeQueryFullWrites{};
    bool nativeAuthoredDatasheet{};
    bool allowEdits{true};
    bool allowFilters{true};
    bool allowDeletions{true};
    bool dataEntry{};
    bool allowAdditions{true};
    int height{5000};
    QMap<QString,int> sectionHeights;
    QMap<QString,QString> sectionNames;
    QMap<QString,int> sectionOffsets;
    QMap<QString,qint32> sectionBackColors;
    QMap<QString,bool> sectionCanGrow;
    QMap<QString,bool> sectionCanShrink;
    QMap<QString,bool> sectionKeepTogether;
    QMap<QString,bool> sectionVisible;
    QMap<QString,int> sectionDisplayWhen;
    int detailForceNewPage{},reportHeaderForceNewPage{},reportFooterForceNewPage{};
    int reportPageHeader{},reportPageFooter{};
    std::optional<int> reportDateGrouping; // No guessed locale for imported reports.
    QStringList reportPrintLimitations;
    QString reportDetailFormatBinding; // Bounded detail-section event procedure before pagination.
    QMap<QString,QString> reportGroupFormatBindings; // Actual group section binding before pagination.
    QMap<QString,QString> reportGroupPrintBindings; // Exact group section key, not report-level event.
    QString reportDetailPrintBinding; // Bounded detail-section event procedure, not a report-level event.
    QString reportPageBinding; // Exact report-level OnPage binding.
    bool reportPageGraphicsCustomized{}; // Explicit settings outside the default drawing coordinate contract.
    QVector<AccessReportGroup> reportGroups;
    QVector<AccessReportGroupSection> reportGroupSections;
    QVector<AccessReportPageBreak> reportPageBreaks;
    QVector<AccessVisualControl> controls;
    QMap<QString,QString> events;
};

AccessFormLayout parseAccessFormLayout(const QString& text);
bool nativeFormControlTipSupported(const QString& controlType);
}
