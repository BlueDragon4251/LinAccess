#pragma once
#include "access_query.hpp"
#include "native_source_view.hpp"
#include "native_document_precision.hpp"
#include "native_report_groups.hpp"
#include "native_conditional_design.hpp"
#include "vba_analyzer.hpp"
#include "vba_conditional.hpp"
#include "vba_runtime.hpp"
#include <QJsonDocument>
#include <QJsonObject>
#include <QSet>
#include <QRect>
#include <algorithm>
#include <cmath>
#include <QSqlQuery>

namespace linaccess {
struct NativeStoredReport { QString name; QByteArray layout,code; QString recordSource; bool parameterized{}; };
struct NativeReportDetailGeometry {QList<QRect> fields;int width{},height{360};};
inline NativeReportDetailGeometry nativeReportDetailGeometry(const QStringList& columns,const QJsonValue& value) {
    if(columns.isEmpty() || columns.size()>32)throw VbaRuntimeError(3251,"Native report supports 1-32 columns");
    if(!value.isUndefined() && !value.isObject())throw VbaRuntimeError(5,"Invalid native report field layout");const auto positions=value.toObject();QSet<QString> keys;
    for(const auto& column:columns)keys.insert(column.toCaseFolded());for(auto it=positions.begin();it!=positions.end();++it)if(!keys.contains(it.key()) || !it.value().isObject())throw VbaRuntimeError(3251,"Report field layout does not match the source");
    const int width=qMax(900,9000/int(columns.size()));NativeReportDetailGeometry result;result.width=width*columns.size();
    for(int i=0;i<columns.size();++i) {
        const auto placement=positions.value(columns[i].toCaseFolded()).toObject();const QStringList allowed{"left","top","width","height"};for(auto it=placement.begin();it!=placement.end();++it)if(!allowed.contains(it.key()))throw VbaRuntimeError(3251,"Unsupported report geometry property");
        const auto number=[&](const QString& key,int fallback,int minimum){const auto v=placement.value(key);if(v.isUndefined())return fallback;const auto n=v.toDouble(-1);if(!v.isDouble() || !std::isfinite(n) || std::floor(n)!=n || n<minimum || n>30000)throw VbaRuntimeError(5,"Invalid report field geometry");return static_cast<int>(n);};
        const QRect rect(number("left",i*width+30,0),number("top",30,0),number("width",width-60,1),number("height",270,1));
        if(rect.x()+rect.width()+30>30000 || rect.y()+rect.height()+60>30000)throw VbaRuntimeError(5,"Report field extends beyond supported layout bounds");result.fields.append(rect);result.width=qMax(result.width,rect.x()+rect.width()+30);result.height=qMax(result.height,rect.y()+rect.height()+60);
    }
    return result;
}

inline NativeStoredReport nativeStoredReport(QString name,const QJsonObject& definition,QSqlDatabase database) {
    const auto quoted=[](QString value) {
        if (value.contains('\r') || value.contains('\n') || value.contains(QChar(0)))
            throw VbaRuntimeError(3251,"Native report metadata contains unsupported control characters");
        value.replace('"',"\"\""); return QString("\"")+value+"\"";
    };
    if (!database.isOpen()) throw VbaRuntimeError(3146,"Native report database unavailable");
    const auto source=definition.value("sql").toString();
    if (source.contains(QChar(0))) throw VbaRuntimeError(3251,"Native report SQL contains NUL");
    const auto plan=compileAccessQuery(source);
    if (!plan.makeTable.isEmpty() || !plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"Native report requires a read-only SELECT source");
    if (installAccessQueryViews(database)<0) throw VbaRuntimeError(3251,"Native report query views are busy");
    QVector<QString> columnTypes;
    const auto columns=accessQueryColumns(database,plan,&columnTypes); // prepare only, never step rows.
    const auto sourceView=nativeSourceView(definition.value("start_view"));validateNativeSourceView(database,source,sourceView);
    if (columns.isEmpty() || columns.size()>32) throw VbaRuntimeError(3251,"Native report automatic layout supports 1-32 columns");
    const auto captions=definition.value("field_captions").toObject();
    if(definition.contains("field_formats") && !definition.value("field_formats").isObject()) throw VbaRuntimeError(5,"Invalid native field Format catalog");
    const auto formats=definition.value("field_formats").toObject();
    QSet<QString> used;
    for (const auto& column:columns) {
        if (column.isEmpty() || used.contains(column.toCaseFolded())) throw VbaRuntimeError(3251,"Native report columns are empty or ambiguous");
        (void)quoted(column); used.insert(column.toCaseFolded());
    }
    QMap<QString,QString> precisionFieldTypes;for(int i=0;i<columns.size();++i)precisionFieldTypes.insert(columns[i].toCaseFolded(),columnTypes.value(i));
    const auto places=nativeDocumentPrecisionCatalog(definition.value("field_decimal_places"),columns,precisionFieldTypes);
    if(definition.contains("field_hide_duplicates")&&!definition.value("field_hide_duplicates").isObject())throw VbaRuntimeError(5,"Invalid native HideDuplicates catalog");const auto duplicateFields=definition.value("field_hide_duplicates").toObject();
    for(auto it=duplicateFields.begin();it!=duplicateFields.end();++it)if(!used.contains(it.key())||!it.value().isBool())throw VbaRuntimeError(5,"Invalid native HideDuplicates field");
    if(definition.contains("field_display_when")&&!definition.value("field_display_when").isObject())throw VbaRuntimeError(5,"Invalid native DisplayWhen catalog");
    const auto displayModes=definition.value("field_display_when").toObject();
    for(auto it=displayModes.begin();it!=displayModes.end();++it){const int mode=it.value().toInt(-1);if(!used.contains(it.key())||!it.value().isDouble()||it.value().toDouble()!=mode||mode<0||mode>2)throw VbaRuntimeError(5,"Invalid native field DisplayWhen");}
    const auto displayMode=[&](const QString& name){return displayModes.value(name.toCaseFolded()).toInt(0);};
    if(std::any_of(duplicateFields.begin(),duplicateFields.end(),[](const auto& value){return value.toBool();})&&(definition.value("can_grow").toBool()||definition.value("can_shrink").toBool()||definition.value("running_sum_can_grow").toBool()))throw VbaRuntimeError(3251,"HideDuplicates combined with dynamic text flow is not implemented");
    std::optional<int> dateGrouping;const auto dateGroupingValue=definition.value("date_grouping");
    if(!dateGroupingValue.isUndefined()) {
        const int mode=dateGroupingValue.toInt(-1);if(!dateGroupingValue.isDouble() || dateGroupingValue.toDouble()!=mode || mode<0 || mode>1) throw VbaRuntimeError(5,"Invalid native report DateGrouping setting");dateGrouping=mode;
    }
    const auto groups=nativeReportGroups(definition.value("groups"),columns,columnTypes,dateGrouping);
    const auto shrinkValue=definition.value("can_shrink"),detailShrinkValue=definition.value("detail_can_shrink");
    if((!shrinkValue.isUndefined()&&!shrinkValue.isBool())||(!detailShrinkValue.isUndefined()&&!detailShrinkValue.isBool()))throw VbaRuntimeError(5,"Invalid native report shrink settings");
    const bool shrink=shrinkValue.toBool(),detailShrink=detailShrinkValue.toBool();if(detailShrink&&!shrink)throw VbaRuntimeError(3251,"Detail shrink requires supported shrinking text controls");
    const auto runningModeValue=definition.value("running_sum_mode");
    const int runningMode=runningModeValue.isUndefined() ? 2 : runningModeValue.toInt(-1);
    if(!runningModeValue.isUndefined() && (!runningModeValue.isDouble() || (runningMode!=1 && runningMode!=2) || runningModeValue.toDouble()!=runningMode))
        throw VbaRuntimeError(5,"Invalid native running sum mode");
    const auto runningValue=definition.value("running_sum_field");
    if(!runningValue.isUndefined() && !runningValue.isString()) throw VbaRuntimeError(5,"Invalid running sum field");
    const auto runningField=runningValue.toString().trimmed();if(!runningField.isEmpty()&&duplicateFields.value(runningField.toCaseFolded()).toBool())throw VbaRuntimeError(3251,"HideDuplicates on a running sum is not implemented");
    const auto runningGrowValue=definition.value("running_sum_can_grow");
    if(!runningGrowValue.isUndefined() && !runningGrowValue.isBool())throw VbaRuntimeError(5,"Invalid running sum growth setting");
    const bool runningGrow=runningGrowValue.toBool();
    const auto runningNullValue=definition.value("running_sum_null_as_zero");
    if(!runningNullValue.isUndefined() && !runningNullValue.isBool())throw VbaRuntimeError(5,"Invalid running sum Null setting");
    const bool runningNullAsZero=runningNullValue.toBool();
    if((runningGrow || runningNullAsZero) && runningField.isEmpty())throw VbaRuntimeError(3251,"Running sum options require a running field");
    QString runningSource;
    if(!runningField.isEmpty()) {
        if(runningMode==1 && std::none_of(groups.cbegin(),groups.cend(),[](const auto& group) {return group.header || !group.footer.isEmpty();}))
            throw VbaRuntimeError(3251,"Running sum over group requires a group header or footer");
        int index=-1;for(int i=0;i<columns.size();++i) if(columns[i].compare(runningField,Qt::CaseInsensitive)==0) {index=i;break;}
        if(index<0) throw VbaRuntimeError(3265,"Running sum field is not in the report source");
        static const QSet<QString> numeric{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","REAL","DOUBLE","SINGLE_REAL","CURRENCY_REAL","CURRENCY_TICKS"};
        if(index>=columnTypes.size() || !numeric.contains(columnTypes[index].trimmed().toUpper()))
            throw VbaRuntimeError(3251,"Running sum requires a proven native numeric source field");
        if(runningNullAsZero) {
            // Make the user's explicit Null policy visible in the actual
            // Access control source. Convert Currency zero to Currency too.
            const auto type=columnTypes[index].trimmed().toUpper();
            runningSource="Nz(["+columns[index]+"],0)";
            if(type=="CURRENCY_TICKS" || type=="CURRENCY_REAL")runningSource="CCur("+runningSource+")";
            runningSource.prepend('=');
        }
    }
    const auto unique=[&used](QString base) {
        auto result=base; int suffix=1;
        while (used.contains(result.toCaseFolded())) result=base+QString::number(suffix++);
        used.insert(result.toCaseFolded()); return result;
    };
    const auto pageMode=[&](const QString& key) {
        const auto value=definition.value(key);if(value.isUndefined()) return 0;
        const int mode=value.toInt(-1);if(!value.isDouble() || mode<0 || mode>3 || value.toDouble()!=mode) throw VbaRuntimeError(5,"Invalid native report page header/footer setting");return mode;
    };
    const int pageHeader=pageMode("page_header"),pageFooter=pageMode("page_footer");
    const auto detailKeepValue=definition.value("detail_keep_together");if(!detailKeepValue.isUndefined()&&!detailKeepValue.isBool())throw VbaRuntimeError(5,"Invalid native report detail KeepTogether setting");
    const auto forceValue=definition.value("detail_force_new_page");
    const int force=forceValue.toInt(-1);
    if(!forceValue.isUndefined() && (!forceValue.isDouble() || force<0 || force>3 || forceValue.toDouble()!=force))
        throw VbaRuntimeError(5,"Invalid native report detail page break setting");
    const auto headerForceValue=definition.value("header_force_new_page");
    const int headerForce=headerForceValue.toInt(-1);
    if(!headerForceValue.isUndefined() && (!headerForceValue.isDouble() || headerForce<0 || headerForce>3 || headerForceValue.toDouble()!=headerForce))
        throw VbaRuntimeError(5,"Invalid native report header page break setting");
    const auto footerValue=definition.value("footer_expression");
    if(!footerValue.isUndefined() && !footerValue.isString()) throw VbaRuntimeError(5,"Invalid native report footer expression");
    const auto footerExpression=footerValue.toString().trimmed();
    if(!footerExpression.isEmpty() && (!footerExpression.startsWith('=') || footerExpression.size()>32768))
        throw VbaRuntimeError(5,"Report footer calculation must start with equals");
    (void)quoted(footerExpression);
    const auto footerFormat=nativeReportFooterFormat(definition.value("footer_format"),footerExpression,columns,columnTypes);
    const auto footerForceValue=definition.value("footer_force_new_page");
    const int footerForce=footerForceValue.toInt(0);
    if(!footerForceValue.isUndefined() && (!footerForceValue.isDouble() || footerForce<0 || footerForce>3 || footerForceValue.toDouble()!=footerForce))
        throw VbaRuntimeError(5,"Invalid native report footer page break setting");
    if(footerExpression.isEmpty() && footerForce) throw VbaRuntimeError(5,"Report footer page break requires a footer calculation");
    const auto code=definition.value("vba").toString();
    const auto bytes=code.toUtf8(); const auto analysis=analyzeVba(preprocessVbaConditional(std::string_view(bytes.constData(),bytes.size())));
    QSet<QString> procedures;
    for (const auto& procedure:analysis.procedures) procedures.insert(QString::fromStdString(procedure.name).toCaseFolded());
    const auto detailGeometry=nativeReportDetailGeometry(columns,definition.value("field_layout"));const int reportWidth=detailGeometry.width;
    QStringList lines{"Begin Report","Caption ="+quoted(definition.value("title").toString(name)),"Width ="+QString::number(reportWidth)};
    lines+=nativeSourceViewProperties(sourceView,quoted);
    lines<<"PageHeader ="+QString::number(pageHeader)<<"PageFooter ="+QString::number(pageFooter);
    if(dateGrouping) lines<<"DateGrouping ="+QString::number(*dateGrouping);
    for (const auto& event:{QString("Open"),QString("Load"),QString("NoData"),QString("Close")})
        if (procedures.contains(("Report_"+event).toCaseFolded())) lines<<"On"+event+" =\"[Event Procedure]\"";
    for(const auto& group:groups) lines<<"Begin BreakLevel"<<"ControlSource ="+quoted("["+group.field+"]")
        <<"SortOrder ="+QString::number(group.descending ? -1 : 0)<<"GroupHeader ="+QString::number(group.header ? -1 : 0)
        <<"GroupFooter ="+QString::number(group.footer.isEmpty() ? 0 : -1)<<"GroupOn ="+QString::number(group.groupOn)<<"GroupInterval ="+QString::number(group.groupInterval)<<"KeepTogether ="+QString::number(group.keepTogether)<<"End";
    lines<<"Begin FormHeader"<<"Height =600";
    if(!headerForceValue.isUndefined()) lines<<"ForceNewPage ="+QString::number(headerForce);
    lines<<"Begin Label"<<"Name ="+quoted(unique("native_report_title"))
        <<"Caption ="+quoted(definition.value("title").toString(name))<<"Width ="+QString::number(reportWidth-60)
        <<"Height =450"<<"FontWeight =700"<<"End"<<"End"<<"Begin PageHeader"<<"Height =450";
    for (int i=0;i<columns.size();++i) {
        lines<<"Begin Label"<<"Name ="+quoted(unique("label_"+columns[i]))<<"Caption ="+quoted(captions.value(columns[i].toCaseFolded()).toString(columns[i]))
            <<"Left ="+QString::number(detailGeometry.fields[i].x())<<"Width ="+QString::number(detailGeometry.fields[i].width())<<"Height =300";
        if(displayMode(columns[i]))lines<<"DisplayWhen ="+QString::number(displayMode(columns[i]));lines<<"End";
    }
    lines<<"End";
    if(force>0)for(const auto& group:groups)if(group.headerForceNewPage||group.footerForceNewPage)throw VbaRuntimeError(3251,"Group and detail page breaks cannot yet be combined");
    for(int level=0;level<groups.size();++level) if(groups[level].header) {
        const auto& group=groups[level];lines<<"Begin BreakHeader"<<"Name ="+quoted(unique("native_group_header_section_"+QString::number(level)))<<"BreakLevel ="+QString::number(level)<<"Height =450"<<"KeepTogether =-1"<<"RepeatSection ="+QString::number(group.repeatHeader ? -1 : 0);
        if(group.headerForceNewPage)lines<<"ForceNewPage ="+QString::number(group.headerForceNewPage);
        lines<<"Begin TextBox"<<"Name ="+quoted(unique("native_group_header_"+QString::number(level)))<<"ControlSource ="+quoted("["+group.field+"]")
            <<"Left =30"<<"Top =30"<<"Width ="+QString::number(reportWidth-60)<<"Height =300"<<"FontWeight =700";
        if(displayMode(group.field))lines<<"DisplayWhen ="+QString::number(displayMode(group.field));
        if(const auto format=formats.value(group.field.toCaseFolded());!format.isUndefined()) {if(!format.isString()) throw VbaRuntimeError(5,"Invalid native report group Format");lines<<"Format ="+quoted(format.toString());}
        if(places.contains(group.field.toCaseFolded()))lines<<"DecimalPlaces ="+QString::number(places.value(group.field.toCaseFolded()).toInt());
        lines<<"End"<<"End";
    }
    lines<<"Begin Section"<<"Height ="+QString::number(detailGeometry.height);
    if(!detailShrinkValue.isUndefined())lines<<"CanShrink ="+QString::number(detailShrink?-1:0);
    if(!detailKeepValue.isUndefined())lines<<"KeepTogether ="+QString::number(detailKeepValue.toBool()?-1:0);
    if(!forceValue.isUndefined()) lines<<"ForceNewPage ="+QString::number(force);
    for (int i=0;i<columns.size();++i) {
        const bool running=!runningField.isEmpty() && columns[i].compare(runningField,Qt::CaseInsensitive)==0;
        lines<<"Begin TextBox"<<"Name ="+quoted(columns[i])<<"ControlSource ="+quoted(running && !runningSource.isEmpty()?runningSource:"["+columns[i]+"]");
        if(const auto format=formats.value(columns[i].toCaseFolded());!format.isUndefined()) {if(!format.isString()) throw VbaRuntimeError(5,"Invalid native report field Format");lines<<"Format ="+quoted(format.toString());}
        if(places.contains(columns[i].toCaseFolded()))lines<<"DecimalPlaces ="+QString::number(places.value(columns[i].toCaseFolded()).toInt());
        if(running) {lines<<"RunningSum ="+QString::number(runningMode);if(runningGrow)lines<<"CanGrow =-1";}
        else if(definition.value("can_grow").toBool()) lines<<"CanGrow =-1";
        if(!shrinkValue.isUndefined())lines<<"CanShrink ="+QString::number(shrink?-1:0);
        if(duplicateFields.value(columns[i].toCaseFolded()).toBool())lines<<"HideDuplicates =-1";
        if(displayMode(columns[i]))lines<<"DisplayWhen ="+QString::number(displayMode(columns[i]));
        lines<<"Left ="+QString::number(detailGeometry.fields[i].x())<<"Top ="+QString::number(detailGeometry.fields[i].y())<<"Width ="+QString::number(detailGeometry.fields[i].width())<<"Height ="+QString::number(detailGeometry.fields[i].height())<<"End";
    }
    lines<<"End";
    for(int level=groups.size()-1;level>=0;--level) if(!groups[level].footer.isEmpty()) {
        lines<<"Begin BreakFooter"<<"Name ="+quoted(unique("native_group_footer_section_"+QString::number(level)))<<"BreakLevel ="+QString::number(level)<<"Height =450"<<"KeepTogether =-1";
        if(groups[level].footerForceNewPage)lines<<"ForceNewPage ="+QString::number(groups[level].footerForceNewPage);
        lines<<"Begin TextBox"<<"Name ="+quoted(unique("native_group_footer_"+QString::number(level)))<<"ControlSource ="+quoted(groups[level].footer);
        if(groups[level].footerRunningSum)lines<<"RunningSum =2";
        if(!groups[level].footerFormat.isEmpty())lines<<"Format ="+quoted(groups[level].footerFormat);
        lines<<"Left =30"<<"Top =30"<<"Width ="+QString::number(reportWidth-60)<<"Height =300"<<"FontWeight =700"<<"End"<<"End";
    }
    if(!footerExpression.isEmpty()) {
        lines<<"Begin FormFooter"<<"Height =450"<<"ForceNewPage ="+QString::number(footerForce)
            <<"Begin TextBox"<<"Name ="+quoted(unique("native_report_summary"))<<"ControlSource ="+quoted(footerExpression);
        if(!footerFormat.isEmpty())lines<<"Format ="+quoted(footerFormat);
        lines<<"Left =30"<<"Top =30"<<"Width ="+QString::number(reportWidth-60)<<"Height =300"<<"End"<<"End";
    }
    lines<<"Begin PageFooter"<<"Height =360"<<"Begin TextBox"<<"Name ="+quoted(unique("native_report_page"))
        <<"ControlSource =\"=CStr([Page]) & Chr(47) & CStr([Pages])\""<<"Top =30"<<"Width =900"<<"Height =270"<<"End"<<"End"<<"End";
    auto layout=lines.join('\n').toUtf8();
    if(definition.contains("conditional_formats")){
        const auto value=definition.value("conditional_formats");
        if(!nativeConditionalDesign(value,parseAccessFormLayout(QString::fromUtf8(layout)),true).isEmpty()){
            const auto end=layout.indexOf('\n');
            layout.insert(end,QByteArray(nativeReportConditionalDesignMarker)+char(34)+nativeConditionalDesignRevision(value.toObject())+char(34));
        }
    }
    return {std::move(name),layout,bytes,source,!plan.parameters.isEmpty()};
}
inline std::optional<NativeStoredReport> loadNativeStoredReport(QSqlDatabase database,const QString& name) {
    if (!database.isOpen() || !database.tables().contains("_la_objects",Qt::CaseInsensitive)) return {};
    QSqlQuery query(database); QString canonical; int rows=0;
    if (!query.exec("SELECT name FROM main._la_objects WHERE kind='report'")) throw VbaRuntimeError(3146,"Native report catalog query failed");
    while (query.next()) {
        if (++rows>1000000) throw VbaRuntimeError(3251,"Native report catalog limit exceeded");
        const auto candidate=query.value(0).toString();
        if (candidate.compare(name,Qt::CaseInsensitive)!=0) continue;
        if (!canonical.isEmpty()) throw VbaRuntimeError(5,"Native report name is ambiguous");
        canonical=candidate;
    }
    query.finish(); if (canonical.isEmpty()) return {};
    if (database.tables().contains("_la_access_artifacts",Qt::CaseInsensitive)) {
        if (!query.exec("SELECT name FROM main._la_access_artifacts WHERE kind='report'")) throw VbaRuntimeError(3146,"Imported report catalog query failed");
        while (query.next()) {
            if (++rows>1000000) throw VbaRuntimeError(3251,"Native report catalog limit exceeded");
            if (query.value(0).toString().compare(canonical,Qt::CaseInsensitive)==0) throw VbaRuntimeError(5,"Stored and imported report names conflict");
        }
        query.finish();
    }
    query.prepare("SELECT definition FROM main._la_objects WHERE kind='report' AND name=?"); query.addBindValue(canonical);
    if (!query.exec() || !query.next()) throw VbaRuntimeError(3146,"Native report definition query failed");
    QJsonParseError error; const auto document=QJsonDocument::fromJson(query.value(0).toByteArray(),&error); query.finish();
    if (error.error!=QJsonParseError::NoError || !document.isObject()) throw VbaRuntimeError(3251,"Native report definition is invalid");
    return nativeStoredReport(canonical,document.object(),database);
}
}
