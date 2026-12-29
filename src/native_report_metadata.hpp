#pragma once
#include "access_form_import.hpp"
#include <QCryptographicHash>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QRegularExpression>
#include <QSqlDatabase>
#include <QSet>
#include <QSqlError>
#include <utility>
#include <QSqlQuery>
#include <QVariant>

namespace linaccess {
// Supplemental design evidence is never a substitute for the original text.
// A complete, matching candidate is applied atomically; conflicts retain the
// original layout and its existing unsupported-output guards.
inline bool recoverReportGroupMetadata(AccessFormLayout& layout, QSqlDatabase db,
                                       const QString& reportName, const QByteArray& source) {
    if(layout.kind!=AccessDocumentKind::Report || layout.reportGroups.isEmpty() || !db.isOpen()) return false;
    QSqlQuery query(db);
    if(!query.prepare("SELECT r.source_sha256,m.source_bytes FROM main._la_access_artifacts r "
                      "JOIN main._la_access_artifacts m ON m.source_sha256=r.source_sha256 COLLATE NOCASE "
                      "AND m.name=r.name "
                      "WHERE r.kind='report' AND r.status='source_only' AND r.format='access-saveastext' "
                      "AND r.name=? AND r.source_bytes=? AND m.kind='report_metadata' "
                      "AND m.status='metadata_only' AND m.format='access-report-design-metadata' "
                      "AND length(m.source_bytes)<=65536 "
                      "AND NOT EXISTS (SELECT 1 FROM main._la_access_artifacts other "
                      "WHERE other.kind='report' AND other.name=r.name AND other.source_bytes=r.source_bytes "
                      "AND other.source_sha256<>r.source_sha256 COLLATE NOCASE) LIMIT 2")) return false;
    query.addBindValue(reportName);query.addBindValue(source);
    if(!query.exec() || !query.next()) return false;
    const auto origin=query.value(0).toString().toLower();
    const auto bytes=query.value(1).toByteArray();
    if(query.next() || query.lastError().isValid()) return false;
    query.finish();
    static const QRegularExpression hashPattern("^[0-9a-f]{64}$");
    if(!hashPattern.match(origin).hasMatch()) return false;
    QJsonParseError error;
    const auto json=QJsonDocument::fromJson(bytes,&error);
    if(error.error!=QJsonParseError::NoError || !json.isObject()) return false;
    const auto payload=json.object();
    if(payload.value("format").toString()!="linaccess-access-report-groups-v1" ||
       payload.value("view").toString()!="design" || payload.value("report_name").toString()!=reportName ||
       payload.value("source_sha256").toString()!=origin ||
       payload.value("report_sha256").toString()!=QString::fromLatin1(QCryptographicHash::hash(source,QCryptographicHash::Sha256).toHex()) ||
       !payload.value("levels").isArray()) return false;
    const auto levels=payload.value("levels").toArray();
    if(levels.size()!=10) return false;
    auto groups=layout.reportGroups;
    auto integer=[](const QJsonObject& item,const QString& name,int min,int max)->std::optional<int> {
        const auto v=item.value(name);const auto n=v.toInt(min);
        if(!v.isDouble() || v.toDouble()!=n || n<min || n>max) return {};
        return n;
    };
    auto boolean=[](const QJsonObject& item,const QString& name)->std::optional<bool> {
        const auto v=item.value(name);if(!v.isBool()) return {};return v.toBool();
    };
    auto merge=[](auto& old,const auto& observed) {
        if(!observed || (old && *old!=*observed)) return false;
        old=observed;return true;
    };
    for(int i=0;i<levels.size();++i) {
        if(!levels[i].isObject()) return false;
        const auto item=levels[i].toObject();
        if(integer(item,"index",0,9)!=i) return false;
        const auto status=item.value("status").toString();
        if(status!="read" && status!="unavailable") return false;
        const bool active=i<groups.size() && groups[i].controlSource && !groups[i].controlSource->trimmed().isEmpty();
        if(!active) {
            // No new group may be invented from the sidecar. Unavailable
            // slots remain unknown, not proof of an absent group.
            if(status=="read" && (!item.value("control_source").isString() ||
                 !item.value("control_source").toString().trimmed().isEmpty())) return false;
            continue;
        }
        auto& group=groups[i];
        if(status!="read" || !item.value("control_source").isString() ||
           item.value("control_source").toString()!=*group.controlSource ||
           !merge(group.sortOrder,boolean(item,"sort_order")) ||
           !merge(group.groupHeader,boolean(item,"group_header")) ||
           !merge(group.groupFooter,boolean(item,"group_footer")) ||
           !merge(group.groupOn,integer(item,"group_on",0,9)) ||
           !merge(group.groupInterval,integer(item,"group_interval",1,2147483647)) ||
           !merge(group.keepTogether,integer(item,"keep_together",0,2))) return false;
    }
    // The exported flags prove which level owns each band. If all
    // explicitly numbered bands of a given kind agree and exactly one
    // remaining band and level are unnumbered, the mapping is unique.
    // Never infer multiple missing indexes from names or ordering alone.
    auto bands=layout.reportGroupSections;
    for(const bool header:{true,false}) {
        QSet<int> expected,assigned;QVector<int> missing;
        for(int i=0;i<groups.size();++i) {
            const auto& group=groups[i];
            if(group.controlSource && !group.controlSource->trimmed().isEmpty() &&
               (header?group.groupHeader:group.groupFooter).value_or(false))expected.insert(i);
        }
        for(int i=0;i<bands.size();++i) {
            const auto& band=bands[i];if(band.header!=header)continue;
            if(!band.levelProven){missing.append(i);continue;}
            if(!expected.contains(band.level)||assigned.contains(band.level))return false;
            assigned.insert(band.level);
        }
        const auto remaining=expected-assigned;
        if(missing.size()!=remaining.size())return false;
        if(missing.size()==1){auto& band=bands[missing.front()];band.level=*remaining.cbegin();band.levelProven=true;}
    }
    layout.reportGroupSections=std::move(bands);
    layout.reportGroups=std::move(groups);
    return true;
}
}
