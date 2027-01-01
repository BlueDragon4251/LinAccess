#pragma once
#include "native_advanced_filter_window.hpp"
#include "access_query.hpp"
#include "dao_database.hpp"
#include <QInputDialog>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QScopeGuard>
#include <QSqlQuery>
#include <QUuid>

namespace linaccess {
// Convert only representable native criteria. A Filter By Form row
// has one editor per physical field; duplicate criteria on the same field
// in a single advanced row cannot be silently merged.
inline NativeAdvancedFilterResult advancedFromCriteriaRows(const QVector<NativeAdvancedFilterField>& advanced,
    const QVector<NativeCriteriaField>& fields,const QVariantList& rows,const QVector<QPair<int,Qt::SortOrder>>& sort) {
    if(rows.size()>8)throw VbaRuntimeError(3251,"Saved query has too many alternative rows for the native design grid");
    QVariantList columns;QSet<int> seen;
    const auto append=[&](const NativeAdvancedFilterField& field,int direction) {
        if(seen.contains(field.column))return;seen.insert(field.column);
        QStringList criteria;for(int i=0;i<rows.size();++i) {
            QString text;
            for(const auto& input:fields)if(input.field==field.name&&input.enabled) {
                const auto next=rows[i].toMap().value(input.key).toString();if(!next.isEmpty()&&!text.isEmpty())throw VbaRuntimeError(3251,"Ambiguous Filter By Form field");if(!next.isEmpty())text=next;
            }
            criteria.append(text);
        }
        columns.append(QVariantMap{{"column",field.column},{"field",field.name},{"sort",direction},{"criteria",criteria}});
    };
    for(const auto& item:sort) {
        const auto it=std::find_if(advanced.cbegin(),advanced.cend(),[&](const auto& field){return field.column==item.first;});
        if(it==advanced.cend()||seen.contains(item.first))throw VbaRuntimeError(3251,"Sort field unavailable for saved query");
        append(*it,int(item.second));
    }
    for(const auto& input:fields)if(input.enabled) {
        bool used=false;for(const auto& row:rows)used|=!row.toMap().value(input.key).toString().trimmed().isEmpty();
        if(!used)continue;
        const auto it=std::find_if(advanced.cbegin(),advanced.cend(),[&](const auto& field){return field.name==input.field;});
        if(it==advanced.cend())throw VbaRuntimeError(3420,"Filter By Form field unavailable");
        append(*it,-1);
    }
    for(const auto& row:rows) {const auto values=row.toMap();for(auto it=values.cbegin();it!=values.cend();++it)if(!it.value().toString().trimmed().isEmpty()&&
        std::none_of(fields.cbegin(),fields.cend(),[&](const auto& field){return field.enabled&&field.key==it.key();}))throw VbaRuntimeError(3420,"Filter By Form value unavailable");}
    return compileNativeAdvancedColumns(advanced,columns);
}
inline QVariantList criteriaRowsFromAdvanced(const NativeAdvancedFilterResult& result,const QVector<NativeCriteriaField>& fields) {
    QVector<QVariantMap> rows(8);
    for(const auto& entry:result.columns) {
        const auto column=entry.toMap();const auto criteria=column.value("criteria").toStringList();
        if(criteria.size()>rows.size())throw VbaRuntimeError(3251,"Saved alternative rows exceed bounds");
        for(int i=0;i<criteria.size();++i)if(!criteria[i].isEmpty()) {
            const auto fieldName=column.value("field").toString();
            const auto input=std::find_if(fields.cbegin(),fields.cend(),[&](const auto& field){return field.enabled&&field.field==fieldName;});
            if(input==fields.cend()||rows[i].contains(input->key))throw VbaRuntimeError(3251,"Saved criterion cannot be represented in Filter By Form");
            rows[i].insert(input->key,criteria[i]);
        }
    }
    QVariantList resultRows;for(const auto& row:rows)if(!row.isEmpty())resultRows.append(row);return resultRows;
}
// Physical source only. The caller separately proves the live document
// and its clean source around input dialogs and actual query creation.
class NativeAdvancedTableQueryStore {
public:
    NativeAdvancedTableQueryStore(QSqlDatabase db,QString table,QString schema,QStringList recordFields,
                                  QVector<NativeAdvancedFilterField> fields,std::function<void()> prove)
        :db_(std::move(db)),table_(std::move(table)),schema_(std::move(schema)),recordFields_(std::move(recordFields)),
         fields_(std::move(fields)),prove_(std::move(prove)) {
        QVariantList fieldProof;for(const auto& field:fields_)fieldProof.append(QVariantMap{{"name",field.name},{"column",field.column},{"type",field.type},{"sortable",field.sortable}});
        fieldJson_=QJsonArray::fromVariantList(fieldProof);
    }
    bool save(QWidget* dialog,const NativeAdvancedFilterResult& result) {
        prove_();const auto sql=sqlFor(result);bool accepted=false;
        const auto queryName=QInputDialog::getText(dialog,"Als Abfrage speichern","Abfragename",QLineEdit::Normal,{},&accepted).trimmed();
        if(!accepted)return false;prove_();
        if(queryName.isEmpty())throw VbaRuntimeError(5,"Query name required");
        const auto savepoint="la_save_advanced_query_"+QUuid::createUuid().toString(QUuid::Id128);
        QSqlQuery q(db_);if(!q.exec("SAVEPOINT "+savepoint))throw VbaRuntimeError(3146,"Cannot begin advanced query save");
        bool committed=false;const auto rollback=qScopeGuard([&]{if(!committed){q.exec("ROLLBACK TO "+savepoint);q.exec("RELEASE "+savepoint);}});
        (void)makeDaoDatabase(db_)->member("CreateQueryDef",{VbaValue::string(queryName.toStdString()),VbaValue::string(sql.toStdString())});
        QJsonObject meta{{"version",1},{"table",table_},{"schema",schema_},{"fields",fieldJson_},{"columns",QJsonArray::fromVariantList(result.columns)}};
        QJsonObject definition{{"sql",sql},{"advanced_filter_grid",meta}};
        q.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name=?");
        q.addBindValue(QString::fromUtf8(QJsonDocument(definition).toJson(QJsonDocument::Compact)));q.addBindValue(queryName);
        if(!q.exec()||q.numRowsAffected()!=1)throw VbaRuntimeError(3146,"Cannot save native advanced grid");q.finish();
        if(readGrid(queryName)!=result.columns)throw VbaRuntimeError(3420,"Advanced query grid did not round-trip");
        prove_();if(!q.exec("RELEASE "+savepoint))throw VbaRuntimeError(3146,"Cannot finalize advanced query save");
        committed=true;return true;
    }
    std::optional<QVariantList> load(QWidget* dialog) {
        prove_();QSqlQuery q(db_);if(!q.exec("SELECT name FROM main._la_objects WHERE kind='query' ORDER BY name"))throw VbaRuntimeError(3146,"Cannot list saved queries");
        QStringList candidates;while(q.next())candidates.append(q.value(0).toString());q.finish();QStringList available;
        for(const auto& candidate:candidates)try{(void)readGrid(candidate);available.append(candidate);}catch(const VbaRuntimeError&){}
        if(available.isEmpty())throw VbaRuntimeError(3265,"No matching native advanced query");
        bool accepted=false;const auto selected=QInputDialog::getItem(dialog,"Aus Abfrage laden","Abfrage",available,0,false,&accepted);
        if(!accepted)return std::nullopt;prove_();return readGrid(selected);
    }
private:
    QString sqlFor(const NativeAdvancedFilterResult& result) const {
        const auto quoted=[](QString field){field.replace(']',"]]");return "["+field+"]";};
        auto sql=QString("SELECT * FROM ")+quoted(table_);
        if(!result.filter.isEmpty())sql+=" WHERE "+result.filter;
        QStringList terms;for(const auto& key:result.sort) {
            const auto field=recordFields_.value(key.first);if(field.isEmpty())throw VbaRuntimeError(3420,"Saved query sort field unavailable");
            terms.append(quoted(field)+(key.second==Qt::DescendingOrder?" DESC":" ASC"));
        }
        if(!terms.isEmpty())sql+=" ORDER BY "+terms.join(", ");
        const auto plan=compileAccessQuery(sql);
        if(!plan.parameters.isEmpty()||accessQueryColumns(db_,plan)!=recordFields_)throw VbaRuntimeError(3251,"Saved query projection cannot be verified");
        return sql;
    }
    QVariantList readGrid(const QString& queryName) const {
        QSqlQuery query(db_);query.prepare("SELECT definition FROM main._la_objects WHERE kind='query' AND name=?");query.addBindValue(queryName);
        if(!query.exec()||!query.next())throw VbaRuntimeError(3265,"Saved advanced query unavailable");
        const auto definition=QJsonDocument::fromJson(query.value(0).toByteArray()).object();query.finish();const auto meta=definition.value("advanced_filter_grid").toObject();
        if(meta.value("version").toInt()!=1||meta.value("table").toString()!=table_||meta.value("schema").toString()!=schema_||meta.value("fields").toArray()!=fieldJson_)
            throw VbaRuntimeError(3420,"Saved advanced query source changed");
        const auto compiled=compileNativeAdvancedColumns(fields_,meta.value("columns").toArray().toVariantList());
        const auto expected=sqlFor(compiled);
        if(definition.value("sql").toString()!=expected||accessQuerySource(db_,queryName)!=expected)throw VbaRuntimeError(3420,"Saved query SQL does not match the grid");
        return compiled.columns;
    }
    QSqlDatabase db_;
    QString table_,schema_;
    QStringList recordFields_;
    QVector<NativeAdvancedFilterField> fields_;
    std::function<void()> prove_;
    QJsonArray fieldJson_;
};
}
