#pragma once
#include "vba_expression.hpp"
#include <QStringList>
#include <QVariant>
#include <QMetaType>

namespace linaccess {
// Every field is an already-quoted physical SQL identifier. The caller
// anchors the row identity, membership and transaction; this helper adds
// the exact observed raw value to that same mutation predicate.
inline QString observedRecordPredicate(const QStringList& fields,const QVariantList& original,QVariantList& bindings) {
    if(original.size()!=fields.size() || fields.isEmpty())
        throw VbaRuntimeError(3251,"Original record projection is unavailable");
    QString predicate;
    for(qsizetype i=0;i<original.size();++i) {
        const auto& field=fields[i];
        if(original[i].isNull())predicate+=" AND "+field+" IS NULL";
        // QSQLITE can bind zero-length null-backed Qt containers as SQL
        // NULL. Use typed empty literals, not a coerced null parameter.
        else if(original[i].metaType().id()==QMetaType::QByteArray && original[i].toByteArray().isEmpty())
            predicate+=" AND typeof("+field+")='blob' AND "+field+" IS X''";
        else if(original[i].metaType().id()==QMetaType::QString && original[i].toString().isEmpty())
            predicate+=" AND typeof("+field+")='text' AND "+field+" COLLATE BINARY IS ''";
        else {
            // Both storage class and exact value are significant, even
            // when the source column uses a case-insensitive collation.
            predicate+=" AND typeof("+field+")=typeof(?) AND "+field+" COLLATE BINARY IS ?";
            bindings.append(original[i]);bindings.append(original[i]);
        }
    }
    return predicate;
}
}
