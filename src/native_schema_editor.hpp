#pragma once
#include "vba_expression.hpp"
#include <QSqlDatabase>
#include <QMap>
#include <QJsonObject>
#include <QSet>
#include <QString>
#include <optional>
namespace linaccess {
struct NativeFieldDisplayProperties {std::optional<QString> caption,description;bool nativeOwned{};std::optional<QString> format;std::optional<QJsonObject> sourcePresentation;std::optional<int> decimalPlaces;std::optional<QString> nativeInputMask;};
// Only declared exact Decimal columns with the matching physical constraint.
QMap<QString,QPair<int,int>> nativeTableDecimalTypes(QSqlDatabase database,const QString& table);
QMap<QString,NativeFieldDisplayProperties> nativeTableFieldDisplayProperties(QSqlDatabase database,const QString& table);
QSet<QString> nativeFieldValidationStrictNulls(QSqlDatabase database,const QString& table);
// True only for an owned native Currency declaration with exact supported storage.
bool nativeFieldHasExactCurrencyStorage(QSqlDatabase database,const QString& table,const QString& field);
// True only for an owned exact Decimal relationship key with enforced CHECK storage.
bool nativeFieldHasExactDecimalRelationStorage(QSqlDatabase database,const QString& table,const QString& field);
// True only for an owned native Date declaration with canonical storage.
bool nativeFieldHasCanonicalDateStorage(QSqlDatabase database,const QString& table,const QString& field);
// C++ desktop designer only: DAO CreateField(dbDecimal) cannot author
// the Jet Decimal type. Do not expose this builder helper as a VBA member.
void appendDesignerDecimalField(const std::shared_ptr<VbaObject>& detachedTable,const QString& name,
                                int precision,int scale,bool required,const QString& defaultSource={});
// Native desktop field designer for existing owned tables. No DAO CREATEFIELD
// extension is exposed to VBA.
void appendDesignerDecimalFieldToExisting(QSqlDatabase database,const QString& table,const QString& name,
                                          int precision,int scale,bool required,const QString& defaultSource={},
                                          const QString& validationRule={},const QString& validationText={});

// Atomic same-type native field edit: Required, DefaultValue, AllowZeroLength,
// bounded ValidationRule/ValidationText, Text Size, or a separate Name rename.
// Existing values are never truncated or filled.
// Designer operation: numeric non-counter fields, exact values/defaults only.
void changeNativeNumericFieldType(QSqlDatabase database,const QString& table,const QString& field,int type);
// Native desktop Decimal shape migration, only if every stored value and
// default fits exactly. No rounding and no generic DAO datatype conversion.
void changeNativeDecimalFieldShape(QSqlDatabase database,const QString& table,const QString& field,int precision,int scale);

// Atomically replace one native table record rule and its message.
void updateNativeTableValidation(QSqlDatabase database,const QString& table,const QString& rule,const QString& message);
void updateNativeFieldProperties(QSqlDatabase database,const QString& table,const QString& field,const QMap<QString,VbaValue>& properties);
// Desktop authoring: a validated lookup for an existing owned scalar field.
// Absent configuration clears the lookup without editing any stored value.
void updateNativeFieldLookup(QSqlDatabase database,const QString& table,const QString& field,const std::optional<QJsonObject>& configuration);
}
