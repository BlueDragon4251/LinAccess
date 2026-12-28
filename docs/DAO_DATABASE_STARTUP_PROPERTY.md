# DAO Database.Properties and native StartupForm (Access 2003)

The native database now exposes the named, implemented DAO properties
`Name` (Text), `Connect` (empty for the native local database), `Updatable`
and `Transactions` (Boolean), and `RecordsAffected` (Long). These are live
observations of the actual native Database object, not a report of Jet engine
version, security, replication or external provider metadata. Their normal
native metadata getters are read-only. Unknown members, complete Count,
ordinal lookup and enumeration remain explicitly unsupported rather than
presenting an incomplete list as the Access collection.

Access 2003's [StartupForm property](https://learn.microsoft.com/en-us/previous-versions/office/aa196599(v=office.11))
describes creating the Text property with DAO CreateProperty and appending
it to Database.Properties, and applying it on the next database open.
The native subset supports, for an owned native project:

```vb
Dim db As DAO.Database
Dim prop As DAO.Property
Set db = CurrentDb
Set prop = db.CreateProperty("StartupForm", dbText, "")
db.Properties.Append prop
db.Properties("StartupForm") = "My native form"
```

Only a real existing nonparameterized native form is accepted, with the
canonical name stored. Setting the property never opens a form immediately.
An explicit empty string is an existing DAO property with no startup form;
deleting it removes the property. Missing lookup raises 3270, duplicate
append raises 3367, and Null/invalid targets and foreign or attached property
objects are refused. Non-DDL dbText creation is supported for this specific
database property, not arbitrary Access system/custom properties. The GUI
still removes the setting when the user explicitly clears it.

The native setting shares the guarded startup configuration used by Tools,
document rename and deletion. The earlier exact v1 setting can still be
read. New explicit writes use v2 with a stable UUID, retained on ordinary
updates/rename and replaced after deletion/recreation. A legacy v1 held
property remains tied to its exact legacy revision until explicitly upgraded;
held references refuse deleted/replaced identity and DAO rollback. A failed
validation leaves the previous setting intact. A v2 setting missing a valid
identity is still malformed, not accepted as a startup instruction. This
metadata is native project state, not recovered original Jet properties or a
claim that older LinAccess binaries understand v2.

The existing trusted-open behavior is unchanged: a deliberately opened
project runs its valid AutoExec under existing guards, then the still-current
configured form. External file launch and Shift bypass both; invalid setting
or intervening setting changes never open an unintended form. No broader
Access startup property, security suppression, original imported startup
inference or exact Access 11.0 event-order claim is introduced.

The startup target uses the same full native form validator as the graphical
designer. Its pure model/validation code was moved unchanged into the data
library, sharing the control metadata with the existing Qt editor. This
avoids adding Qt Widgets to the data-only DAO library or accepting an
unvalidated stored form simply because the call originates in DAO.

Native tests use a genuinely authored form and execute actual VBA
CreateProperty/Append/default assignment, then observe its Form_Load SQL
trace on the next trusted project open with no intervening GUI save. Blank
survives reopening without a form launch. The property is also observed
through the existing GUI, and identity, validation, transaction rollback,
read-only/foreign connection and deletion/recreation are exercised.
