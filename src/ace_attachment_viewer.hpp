#pragma once
#include "access_catalog.hpp"
#include <QDialog>
#include <QFile>
#include <QFileDialog>
#include <QHeaderView>
#include <QLabel>
#include <QMessageBox>
#include <QPushButton>
#include <QTableWidget>
#include <QVBoxLayout>
#include <QHBoxLayout>
#include <functional>
#include <algorithm>
namespace linaccess {
inline void showAceAttachmentViewer(QWidget* parent,const AccessAttachmentCatalog& evidence,const std::function<void()>& archive={}, int sourceRow=0) {
        QDialog dialog(parent);dialog.setObjectName("ace-attachment-viewer");dialog.setWindowTitle("ACE2010-Anhänge — nur lesen");dialog.resize(830,460);
        auto* layout=new QVBoxLayout(&dialog);
        auto* explanation=new QLabel(&dialog);explanation->setTextFormat(Qt::PlainText);explanation->setWordWrap(true);
        explanation->setText("Tabelle: "+evidence.sourceTable+(sourceRow>0 ? QString(" — Quellzeile %1").arg(sourceRow) : QString{})+". "+(archive ? QString("Quelle bleibt unverändert.") : QString("Nur-lesbare Anhangsdaten."))+" Zeilenpositionen sind die ursprüngliche Lesereihenfolge, keine dauerhaften Datensatzschlüssel.");layout->addWidget(explanation);
        auto* grid=new QTableWidget(&dialog);grid->setObjectName("ace-attachment-grid");grid->setColumnCount(7);
        grid->setHorizontalHeaderLabels({"Feld","Quellzeile","Komplexschlüssel","Anhang-ID","Dateiname","Dateityp","Bytes"});
        grid->setSelectionBehavior(QAbstractItemView::SelectRows);grid->setSelectionMode(QAbstractItemView::SingleSelection);grid->setEditTriggers(QAbstractItemView::NoEditTriggers);
        grid->horizontalHeader()->setSectionResizeMode(4,QHeaderView::Stretch);layout->addWidget(grid,1);
        QVector<const linaccess::AccessAttachmentRecord*> records;
        qsizetype parents=0;for(const auto& column:evidence.columns) {
            QMap<int,int> rowForKey;for(const auto& parent:column.parents) rowForKey.insert(parent.key,parent.row);
            parents+=sourceRow>0 ? std::count_if(column.parents.cbegin(),column.parents.cend(),[&](const auto& parent) {return parent.row==sourceRow;}) : column.parents.size();
            for(const auto& entry:column.attachments) {
                if(sourceRow>0 && rowForKey.value(entry.parentKey)!=sourceRow) continue;
                const int row=grid->rowCount();grid->insertRow(row);records.append(&entry);
                const QStringList values{column.name,QString::number(rowForKey.value(entry.parentKey)),QString::number(entry.parentKey),QString::number(entry.id),entry.name,entry.fileType,QString::number(entry.data.payload.size())};
                for(int c=0;c<values.size();++c) grid->setItem(row,c,new QTableWidgetItem(values[c]));
            }
        }
        auto* summary=new QLabel(&dialog);summary->setObjectName("ace-attachment-summary");summary->setTextFormat(Qt::PlainText);summary->setWordWrap(true);
        const auto overview=QString("%1 Anhang/Anhänge in %2 Anhangsfeld(ern), %3 Feld-/Datensatz-Zuordnungen.").arg(records.size()).arg(evidence.columns.size()).arg(parents)+
            (evidence.unsupportedColumns.isEmpty()?QString{}:" Nicht ausgewertet: "+evidence.unsupportedColumns.join(", "));
        summary->setText(overview);layout->addWidget(summary);
        auto* buttons=new QHBoxLayout;auto* save=new QPushButton("Anhang als neue Datei speichern …",&dialog);save->setObjectName("ace-attachment-save");save->setEnabled(false);
        auto* close=new QPushButton("Schließen",&dialog);buttons->addWidget(save);buttons->addStretch();buttons->addWidget(close);layout->addLayout(buttons);
        QObject::connect(close,&QPushButton::clicked,&dialog,&QDialog::accept);
        QObject::connect(grid,&QTableWidget::itemSelectionChanged,&dialog,[=] {save->setEnabled(grid->selectionModel()->hasSelection() && grid->currentRow()>=0 && grid->currentRow()<records.size());});
        QObject::connect(save,&QPushButton::clicked,&dialog,[&] {
            const int row=grid->currentRow();if(!grid->selectionModel()->hasSelection() || row<0 || row>=records.size()) return;
            const QByteArray payload=records[row]->data.payload;
            // Names/URLs from the input are never a path suggestion or opened.
            const auto destination=QFileDialog::getSaveFileName(&dialog,"ACE-Anhang als neue Datei speichern",{},"Alle Dateien (*)",nullptr,QFileDialog::DontConfirmOverwrite);
            if(destination.isEmpty()) return;
            QFile file(destination);if(!file.open(QIODevice::WriteOnly|QIODevice::NewOnly)) {QMessageBox::warning(&dialog,"Anhang konnte nicht gespeichert werden",file.errorString());return;}
            if(file.write(payload)!=payload.size() || !file.flush()) {
                auto error=file.errorString();if(!file.remove()) error+="\nDie unvollständige Datei konnte nicht entfernt werden.";
                QMessageBox::warning(&dialog,"Anhang konnte nicht gespeichert werden",error);return;
            }
            file.close();summary->setText(overview+" Gespeichert: "+destination);
        });
        if(archive && sourceRow==0 && !evidence.columns.isEmpty()) {
            auto* store=new QPushButton("Anhänge im Projekt archivieren",&dialog);store->setObjectName("ace-attachment-archive");buttons->insertWidget(1,store);
            QObject::connect(store,&QPushButton::clicked,&dialog,[&] {try {archive();summary->setText(overview+" Nur-lesbares Anhangsarchiv im Projekt gespeichert.");}
                catch(const std::exception& error) {QMessageBox::warning(&dialog,"Archivierung fehlgeschlagen",QString::fromUtf8(error.what()));}});
        }
        dialog.exec();
}
}
