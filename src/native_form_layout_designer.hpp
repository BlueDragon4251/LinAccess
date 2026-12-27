#pragma once
#include <QDialog>
#include <QDialogButtonBox>
#include <QGraphicsRectItem>
#include <QGraphicsScene>
#include <QGraphicsSceneMouseEvent>
#include <QGraphicsView>
#include <QComboBox>
#include <QLabel>
#include <QVBoxLayout>
#include <QScrollBar>
#include <QTimer>
#include <QPainter>
#include <QFont>
#include <QMap>
#include <QSet>
#include <QRect>
#include <QSize>
#include <QtMath>
#include <functional>
#include <algorithm>

namespace linaccess {
struct NativeLayoutElement {
    QString name,caption,type,container;
    QRect rect;
    QSize minimum{1,1};
    int fieldRow{-1},controlRow{-1};
};
namespace layout_designer {
// Scene units are actual twips, so untouched geometry does not suffer a
// pixel->twip round trip. We draw with an explicit scale of 15 twips/pixel.
class LayoutBox final : public QGraphicsRectItem {
public:
    LayoutBox(const NativeLayoutElement& element,QRect limit,QSize minimum)
        : name_(element.name),caption_(element.caption),type_(element.type),limit_(limit),minimum_(minimum) {
        setRect(0,0,element.rect.width(),element.rect.height());setPos(element.rect.topLeft());
        setFlags(ItemIsMovable|ItemIsSelectable|ItemSendsGeometryChanges);
        setData(0,element.name);setBrush(type_=="Tab"?QColor(223,235,248):QColor(250,250,250));
        QPen border(QColor(80,90,110));border.setCosmetic(true);setPen(border);
        if(type_=="Tab")setZValue(-1);
    }
    QRect geometry() const {return QRect(qRound(pos().x()),qRound(pos().y()),qRound(rect().width()),qRound(rect().height()));}
protected:
    QVariant itemChange(GraphicsItemChange change,const QVariant& candidate) override {
        if(change==ItemPositionChange && scene()) {
            const auto position=candidate.toPointF();const int maxX=limit_.x()+limit_.width()-qRound(rect().width()),maxY=limit_.y()+limit_.height()-qRound(rect().height());
            return QPointF(qBound(limit_.x(),qRound(position.x()),qMax(limit_.x(),maxX)),qBound(limit_.y(),qRound(position.y()),qMax(limit_.y(),maxY)));
        }
        return QGraphicsRectItem::itemChange(change,candidate);
    }
    void paint(QPainter* painter,const QStyleOptionGraphicsItem* option,QWidget* widget) override {
        QGraphicsRectItem::paint(painter,option,widget);painter->save();painter->setClipRect(rect());auto font=painter->font();font.setPixelSize(150);painter->setFont(font);painter->setPen(QColor(38,50,66));
        auto text=caption_.isEmpty()?name_:caption_;
        painter->drawText(rect().adjusted(60,30,-60,-30),Qt::AlignLeft|Qt::AlignVCenter,text.prepend(type_=="Tab"?"Tab: ":QString{}));
        if(isSelected()){painter->setBrush(QColor(0,95,170));painter->setPen(Qt::NoPen);painter->drawRect(handle());}painter->restore();
    }
    void mousePressEvent(QGraphicsSceneMouseEvent* event) override {
        if(event->button()==Qt::LeftButton && handle().contains(event->pos())){setSelected(true);resizing_=true;resizeOffset_=rect().bottomRight()-event->pos();event->accept();return;}
        QGraphicsRectItem::mousePressEvent(event);
    }
    void mouseMoveEvent(QGraphicsSceneMouseEvent* event) override {
        if(resizing_){const auto local=event->scenePos()-pos()+resizeOffset_;const int maxW=limit_.x()+limit_.width()-qRound(pos().x()),maxH=limit_.y()+limit_.height()-qRound(pos().y());
            if(maxW>=minimum_.width() && maxH>=minimum_.height())setRect(0,0,qBound(minimum_.width(),qRound(local.x()),maxW),qBound(minimum_.height(),qRound(local.y()),maxH));event->accept();return;}
        QGraphicsRectItem::mouseMoveEvent(event);
    }
    void mouseReleaseEvent(QGraphicsSceneMouseEvent* event) override {if(resizing_){resizing_=false;event->accept();return;}QGraphicsRectItem::mouseReleaseEvent(event);}
private:
    QRectF handle() const {const qreal size=qMin(180.0,qMin(rect().width(),rect().height())/2);return QRectF(rect().right()-size,rect().bottom()-size,size,size);}
    QString name_,caption_,type_;QRect limit_;QSize minimum_;QPointF resizeOffset_;bool resizing_{};
};
}

inline bool editNativeFormLayout(QWidget* parent,QList<NativeLayoutElement>& elements,const std::function<void(const QList<NativeLayoutElement>&)>& validate) {
    if(elements.isEmpty())return false;
    auto working=elements;
    QDialog dialog(parent);dialog.setObjectName("native-form-layout-designer");dialog.setWindowTitle("Visueller Formularentwurf");dialog.resize(900,660);
    auto* layout=new QVBoxLayout(&dialog);auto* help=new QLabel("Steuerelemente ziehen; die blaue Ecke eines ausgewählten Elements ändert die Größe. Seiten werden einzeln angezeigt. Änderungen gelten erst nach OK.",&dialog);help->setWordWrap(true);layout->addWidget(help);
    auto* scope=new QComboBox(&dialog);scope->setObjectName("native-form-layout-scope");scope->addItem("Formular",QString{});for(const auto& item:working)if(item.type=="Page")scope->addItem("Seite: "+item.name,item.name);layout->addWidget(scope);
    auto* scene=new QGraphicsScene(&dialog);scene->setBackgroundBrush(QColor(237,241,247));auto* view=new QGraphicsView(scene,&dialog);view->setObjectName("native-form-layout-canvas");view->setRenderHint(QPainter::Antialiasing);view->setAlignment(Qt::AlignLeft|Qt::AlignTop);view->scale(1.0/15.0,1.0/15.0);layout->addWidget(view,1);
    auto* status=new QLabel(&dialog);status->setObjectName("native-form-layout-status");status->setWordWrap(true);layout->addWidget(status);auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);buttons->setObjectName("native-form-layout-buttons");layout->addWidget(buttons);
    QMap<int,layout_designer::LayoutBox*> displayed;
    const auto indexOf=[&](const QString& name){for(int i=0;i<working.size();++i)if(working[i].name.compare(name,Qt::CaseInsensitive)==0)return i;return -1;};
    const auto isDescendant=[&](int child,int ancestor){QSet<int> seen;for(int current=child;current>=0 && !seen.contains(current);){seen.insert(current);const auto container=working[current].container;if(container.isEmpty())break;current=indexOf(container);if(current==ancestor)return true;}return false;};
    const auto saveScene=[&]{for(auto it=displayed.cbegin();it!=displayed.cend();++it){auto& element=working[it.key()];const auto next=it.value()->geometry();const auto delta=next.topLeft()-element.rect.topLeft();if(element.type=="Tab" && !delta.isNull())for(int i=0;i<working.size();++i)if(isDescendant(i,it.key()))working[i].rect.translate(delta);element.rect=next;}};
    const auto showScope=[&](const QString& name){displayed.clear();scene->clear();const int parentIndex=name.isEmpty()?-1:indexOf(name);const QRect bounds=parentIndex<0?QRect(0,0,30000,30000):working[parentIndex].rect;
        scene->setSceneRect(QRectF(bounds).adjusted(-120,-120,120,120));QPen border(QColor(150,160,174));border.setCosmetic(true);auto* page=scene->addRect(QRectF(bounds),border,QBrush(Qt::white));page->setZValue(-10);
        for(int i=0;i<working.size();++i){const auto& element=working[i];if(element.type=="Page" || element.container.compare(name,Qt::CaseInsensitive)!=0)continue;QSize minimum=element.minimum;
            if(element.type=="Tab")for(int j=0;j<working.size();++j)if(isDescendant(j,i))minimum=minimum.expandedTo(QSize(working[j].rect.x()+working[j].rect.width()-element.rect.x(),working[j].rect.y()+working[j].rect.height()-element.rect.y()));
            auto* box=new layout_designer::LayoutBox(element,bounds,minimum);scene->addItem(box);displayed.insert(i,box);
        }
        status->setText(name.isEmpty()?"Formularfläche (maximal 30000 Twips je Achse)":"Seite: "+name+". Ihre Fläche wird im Steuerelementeditor festgelegt.");view->horizontalScrollBar()->setValue(view->horizontalScrollBar()->minimum());view->verticalScrollBar()->setValue(view->verticalScrollBar()->minimum());
    };
    QObject::connect(scope,&QComboBox::currentIndexChanged,&dialog,[&]{saveScene();showScope(scope->currentData().toString());});
    QObject::connect(scene,&QGraphicsScene::selectionChanged,&dialog,[&]{const auto selected=scene->selectedItems();if(selected.size()!=1)return;auto* box=dynamic_cast<layout_designer::LayoutBox*>(selected.front());if(!box)return;const auto r=box->geometry();status->setText(box->data(0).toString()+": "+QString::number(r.x())+", "+QString::number(r.y())+" / "+QString::number(r.width())+" × "+QString::number(r.height())+" Twips");});
    QObject::connect(buttons,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);QObject::connect(buttons,&QDialogButtonBox::accepted,&dialog,[&]{try{saveScene();validate(working);elements=working;dialog.accept();}catch(const std::exception& error){status->setText(QString::fromUtf8(error.what()));}});
    showScope({});QTimer::singleShot(0,&dialog,[view]{view->horizontalScrollBar()->setValue(view->horizontalScrollBar()->minimum());view->verticalScrollBar()->setValue(view->verticalScrollBar()->minimum());});return dialog.exec()==QDialog::Accepted;
}
}
