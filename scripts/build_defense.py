#!/usr/bin/env python3
"""Build an editable defence deck, speaker text and guide from repository data.

PDF export is a separate LibreOffice step; see docs/defense/README.md.
"""
import argparse
import json
import re
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from pptx.oxml.xmlchemy import OxmlElement
from docx import Document
from docx.shared import Inches as DInches, Pt as DPt, RGBColor as DColor
from docx.oxml import OxmlElement as DElement
from docx.oxml.ns import qn

from capacity import calculate

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'docs' / 'defense'
DATA = json.loads((OUT / 'content.json').read_text())
MODEL = calculate()
FONT = 'Arial'
C = {'bg':'F7F6F1', 'navy':'142638', 'teal':'087F7A', 'orange':'CA6039',
     'muted':'51636C', 'line':'D6DFDC', 'white':'FFFFFF', 'pale':'E7EFEB',
     'warm':'F5E7DD', 'ink':'192E3D'}
prs = Presentation()
prs.slide_width = Inches(13.333333)
prs.slide_height = Inches(7.5)
prs.core_properties.title = DATA['title']
prs.core_properties.subject = 'Архитектура распределённого агрегатора доставки'
prs.core_properties.author = DATA['author']
prs.core_properties.keywords = 'доставка, архитектура, транзакции, отказоустойчивость'


def rgb(key):
    return RGBColor.from_string(C.get(key, key))


def shape(sl, x, y, w, h, fill='white', line=None, radius=False):
    s = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
                            Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = rgb(fill)
    if line: s.line.color.rgb = rgb(line)
    else: s.line.fill.background()
    effect=s._element.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}effectRef')
    if effect is not None:effect.set('idx','0')
    if radius:
        try: s.adjustments[0] = .12
        except (AttributeError, IndexError): pass
    return s


def text(sl, x, y, w, h, value, size=20, color='navy', bold=False,
         align=None, margin=0, valign=MSO_ANCHOR.TOP, link=None):
    s = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf=s.text_frame; tf.clear(); tf.word_wrap=True
    tf.margin_left=tf.margin_right=Inches(margin)
    tf.margin_top=tf.margin_bottom=Inches(margin)
    tf.vertical_anchor=valign
    for i,line in enumerate(str(value).split('\n')):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.text=line; p.font.name=FONT; p.font.size=Pt(size)
        p.font.color.rgb=rgb(color); p.font.bold=bold
        p.space_after=Pt(5)
        if align is not None: p.alignment=align
        if link:
            for r in p.runs:
                r.hyperlink.address=link
                r.font.color.rgb=rgb(color);r.font.underline=False
    return s


def line(sl, x1, y1, x2, y2, color='muted', arrow=True, width=1.5):
    c=sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb=rgb(color); c.line.width=Pt(width)
    if arrow:
        ln=c._element.spPr.get_or_add_ln()
        tail=OxmlElement('a:tailEnd');tail.set('type','triangle');tail.set('w','med');tail.set('len','med');ln.append(tail)
    return c


def base(title, num, dark=False, backup=False):
    s=prs.slides.add_slide(prs.slide_layouts[6]);s.background.fill.solid()
    s.background.fill.fore_color.rgb=rgb('navy' if dark else 'bg')
    text(s,.6,.28,9,.28,'РЯДОМ  /  АРХИТЕКТУРА ДОСТАВКИ' + ('  /  РЕЗЕРВ' if backup else ''),11,'pale' if dark else 'muted',True)
    text(s,.6,.83,12.1,.95,title,29,'white' if dark else 'navy',True)
    text(s,.6,7.1,9,.22,'Максим Фетисов  ·  Зачёт  ·  29.11.2026',10,'pale' if dark else 'muted')
    text(s,11.2,7.06,1.5,.3,f'{num:02d} / ' + ('РЕЗЕРВ' if backup else '10'),11,'pale' if dark else 'muted',align=PP_ALIGN.RIGHT)
    for i in range(10):
        shape(s,.6+i*.65,6.94,.5,.035,'teal' if i<num and not backup else ('muted' if dark else 'line'))
    return s


def card(sl,x,y,w,h,title,body,accent='teal',size=20):
    shape(sl,x,y,w,h,'white',radius=True)
    shape(sl,x,y,.055,h,accent)
    text(sl,x+.2,y+.18,w-.4,.65,title,size,accent,True)
    text(sl,x+.2,y+.95,w-.4,h-1.03,body,18,'navy')


def node(sl,x,y,w,h,title,body='',fill='white',accent='navy'):
    shape(sl,x,y,w,h,fill,'line',True)
    text(sl,x+.13,y+.13,w-.26,.45,title,20,accent,True,PP_ALIGN.CENTER)
    if body:text(sl,x+.13,y+.62,w-.26,h-.65,body,15,'muted',align=PP_ALIGN.CENTER)


def band(sl,value,y=6.25,color='pale',ink='teal'):
    shape(sl,.6,y,12.1,.45,color,radius=True)
    text(sl,.78,y+.09,11.75,.3,value,15,ink)


def table(sl,headers,rows,widths,x=.6,y=1.8,row_h=.75,fs=17):
    pos=[x]
    for w in widths:pos.append(pos[-1]+w)
    shape(sl,x,y,sum(widths),.48,'navy')
    for j,h in enumerate(headers):text(sl,pos[j]+.12,y+.11,widths[j]-.22,.3,h,14,'white',True)
    yy=y+.48
    for i,row in enumerate(rows):
        shape(sl,x,yy,sum(widths),row_h,'white' if i%2==0 else 'pale')
        for j,v in enumerate(row):text(sl,pos[j]+.12,yy+.13,widths[j]-.22,row_h-.18,v,fs,'navy',j==0)
        yy+=row_h
    return yy


def add_notes(sl,item):
    sl.notes_slide.notes_text_frame.text=(f"Слайд {len(prs.slides)}. Бюджет {item['seconds']} секунд.\n\n"+item['speech'])


# 01 — Product
s=base(DATA['slides'][0]['title'],1,True)
text(s,.65,2.12,7.1,1.15,'РЯДОМ',64,'white',True)
text(s,.68,3.4,7.1,1.05,'Заказ → оплата → доставка\nОдин ресторан в одном заказе',25,'pale')
shape(s,8.9,2.1,3.75,2.45,'teal',radius=True)
text(s,9.2,2.4,3.1,.8,'1,2 млн',48,'white',True)
text(s,9.2,3.4,3.1,.8,'активных покупателей\nв месяц · проектная цель',18,'white')
shape(s,.65,5.3,12,.86,'white',radius=True)
text(s,.9,5.52,11.45,.5,'Критические транзакции + частые геопозиции + независимая аналитика',21,'navy',True)
add_notes(s,DATA['slides'][0])

# 02 — Load
s=base(DATA['slides'][1]['title'],2)
for x,val,label in [(.6,'1,2 млн','MAU покупателей'),(4.7,'300 тыс.','DAU = MAU ×25%'),(8.8,'120 тыс.','заказов/сутки = DAU ×0,4')]:
    shape(s,x,1.85,3.9,1.3,'white',radius=True);text(s,x+.2,2.02,3.5,.6,val,34,'teal',True);text(s,x+.2,2.72,3.5,.25,label,15,'muted')
text(s,.65,3.5,5.4,.5,'Пик API ≈2992 запроса/с',27,'navy',True)
text(s,.65,4.15,5.25,1.18,'Средний поток: 665 запросов/с\nGPS: 20 000 курьеров /10 с\nОстальной трафик: пик ×6',21,'muted')
shape(s,6.3,3.8,6.1,.75,'navy',radius=True);shape(s,6.3,3.8,6.1*2000/MODEL['totals']['peak_rps'],.75,'teal')
text(s,6.5,3.98,3.3,.4,'GPS 2000',23,'white',True);text(s,10.62,3.98,1.55,.4,'992',23,'white',True,PP_ALIGN.RIGHT)
text(s,6.3,4.82,6.1,.65,'67% пика — координаты\n×2 аудитории →≈5983 API RPS',20,'muted')
text(s,.65,5.65,11.7,.35,'География MAU: Москва и область 45%  ·  Петербург и область 20%  ·  другие города 35%',16,'muted')
band(s,'Поведение, география и пики — допущения; коэффициенты проверяются после запуска.')
add_notes(s,DATA['slides'][1])

# 03 — Architecture
s=base(DATA['slides'][2]['title'],3)
node(s,.6,3.07,2.0,1.28,'Envoy','L4 → L7\nREST / JWT')
node(s,3.25,2.0,2.5,1.22,'Orders','Владелец заказа')
node(s,6.45,2.0,2.45,1.22,'PostgreSQL','Транзакция + outbox','pale','teal')
node(s,3.25,4.13,2.5,1.22,'Tracking','Приём GPS')
node(s,6.45,4.13,2.45,1.22,'Redis','Последняя позиция','pale','teal')
node(s,9.65,4.13,2.95,1.22,'Kafka','Поток + replay','pale','teal')
node(s,9.65,5.72,2.95,.88,'ClickHouse','История / OLAP')
line(s,2.6,3.47,3.25,2.67);line(s,2.6,3.85,3.25,4.67)
line(s,5.75,2.61,6.45,2.61);line(s,5.75,4.74,6.45,4.74)
line(s,5.75,5.1,6.08,5.1,arrow=False)
line(s,6.08,5.1,6.08,5.53,arrow=False)
line(s,6.08,5.53,9.32,5.53,arrow=False)
line(s,9.32,5.53,9.32,4.74,arrow=False)
line(s,9.32,4.74,9.65,4.74)
text(s,8.55,5.56,.65,.22,'GPS',11,'muted')
line(s,11.12,5.35,11.12,5.72)
line(s,4.5,3.22,4.5,3.65,arrow=False);line(s,4.5,3.65,11.12,3.65,arrow=False);line(s,11.12,3.65,11.12,4.13)
text(s,6.0,3.29,4.8,.3,'outbox → обработчики заказа',14,'muted')
shape(s,.6,5.82,8.28,.69,'white',radius=True)
text(s,.8,6.0,7.9,.35,'CDN → S3: изображения  ·  Profile/Catalog → PG/Redis',16,'muted')
text(s,.6,1.7,11.9,.25,'Клиенты: покупатель, ресторан, курьер. Схема упрощена; ответы и мониторинг опущены.',13,'muted')
add_notes(s,DATA['slides'][2])

# 04 — Runtime and balancing
s=base(DATA['slides'][3]['title'],4)
card(s,.6,1.85,3.9,3.95,'01  Envoy / least request','Разная длительность\n→ менее занятый backend\n\nHealth checks + readiness\nБез sticky sessions')
card(s,4.7,1.85,3.9,3.95,'02  Go + gRPC','Headless DNS + round-robin\nДедлайны и bounded pools\n\nPython — обучение / ETA\nБез mesh на каждом pod')
card(s,8.8,1.85,3.9,3.95,'03  Kubernetes','Docker/OCI → containerd\nТри зоны и drain pod\n\nHPA не заменяет резерв\nОбщий лимит DB-пула')
band(s,'Проверка реализации: unit/race → integration → k6 → отказ зоны; throughput пока не измерен.')
add_notes(s,DATA['slides'][3])

# 05 — Storage
s=base(DATA['slides'][4]['title'],5)
rows=[('PostgreSQL','0,368 TB /365 дней','Заказ, платёж, ограничения и транзакции'),
      ('Redis','2,81 GB /TTL','Кэш, корзина, live GPS; допустима потеря копии'),
      ('Kafka','31,32 GB /3 дня','Несколько consumers и воспроизведение потока'),
      ('ClickHouse','357,24 GB до сжатия','История и аналитика отдельно от OLTP'),
      ('S3','2,29 TB сейчас','Медиа, версии, модели, PG/CH-бэкапы и WAL')]
table(s,['Система','Полезные данные','Задача и компромисс'],rows,[2.05,3.35,6.7],y=1.9,row_h=.72,fs=17)
text(s,.65,6.12,11.9,.5,'Реплики, индексы, рост ×2 и 30% свободного места считаются отдельно от полезных данных.',16,'muted')
add_notes(s,DATA['slides'][4])

# 06 — Transactions and payment
s=base(DATA['slides'][5]['title'],6)
steps=[('Клиент','Ключ запроса'),('Orders + PG','Заказ + outbox'),('Relay / Kafka','Возможен дубль'),('Payments','operation_id'),('PSP','query / callback')]
for i,(a,b) in enumerate(steps):
    x=.6+i*2.47;node(s,x,2.05,2.2,1.35,a,b,'pale' if i==1 else 'white','teal' if i==1 else 'navy')
    if i<4:line(s,x+2.2,2.73,x+2.47,2.73)
text(s,3.04,3.55,5.25,.4,'202 после commit ≠ успешная оплата',19,'teal',True)
card(s,.6,4.35,3.9,1.67,'Доставка: at-least-once','Outbox → inbox / event_id',size=19)
card(s,4.7,4.35,3.9,1.67,'Эффект: идемпотентный','UNIQUE + ключ операции у PSP',size=19)
card(s,8.8,4.35,3.9,1.67,'Timeout: результат UNKNOWN','Сверка → void / refund по состоянию',accent='orange',size=18)
text(s,.65,6.35,11.7,.3,'Локальная ACID-транзакция + saga: глобальной exactly-once между PG, Kafka и PSP нет.',16,'muted')
add_notes(s,DATA['slides'][5])

# 07 — Processing / ML
s=base(DATA['slides'][6]['title'],7)
steps=[('Kafka','GPS / события'),('Redis + CH','Признаки / история'),('Job → S3','Обучение / версия'),('ONNX CPU','Прогноз ETA')]
for i,(a,b) in enumerate(steps):
    x=.6+i*3.08;node(s,x,2.0,2.8,1.35,a,b,'white','teal')
    if i<3:line(s,x+2.8,2.67,x+3.08,2.67)
card(s,.6,3.87,3.9,2.12,'Онлайн','3 ×(2 vCPU /2 GiB)\nHTTP-бюджет 80 ms',size=22)
card(s,4.7,3.87,3.9,2.12,'Обучение','Job: 8 vCPU /16 GiB\nЦель MAE ≤5 min, не замер',size=22)
card(s,8.8,3.87,3.9,2.12,'Деградация','Нет модели /признаков\n→ исторический baseline',accent='orange',size=22)
band(s,'Простые stream workers вместо Flink; временной test split и last-known-good для модели.')
add_notes(s,DATA['slides'][6])

# 08 — Reliability
s=base(DATA['slides'][7]['title'],8)
for x,title,body,col in [(.6,'Зона A','Primary','teal'),(2.87,'Зона B','Sync standby','teal'),(5.14,'Зона C','Standby','muted')]:
    shape(s,x,2.05,2.05,2.2,'white',radius=True);text(s,x+.15,2.3,1.75,.4,title,22,col,True,PP_ALIGN.CENTER);text(s,x+.1,3.15,1.85,.7,body,18,'navy',align=PP_ALIGN.CENTER)
line(s,2.65,3.38,2.87,3.38,'teal',False);line(s,4.92,3.38,5.14,3.38,'muted',False)
text(s,.68,4.5,6.4,.55,'ACK = flush WAL на primary +одной sync-копии',17,'teal',True)
shape(s,7.6,1.85,5.1,3.2,'pale',radius=True)
text(s,7.85,2.08,4.6,.55,'Цели критического пути',22,'teal',True)
text(s,7.85,2.88,4.5,1.83,'SLO принятия заказа 99,9%\np95 оформления ≤400 ms\nPG failover ≤60 s\nМетрики: ошибки, latency, lag, WAL age',20,'navy')
shape(s,.6,5.56,12.1,.98,'navy',radius=True)
text(s,.82,5.77,11.7,.55,'Отказ зоны: RPO =0  |  Потеря региона: RPO ≤5 min, RTO ≤6 h',23,'white',True)
add_notes(s,DATA['slides'][7])

# 09 — Capacity
s=base(DATA['slides'][8]['title'],9)
rows=[('Хранилища + мониторинг','25','154','580'),('Пул приложений','9','144','576'),('Control plane','3','6','24'),('Всего','37','304','1180')]
table(s,['Инвентарь','VM','vCPU','GiB'],rows,[3.5,.75,1.0,1.1],y=2.0,row_h=.72,fs=16)
shape(s,7.7,1.9,5.0,3.92,'white',radius=True)
text(s,7.95,2.12,4.5,.55,'Резерв после потери зоны',23,'teal',True)
text(s,7.95,3.0,4.45,2.35,'9 ×16 =144 vCPU приложений\n− одна зона →96 vCPU\n− 25% системного резерва →72\nПлановые requests →72 vCPU',20,'navy')
text(s,.65,5.65,6.6,.45,'Локальные диски: 20,54 TB; S3/CDN/L4 отдельно.',16,'muted')
band(s,'37 VM — дорогой HA-baseline. Для роста ×2: до 15 worker VM после нагрузочной проверки.')
add_notes(s,DATA['slides'][8])

# 10 — Conclusion
s=base(DATA['slides'][9]['title'],10)
rows=[('Нет Redis','Stale GPS / bounded fallback','Заказ и платёж остаются в PG'),('PSP не ответил','UNKNOWN → сверка','Не создаём новое списание'),('Потерян регион','Остановка записи → DR','Сначала WAL +PSP, затем трафик')]
table(s,['Отказ','Деградация','Сохраняем гарантию'],rows,[2.25,4.35,5.5],y=1.95,row_h=.74,fs=17)
text(s,.65,4.95,11.9,.62,'Проверить далее: k6 с холодным кэшем · отказ зоны · restore · контракт PSP',19,'navy',True)
text(s,.65,5.81,11.8,.45,'Сохранность заказа определяет критический путь.',23,'teal',True)
text(s,.65,6.44,11.8,.3,'github.com/wVks/R_V_syst  ·  расчёты, схема и история всех этапов',16,'muted',link='https://github.com/wVks/R_V_syst')
add_notes(s,DATA['slides'][9])

# Backups are hidden in the editable presentation.
s=base('Расчётный масштаб и границы чисел',11,backup=True)
card(s,.6,1.9,5.9,1.85,'Аудитория','20 млн ×0,75 ×0,80 ×0,10 =1,2 млн\nКоэффициенты — допущения проекта',size=22)
card(s,6.7,1.9,6.0,1.85,'GPS','20 000 ×6 h ×360 =43,2 млн/сутки\nВсе одновременно: 20 000 /10 s =2000 RPS',size=22)
card(s,.6,4.02,5.9,1.85,'API и медиа','API: 2991,67 peak RPS; выход ~133 Mbit/s\nCDN: 2,16 TB/сутки; пик 1,2 Gbit/s',size=22)
card(s,6.7,4.02,6.0,1.85,'PostgreSQL','0,367596 TB ×2 overhead ×3 копии\n×2 рост /0,70 =6,30 TB +WAL',size=22)
band(s,'Десятичные GB/TB для дисков; GiB для RAM. Полезные данные, реплики и backup не смешиваются.')
s.notes_slide.notes_text_frame.text='Резерв для вопросов о формулах. Не включать в основной регламент. Коэффициенты аудитории, сжатия и overhead требуют проверки.'

s=base('Альтернативы зависят от бюджета и требований',12,backup=True)
rows=[('Модульный монолит','Часть бизнес-API','Проще поставка; больше общий blast radius'),('PostgreSQL для всего','Сократить стек на старте','GPS/сканы конкурируют с OLTP и WAL'),('RabbitMQ / NATS','Очереди /другая модель потока','Сравнить replay, порядок и эксплуатацию'),('Managed-сервисы','Уменьшить число своих VM','Сравнить стоимость, SLA, ограничения'),('Без собственного ML','Базовый ETA','Меньше ресурсов; ограниченная точность')]
table(s,['Альтернатива','Что меняется','Компромисс'],rows,[3.0,3.25,5.85],row_h=.74,fs=17)
text(s,.65,6.32,11.85,.35,'Упрощение начинается с требований; денежные инварианты сохраняются.',19,'teal',True)
s.notes_slide.notes_text_frame.text='Признать стоимость и сложность baseline. Не обещать прежнюю HA после сокращения числа зон/реплик. Уменьшение собственного инвентаря managed-сервисами не означает бесплатную инфраструктуру.'

s=base('Что подтверждено и какие испытания нужны',13,backup=True)
rows=[('Проверено','Модель нагрузки и объёмов, таблицы, схема, файлы и CI'),('Только цели','SLO/latency, throughput, качество ETA, время restore'),('Первый риск','PSP idempotency/query, потерянный ответ, повтор callback'),('Далее','Arrival-rate ×1/×2/×4, холодный кэш, отказ primary/зоны'),('Восстановление','PITR из DR, проверка инвариантов, rate-limited replay')]
table(s,['Статус','Содержание'],rows,[2.6,9.5],row_h=.77,fs=19)
text(s,.65,6.4,11.85,.35,'Доступность и производительность подтверждаются испытаниями системы.',19,'teal',True)
s.notes_slide.notes_text_frame.text='Технические проверки артефактов выполнены. Работающий backend, production-бенчмарк и аварийные учения в этом архитектурном задании не выполнялись.'

s=base('Источники и полный отчёт',14,backup=True)
refs=[('Яндекс Еда —масштаб аудитории','>20 млн MAU; страны и период на странице не раскрыты','https://yandex.ru/jobs/services/eda'),('Яндекс Еда —10.03.2025','Более 1 млн заказов за 8 марта 2025 в России','https://ir.yandex.ru/press-releases?id=01-10-03-2025&year=2025'),('DoorDash —итоги 2025, 18.02.2026','>56 млн MAU группы; не оценка российского рынка','https://ir.doordash.com/news/news-details/2026/DoorDash-Releases-Fourth-Quarter-and-Full-Year-2025-Financial-Results/default.aspx'),('README —полные расчёты и технические источники','github.com/wVks/R_V_syst','https://github.com/wVks/R_V_syst')]
for i,(title,body,url) in enumerate(refs):
    y=1.9+i*1.05;shape(s,.6,y,12.1,.88,'white',radius=True)
    text(s,.8,y+.12,11.65,.35,title,20,'teal',True,link=url)
    text(s,.8,y+.52,11.65,.26,body,15,'muted')
text(s,.65,6.3,11.8,.4,'Рыночные данные приведены по отчёту, проверенному 23.11.2026. Собственные метрики — допущения.',14,'muted')
s.notes_slide.notes_text_frame.text='Ссылки кликабельны. Полная библиография находится в README.'


def clock(seconds):
    return f'{seconds//60}:{seconds%60:02d}'


def speech_document():
    words=sum(len(re.findall(r'[\w]+(?:[−-][\w]+)*',s['speech'])) for s in DATA['slides'])
    lines=['# Выступление: Рядом —агрегатор доставки','',
           'Основная часть: 10 слайдов, план **8:55**, запас до 10 минут **1:05**. '
           f'Объём текста: {words} слов по счётчику. Время плановое: личная репетиция с секундомером обязательна.',
           '', '| Слайд | Начало | Конец | Бюджет |', '|---|---|---|---|']
    t=0
    for i,s in enumerate(DATA['slides'],1):
        lines.append(f"| {i}. {s['title']} | {clock(t)} | {clock(t+s['seconds'])} | {s['seconds']} s |")
        t+=s['seconds']
    t=0
    for i,s in enumerate(DATA['slides'],1):
        lines.extend(['',f"## {i}. {s['title']}",'',
                      f"Окно {clock(t)}–{clock(t+s['seconds'])}; {s['seconds']} секунд.",'',s['speech']])
        t+=s['seconds']
    lines+=['','## Резервные слайды','',
            '11 —формулы; 12 —альтернативы; 13 —план проверок; 14 —источники. '
            'Открывать только по вопросу, не читать после заключения.','']
    (OUT/'speech.md').write_text('\n'.join(lines))
    (OUT/'timing.json').write_text(json.dumps({'main_slides':10,'backup_slides':4,'seconds':t,
        'words':words,'reserve_seconds':600-t,'checkpoints_seconds':[140,330,435,535]},ensure_ascii=False,indent=2)+'\n')


def plain(value):
    return re.sub(r'\[([^]]+)\]\([^)]+\)',r'\1',value).replace('**','').replace('`','')


def guide():
    d=Document();sec=d.sections[0]
    sec.top_margin=sec.bottom_margin=DInches(.7)
    sec.left_margin=sec.right_margin=DInches(.78)
    normal=d.styles['Normal'];normal.font.name=FONT;normal.font.size=DPt(11)
    normal.paragraph_format.space_after=DPt(7)
    normal.paragraph_format.line_spacing=1.1
    for sty in ['Title','Heading 1','Heading 2','Heading 3']:
        d.styles[sty].font.name=FONT;d.styles[sty].font.color.rgb=DColor.from_string(C['navy'])
    d.add_heading('Рядом',0);d.add_paragraph('Материалы к защите архитектурного проекта',style='Subtitle')
    d.add_paragraph(f"{DATA['author']} · 29 ноября 2026")
    d.add_paragraph('Основной рассказ —10 слайдов, 8:55. Резерв —4 слайда для вопросов.\n'
                    'Документ содержит текст выступления, вопросы с ответами и план личной репетиции.')
    d.add_paragraph('Полный архитектурный отчёт: https://github.com/wVks/R_V_syst')
    d.add_page_break()
    for filename in ['speech.md','questions.md','rehearsal.md']:
        if filename!='speech.md':d.add_page_break()
        lines=(OUT/filename).read_text().splitlines();i=0
        while i<len(lines):
            raw=lines[i];i+=1
            if not raw.strip():continue
            if raw.startswith('|'):
                table_lines=[raw]
                while i<len(lines) and lines[i].startswith('|'):
                    table_lines.append(lines[i]);i+=1
                parsed=[[plain(c.strip()) for c in r.strip('|').split('|')] for r in table_lines
                        if not re.match(r'^\|[\s:|-]+\|$',r)]
                tb=d.add_table(rows=0, cols=len(parsed[0]));tb.style='Light Shading Accent 1'
                tb.autofit=False
                widths=[4.3,.8,.8,.8] if len(parsed[0])==4 else [6.7/len(parsed[0])]*len(parsed[0])
                for col,w in zip(tb.columns,widths):col.width=DInches(w)
                for row in parsed:
                    cells=tb.add_row().cells
                    for cell,val,w in zip(cells,row,widths):
                        cell.width=DInches(w);cell.text=val
                        for para in cell.paragraphs:
                            for run in para.runs:run.font.size=DPt(10)
                    trpr=tb.rows[-1]._tr.get_or_add_trPr();trpr.append(DElement('w:cantSplit'))
                continue
            if raw.startswith('#'):
                n=len(raw)-len(raw.lstrip('#'))
                d.add_heading(plain(raw[n:].strip()),level=min(n,3));continue
            if raw.startswith('- '):d.add_paragraph(plain(raw[2:]),style='List Bullet');continue
            if re.match(r'^\d+\. ',raw):
                d.add_paragraph(plain(re.sub(r'^\d+\. ','',raw)),style='List Number');continue
            d.add_paragraph(plain(raw))
    footer=sec.footer.paragraphs[0]
    footer.text='Рядом · Подготовка к защите  |  '
    fld=DElement('w:fldSimple');fld.set(qn('w:instr'),'PAGE');footer._p.append(fld)
    d.core_properties.title='Рядом —материалы к защите';d.core_properties.author=DATA['author']
    d.save(OUT/'defense-guide.docx')


def main():
    ap=argparse.ArgumentParser();ap.add_argument('--render-copy',type=Path);args=ap.parse_args()
    assert len(DATA['slides'])==10 and sum(s['seconds'] for s in DATA['slides'])==535
    # Visible copy for deterministic PDF export. The public PPTX hides appendix slides.
    if args.render_copy:
        args.render_copy.parent.mkdir(parents=True,exist_ok=True)
        prs.save(args.render_copy)
    for s in list(prs.slides)[10:]:s._element.set('show','0')
    prs.save(OUT/'presentation.pptx')
    speech_document();guide()
    print('Built presentation.pptx (10 +4 hidden slides), speech.md, timing.json, defense-guide.docx')


if __name__=='__main__':main()
