from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

P=Presentation(); P.slide_width=Inches(13.333); P.slide_height=Inches(7.5); L=P.slide_layouts[6]
C={'d':'103F2F','g':'146C43','g2':'238653','br':'39A96B','m':'DDF4E7','bg':'F4FAF6','w':'FFFFFF','t':'173629','mut':'526B5D','ln':'CFE3D6','soft':'E9F5ED','red':'A83232','rp':'FCECEC','gold':'A66A17'}
U={'site':'https://lizabolgova360.github.io/ii-1132/','repo':'https://github.com/lizabolgova360/ii-1132','sheets':'https://docs.google.com/spreadsheets/d/1fqRiBTDEoTPTkrZwT5MNUHc5jZwsnpDke3CmWiGSrHs/edit?usp=sharing','apps':'https://script.google.com/macros/s/AKfycbwN8Mv8tP2uxzl-3aaJjgRQu8yEWpmOem-oFec6UVApdp5U-G9oMzQ_i2g2FwhhuEVY/exec','scad':'https://scad-office.com/','lira':'https://lira.land/','excel':'https://support.microsoft.com/ru-ru/excel','sp':'https://protect.gost.ru/sp/details/001d1dd0-4290-46e4-a9d8-51d82530e67b','sptext':'https://base.garant.ru/57423673/'}
def col(v): return RGBColor.from_string(v)
def box(s,x,y,w,h,fill,line=None,round=True):
 sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if round else MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)); sh.fill.solid(); sh.fill.fore_color.rgb=col(fill)
 if line: sh.line.color.rgb=col(line); sh.line.width=Pt(1)
 else: sh.line.fill.background()
 if round:
  try: sh.adjustments[0]=0.12
  except: pass
 return sh
def tx(s,v,x,y,w,h,z=16,c=None,b=False,a=PP_ALIGN.LEFT,url=None,top=False):
 sh=s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); f=sh.text_frame; f.clear(); f.word_wrap=True; f.margin_left=Inches(.04); f.margin_right=Inches(.04); f.margin_top=Inches(.02); f.margin_bottom=Inches(.02); f.vertical_anchor=MSO_ANCHOR.TOP if top else MSO_ANCHOR.MIDDLE
 p=f.paragraphs[0]; p.alignment=a; p.space_before=Pt(0); p.space_after=Pt(0); r=p.add_run(); r.text=v; r.font.name='Aptos'; r.font.size=Pt(z); r.font.bold=b; r.font.color.rgb=col(c or C['t'])
 if url: r.hyperlink.address=url
 return sh
def btn(s,label,x,y,w,url,fill=None,z=13):
 box(s,x,y,w,.54,fill or C['g']); tx(s,label,x+.08,y+.02,w-.16,.49,z,C['w'],True,PP_ALIGN.CENTER,url)

def slide(section,n,title):
 s=P.slides.add_slide(L); s.background.fill.solid(); s.background.fill.fore_color.rgb=col(C['bg']); box(s,0,0,13.333,.12,C['g'],round=False); tx(s,section.upper(),.55,.25,9,.28,10,C['g'],True); tx(s,f'{n:02d} / 08',11.8,.24,.95,.28,10,C['mut'],True,PP_ALIGN.RIGHT); tx(s,title,.55,.65,12.2,.88,27,C['d'],True); box(s,.55,7.15,12.2,.012,C['ln'],round=False); tx(s,'ГИДРОКОНТРОЛЬ  •  БОЛГОВА ЕЛИЗАВЕТА  •  ВАРИАНТ 05',.58,7.18,8.5,.18,8,C['mut']); return s
def card(s,x,y,w,h,head,body,accent=None,bs=15,hs=18):
 box(s,x,y,w,h,C['w'],C['ln']);
 if accent: box(s,x,y,.09,h,accent,round=False)
 tx(s,head,x+.22,y+.12,w-.42,.4,hs,C['d'],True); tx(s,body,x+.22,y+.58,w-.42,h-.68,bs,C['mut'],top=True)
# 1 cover
s=P.slides.add_slide(L); s.background.fill.solid(); s.background.fill.fore_color.rgb=col(C['d']); box(s,0,0,.2,7.5,C['br'],round=False); box(s,.8,.65,3,.36,'245C43'); tx(s,'ИНЖЕНЕРНЫЙ ВЕБ-ИНСТРУМЕНТ',.9,.68,2.8,.3,10,C['m'],True,PP_ALIGN.CENTER); tx(s,'ГИДРОКОНТРОЛЬ',.8,1.35,7.4,.75,39,C['w'],True); tx(s,'Скорость потока\nи укрепление русла',.8,2.2,6.8,1.5,31,C['m'],True,top=True); tx(s,'Вариант 05  •  Болгова Елизавета  •  группа 1132',.83,4.0,6.7,.45,17,C['w']); tx(s,'Основы применения ИИ и нейронных сетей',.83,4.48,6.3,.35,13,'B8D9C5'); box(s,8.1,1.28,4.25,4.7,'164B38'); tx(s,'ЖИВОЕ ПОПЕРЕЧНОЕ СЕЧЕНИЕ',8.4,1.65,3.65,.35,11,C['m'],True,PP_ALIGN.CENTER); from pptx.enum.shapes import MSO_SHAPE
fb=s.shapes.build_freeform(Inches(8.7),Inches(3),scale=1.0); fb.add_line_segments([(Inches(11.75),Inches(3)),(Inches(11.15),Inches(4.95)),(Inches(9.3),Inches(4.95)),(Inches(8.7),Inches(3))],close=True); sh=fb.convert_to_shape(); sh.fill.solid(); sh.fill.fore_color.rgb=col('4EBB83'); sh.line.color.rgb=col('B5F1CF'); sh.line.width=Pt(2); tx(s,'B — верх',9.6,2.6,1.2,.28,10,C['m'],False,PP_ALIGN.CENTER); tx(s,'b — дно',9.65,5.08,1.1,.28,10,C['m'],False,PP_ALIGN.CENTER); btn(s,'ОТКРЫТЬ САЙТ',.83,5.62,1.9,U['site'],C['br'],11); btn(s,'ОТКРЫТЬ GITHUB',2.9,5.62,2.15,U['repo'],'245C43',11)
# 2 problem
s=slide('01 · АКТУАЛЬНОСТЬ',2,'Почему скорость потока важно проверять до укрепления русла'); box(s,.6,1.78,12.1,1.15,C['d']); tx(s,'Избыточная скорость может усилить размыв грунта',.9,1.9,11.5,.9,24,C['w'],True,PP_ALIGN.CENTER); card(s,.6,3.2,3.82,2.78,'Задача инженера','Найти среднюю скорость Vср и сравнить её с допускаемой Vдоп для принятого грунта.',C['g2'],17,19); card(s,4.75,3.2,3.82,2.78,'Типичная ошибка','Принять площадь зеркала воды или площадь плана вместо площади живого поперечного сечения.',C['gold'],17,19); card(s,8.9,3.2,3.82,2.78,'Почему это важно','Неверная площадь даёт неверную скорость — и может привести к ошибочному выводу об укреплении.',C['red'],17,19); box(s,3.4,6.28,6.5,.46,C['m']); tx(s,'ЦЕЛЬ: БЫСТРЫЙ РАСЧЁТ + ЗАЩИТА ОТ ОШИБКИ',3.55,6.32,6.2,.36,12,C['d'],True,PP_ALIGN.CENTER)
# 3 market
s=slide('02 · АНАЛИЗ РЫНКА',3,'Аналоги существуют — наш инструмент закрывает узкую задачу')
items=[('SCAD Office','Профессиональный комплекс для расчёта конструкций. Широкий функционал может быть избыточен для одной проверки скорости.',U['scad']),('ЛИРА-ФЕМ / ЛИРА-САПР','Комплекс для расчёта строительных конструкций. Для узкой проверки русла нужна отдельная постановка задачи.',U['lira']),('Microsoft Excel','Удобен для формул, таблиц и графиков. Проверки ввода и инженерное заключение пользователь настраивает сам.',U['excel']),('ГидроКонтроль','Учебная веб-страница: ввод параметров, автоматический расчёт, валидация и отправка результата в Google Sheets.',U['site'])]
for (h,b,u),(x,y) in zip(items,[(.6,1.8),(6.75,1.8),(.6,3.95),(6.75,3.95)]):
 box(s,x,y,5.95,1.82,C['w'],C['ln']); tx(s,h,x+.22,y+.14,5.5,.4,19,C['d'],True,url=u); tx(s,b,x+.22,y+.6,5.5,.9,14,C['mut'],top=True); tx(s,'ОТКРЫТЬ САЙТ ↗',x+.22,y+1.53,2.3,.2,9,C['g'],True,url=u)
box(s,.6,6.12,12.1,.58,C['m']); tx(s,'ПРЕИМУЩЕСТВО: не заменяет SCAD и ЛИРА — делает одну проверку простой и понятной.',.82,6.18,11.6,.45,14,C['d'],True,PP_ALIGN.CENTER)
# 4 theory
s=slide('03 · ТЕОРИЯ',4,'СП задаёт критерий; геометрия и расход дают среднюю скорость'); box(s,.6,1.75,12.1,.93,C['d']); tx(s,'СП 35.13330.2011 «Мосты и трубы» · п. 5.27',.9,1.85,11.5,.38,20,C['w'],True,PP_ALIGN.CENTER,url=U['sp']); tx(s,'Среднюю скорость сравнивают с допускаемой для грунта русла.',1,2.27,11.3,.25,12,C['m'],False,PP_ALIGN.CENTER)
for i,(h,f) in enumerate([('1. Площадь сечения','Aжив = h × (B + b) / 2'),('2. Средняя скорость','Vср = Q / Aжив'),('3. Проверка','Vср ≤ Vдоп')]):
 x=.6+i*4.12; box(s,x,2.95,3.8,1.2,C['w'],C['ln']); tx(s,h,x+.15,3.06,3.5,.34,15,C['g'],True,PP_ALIGN.CENTER); tx(s,f,x+.12,3.48,3.55,.5,19,C['d'],True,PP_ALIGN.CENTER)
card(s,.6,4.35,5.75,1.45,'Физический смысл','Q — расход, м³/с; Aжив — площадь сечения поперёк потока, м²; Vср — средняя скорость, м/с.',C['g2'],14,16); box(s,6.65,4.35,6.05,1.45,C['soft'],C['ln']); tx(s,'КОНТРОЛЬНЫЙ ПРИМЕР · УЧЕБНЫЕ ДАННЫЕ',6.9,4.46,5.55,.28,11,C['g'],True,PP_ALIGN.CENTER); tx(s,'Aжив = 2 × (5 + 3) / 2 = 8 м²',6.9,4.82,5.55,.34,17,C['d'],True,PP_ALIGN.CENTER); tx(s,'Vср = 4,8 / 8 = 0,6 м/с',6.9,5.2,5.55,.34,17,C['d'],True,PP_ALIGN.CENTER); tx(s,'0,8 м/с в тесте — условное число, не универсальный норматив.',.8,5.94,11.7,.34,12,C['gold'],True,PP_ALIGN.CENTER); btn(s,'РЕЕСТР РОССТАНДАРТА',.95,6.45,2.2,U['sp'],C['g'],9); btn(s,'ТЕКСТ ПУНКТА 5.27',3.3,6.45,2.15,U['sptext'],C['g'],9)
# 5 architecture
s=slide('04 · АРХИТЕКТУРА',5,'Как устроен инструмент и где работал ИИ')
for i,(num,h,b) in enumerate([('1','ВХОД','Q · B · b · h\nVдоп + источник'),('2','РАСЧЁТ','Aжив = h(B+b)/2\nVср = Q/Aжив'),('3','ПРОВЕРКА','Пусто · 0 · минус\nтекст · B ≥ b'),('4','ВЫВОД','Числа + зелёное\nили красное решение'),('5','ОБЛАКО','Apps Script →\nGoogle Sheets')]):
 x=.55+i*2.52; box(s,x,1.88,2.25,1.7,C['w'],C['ln']); box(s,x+.82,2.04,.6,.34,C['m']); tx(s,num,x+.84,2.05,.56,.3,12,C['d'],True,PP_ALIGN.CENTER); tx(s,h,x+.12,2.5,2,.34,14,C['g'],True,PP_ALIGN.CENTER); tx(s,b,x+.12,2.92,2,.52,11,C['mut'],False,PP_ALIGN.CENTER)
card(s,.6,3.9,5.95,2.15,'Роль ИИ','Помог подготовить HTML, CSS и JavaScript, а также обработку результата. Код и тестовые значения нужно проверять.',C['g2'],16,20); card(s,6.8,3.9,5.9,2.15,'Роль автора','Выбрала задачу, сформулировала граничную ловушку и проверила расчёт вручную. Источник Vдоп нужно подтверждать.',C['gold'],16,20); box(s,1.05,6.35,11.25,.48,C['m']); tx(s,'HTML + CSS + JavaScript  •  GitHub Pages  •  Apps Script  •  Google Sheets',1.25,6.4,10.85,.35,13,C['d'],True,PP_ALIGN.CENTER)
# 6 trap
s=slide('05 · ЗАЩИТА ОТ ОШИБОК',6,'Граничная ловушка: площадь зеркала воды не равна живому сечению'); box(s,.6,1.8,5.85,4.85,C['w'],C['ln']); tx(s,'ПРОВЕРКА ГЕОМЕТРИИ РУСЛА',.9,1.98,5.25,.35,16,C['d'],True,PP_ALIGN.CENTER); fb=s.shapes.build_freeform(Inches(1.55),Inches(3.05),scale=1); fb.add_line_segments([(Inches(5.5),Inches(3.05)),(Inches(4.6),Inches(5.2)),(Inches(2.45),Inches(5.2)),(Inches(1.55),Inches(3.05))],close=True); sh=fb.convert_to_shape(); sh.fill.solid(); sh.fill.fore_color.rgb=col('B9EBD0'); sh.line.color.rgb=col(C['g']); sh.line.width=Pt(2); tx(s,'ШИРИНА ПО УРЕЗУ B',1,2.65,2.6,.25,10,C['mut'],True,PP_ALIGN.CENTER); tx(s,'ШИРИНА ДНА b',2.45,5.32,2,.25,10,C['mut'],True,PP_ALIGN.CENTER); box(s,.98,5.75,5.1,.7,C['rp']); tx(s,'ОШИБКА: B НЕ МОЖЕТ БЫТЬ МЕНЬШЕ b',1.12,5.8,4.82,.26,12,C['red'],True,PP_ALIGN.CENTER); tx(s,'Расчёт остановлен. Исправьте ширину русла.',1.12,6.1,4.82,.22,10,C['red'],False,PP_ALIGN.CENTER); card(s,6.8,1.8,5.9,1.25,'Что перепутать нельзя','Площадь зеркала воды (вид сверху) — не площадь живого поперечного сечения.',C['gold'],14,16); card(s,6.8,3.25,5.9,1.25,'Как защищает сайт','Нет поля для площади «на глаз»: Aжив рассчитывается из геометрии русла.',C['g2'],14,16); card(s,6.8,4.7,5.9,1.25,'Ещё 5 негативных тестов','Пусто • ноль • отрицательное число • буквы • слишком большое число.',C['red'],14,16); box(s,7.4,6.2,4.75,.4,C['rp']); tx(s,'ТЕСТ: B = 2 м, b = 3 м',7.5,6.23,4.55,.32,10,C['red'],True,PP_ALIGN.CENTER)
# 7 clickable links
s=slide('06 · ИТОГ И ССЫЛКИ',7,'Открой сайт, репозиторий и облачную таблицу прямо со слайда'); box(s,.6,1.8,4.45,4.85,C['d']); tx(s,'РЕЗУЛЬТАТ КОНТРОЛЬНОГО ПРИМЕРА',.95,2.12,3.75,.45,12,C['m'],True,PP_ALIGN.CENTER); tx(s,'0,600',.95,2.8,3.75,1.15,42,C['w'],True,PP_ALIGN.CENTER); tx(s,'м/с',.95,3.83,3.75,.38,18,C['m'],False,PP_ALIGN.CENTER); tx(s,'Vср = 0,6 м/с  •  Vдоп = 0,8 м/с*',.9,4.5,3.85,.45,14,C['w'],True,PP_ALIGN.CENTER); box(s,1.35,5.1,2.9,.42,C['m']); tx(s,'УСЛОВИЕ ВЫПОЛНЕНО',1.43,5.13,2.74,.34,11,C['d'],True,PP_ALIGN.CENTER); tx(s,'* 0,8 м/с — условное тестовое значение, не норматив для всех грунтов.',.95,5.7,3.75,.55,10,'CDE8D7',False,PP_ALIGN.CENTER); tx(s,'Проверь реальную строку в таблице после отправки.',.95,6.3,3.75,.24,9,C['m'],False,PP_ALIGN.CENTER); tx(s,'ИНТЕРАКТИВНЫЕ ССЫЛКИ',5.55,1.92,6.6,.42,18,C['d'],True); btn(s,'ОТКРЫТЬ РАБОЧИЙ САЙТ',5.55,2.52,6.6,U['site'],C['g'],15); btn(s,'ОТКРЫТЬ GITHUB-РЕПОЗИТОРИЙ',5.55,3.27,6.6,U['repo'],C['g2'],14); btn(s,'ОТКРЫТЬ GOOGLE SHEETS',5.55,4.02,6.6,U['sheets'],C['d'],14); btn(s,'ОТКРЫТЬ APPS SCRIPT',5.55,4.77,6.6,U['apps'],C['d'],14); box(s,5.55,5.65,6.6,.95,C['m']); tx(s,'Нажми «Сохранить в Google Sheets» на сайте и проверь новую строку. Здесь показан расчётный пример, а не подтверждение записи.',5.8,5.78,6.1,.68,12,C['d'],True,PP_ALIGN.CENTER)
# 8 development
s=slide('07 · РАЗВИТИЕ',8,'Что можно добавить в следующей версии')
for (h,b),(x,y),a in zip([('01 · База грунтов','Справочник Vдоп с указанием источника, условий применения и редакции нормы.'),('02 · Разные сечения','Поддержка прямоугольной, треугольной и произвольной формы по замерам.'),('03 · Отчёт PDF','Экспорт исходных данных, формул, результата и предупреждений в один файл.'),('04 · История и графики','Сравнение расчётов, фильтры по датам и график зависимости скорости от расхода.')],[(.6,1.9),(6.75,1.9),(.6,3.85),(6.75,3.85)],[C['g2'],C['gold'],C['g2'],C['gold']]): card(s,x,y,5.82,1.6,h,b,a,15,18)
box(s,.6,5.92,12.1,.75,C['d']); tx(s,'ГИДРОКОНТРОЛЬ — учебный помощник: прозрачный расчёт и контроль типовых ошибок. Спасибо за внимание!',.9,6.04,11.5,.5,16,C['w'],True,PP_ALIGN.CENTER); btn(s,'ВЕРНУТЬСЯ К САЙТУ',5.4,6.85,2.55,U['site'],C['g'],10)
P.save('PZ28_Bolgova_Engineering_Defense.pptx')
assert len(Presentation('PZ28_Bolgova_Engineering_Defense.pptx').slides)==8
print('PPTX ready: 8 slides')
