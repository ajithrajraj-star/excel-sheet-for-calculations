from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as L
wb=Workbook()
F=lambda **k: Font(name='Arial',size=k.pop('size',10),**k)
fill=lambda c: PatternFill('solid',fgColor=c)
NAVY,YEL,GREY,ORG='1F3A4D','FFF9DB','EDEFF1','F8CBAD'
s=Side(style='thin',color='C9CED3'); B=Border(left=s,right=s,top=s,bottom=s)
W=lambda h='left',v='center': Alignment(wrap_text=True,vertical=v,horizontal=h,indent=0 if h=='center' else 1)
def put(ws,ref,v,font=None,f=None,al=None,b=False):
    c=ws[ref]; c.value=v; c.font=font or F(); c.alignment=al or W()
    if f: c.fill=fill(f)
    if b: c.border=B
    return c
def head(ws,title,lines):
    ws.sheet_view.showGridLines=False
    put(ws,'A1',title,F(size=16,bold=True,color=NAVY),al=Alignment(vertical='center')); ws.row_dimensions[1].height=28
    for i,t in enumerate(lines): put(ws,f'A{2+i}',t,F(color='444444'),al=Alignment(vertical='center'))
def table(ws,r,cols,example,n,rows=()):
    for j,(h,w) in enumerate(cols,1):
        put(ws,f'{L(j)}{r}',h,F(bold=True,color='FFFFFF'),NAVY,W('center'),True); ws.column_dimensions[L(j)].width=w
        put(ws,f'{L(j)}{r+1}',example[j-1],F(italic=True,color='666666'),GREY,W(),True)
    ws.row_dimensions[r].height=44; ws.row_dimensions[r+1].height=58
    for i in range(n):
        ws.row_dimensions[r+2+i].height=30
        for j in range(1,len(cols)+1):
            v=rows[i][j-1] if i<len(rows) and j<=len(rows[i]) else None
            put(ws,f'{L(j)}{r+2+i}',v,None,YEL,W(),True)
def page(ws,title=None):
    ws.page_setup.orientation='landscape'; ws.page_setup.paperSize=9; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    if title: ws.print_title_rows=title

st=wb.active; st.title='Start here'
se=wb.create_sheet('Sensors'); ru=wb.create_sheet('Rules'); qu=wb.create_sheet('Questions'); li=wb.create_sheet('Lists')

# Lists
lists={'Measures':['Temperature','Humidity','Temperature + humidity','CO2','CO','NO2','Air quality (VOC)','Dust (PM2.5 / PM10)','Pressure','Differential pressure','Airflow / air speed','Water flow','Occupancy','Water leak','Refrigerant leak','Liquid level','On/off status'],
'Mounting':['Wall / room','Ceiling','Duct, single point','Duct, averaging','Pipe, immersion (in the water)','Pipe, strap-on','Outdoor','Inside equipment / panel','Floor'],
'Output':['0-10 V','2-10 V','4-20 mA','PT100','PT1000','NTC 10k','On/off contact','Pulse','Modbus','BACnet','Wireless'],
'Unit':['°C','°F','%RH','ppm','Pa','kPa','bar','m/s','m³/h','L/s','µg/m³','On/off']}
head(li,'Lists',['These are the choices in the drop-down menus. Nothing to fill in here.'])
names={}
for j,(k,v) in enumerate(lists.items(),1):
    c=L(j); li.column_dimensions[c].width=32
    put(li,f'{c}4',k,F(bold=True,color='FFFFFF'),NAVY,W('center'),True)
    for i in range(len(v)): put(li,f'{c}{5+i}',v[i],None,None,W(),True)
    names['L_'+k]=f"Lists!${c}$5:${c}${4+len(v)}"

# Sensors
NS=60; s0=7; s1=s0+NS-1
head(se,'Sensors: the ones you use',['One row per sensor. Columns marked * matter most; leave anything else blank if you do not have it handy.',
 'For a sensor that measures two things, put the second range in Notes. If a drop-down does not have your answer, just type it.'])
cols=[('Short name *\n(what your team calls it)',24),('Brand',16),('Model number *',18),('Measures *',20),('Mounting *',20),('Range from',10),('Range to',10),('Unit',10),('Accuracy',13),('Output signal *',15),('Power supply',14),('Where you normally use it *',32),('Where it should NOT be used',30),('Datasheet link',26),('Notes',30)]
table(se,5,cols,['EXAMPLE: Duct temp, standard','Brand name','ABC-123','Temperature','Duct, single point',-20,80,'°C','±0.5 °C','PT1000','None needed','Supply and return air ducts','Large ducts where the air is not well mixed','Paste web link','Made-up example, not a real product'],NS)
se.freeze_panes='B7'
names['SensorNames']=f"Sensors!$A${s0}:$A${s1}"

# Rules
start=[('Air handling unit (AHU)','Supply air duct','Temperature'),('Air handling unit (AHU)','Supply air duct','Pressure'),('Air handling unit (AHU)','Return air duct','Temperature'),('Air handling unit (AHU)','Return air duct','Humidity'),('Air handling unit (AHU)','Return air duct','CO2'),('Air handling unit (AHU)','Mixed air section','Temperature'),('Air handling unit (AHU)','Across the filter','Differential pressure'),('Air handling unit (AHU)','Across the fan (is it running?)','On/off status'),
('Outdoors','Outside air','Temperature + humidity'),('Fan coil unit (FCU)','Return air','Temperature'),('Fan coil unit (FCU)','Drain pan','Water leak'),('VAV box','Air inlet','Airflow / air speed'),
('Chilled water system','Supply pipe','Temperature'),('Chilled water system','Return pipe','Temperature'),('Chilled water system','Between supply and return pipes','Differential pressure'),('Chilled water system','Main pipe','Water flow'),
('Office','Room','Temperature'),('Meeting room','Room','CO2'),('Meeting room','Room','Occupancy'),('Server room','Room','Temperature + humidity'),('Server room','Under the floor','Water leak'),('Car park','Parking area','CO'),('Chiller plant room','Low level, near the chillers','Refrigerant leak')]
NR=60; r0=8; r1=r0+NR-1
head(ru,'Rules: which sensor goes where',['The first three columns are filled with common places to get you started. Please correct them, delete rows you never use, and add your own below.',
 'If the choice changes with the situation (big or small duct, humid area, budget), use one row per situation and say so in "Only when".',
 'The sensor drop-down shows the short names from your Sensors sheet. A cell turns orange if that name is not on the Sensors sheet.'])
cols=[('Equipment or space *',26),('Exact point *',28),('What to measure *',22),('Only when...\n(blank = always)',28),('Sensor to use *',26),('Second choice',24),('How many',14),('Where and how to place it',36),('Why this one / notes',36)]
table(ru,6,cols,['EXAMPLE: Air handling unit (AHU)','Supply air duct','Temperature','Duct is a normal size','Duct temp, standard','Your backup option','1 per AHU','After the fan, on a straight piece of duct','Made-up example to show the format'],NR,start)
ru.freeze_panes='C8'
ru.conditional_formatting.add(f'E{r0}:F{r1}',FormulaRule(formula=[f'AND(LEN(E{r0})>0,COUNTA(INDIRECT("Sensors!A{s0}:A{s1}"))>0,COUNTIF(INDIRECT("Sensors!A{s0}:A{s1}"),E{r0})=0)'],fill=PatternFill('solid',bgColor=ORG)))

def dv(ws,rng,n):
    d=DataValidation(type='list',formula1=names[n],allow_blank=True,showErrorMessage=False); ws.add_data_validation(d); d.add(rng)
for c,n in zip('DEHJ',['Measures','Mounting','Unit','Output']): dv(se,f'{c}{s0}:{c}{s1}','L_'+n)
dv(ru,f'C{r0}:C{r1}','L_Measures'); dv(ru,f'E{r0}:F{r1}','SensorNames')

# Questions
qs=['When you pick a sensor, what do you check first, second and third?','What mistakes do your employees make most often when choosing sensors?','Which brands do you prefer? Any you avoid?','What types of building do you design for?','Which codes, standards or client rules affect the choice?','Do price or stock affect the choice? How?','What do your employees draw in (AutoCAD, Revit, something else)?','Will they use the tool on a computer, a phone, or both?','What should the tool show: only the sensor name, or also the datasheet, quantity and drawing symbol?','If no sensor fits, what should the tool tell them to do?','Is it sensors only for now, or should it later cover fans and other equipment too?']
head(qu,'Questions about how you work',['Short answers are fine.'])
for c,w in zip('ABCD',[5,52,50,44]): qu.column_dimensions[c].width=w
for c,h in zip('ABC',['No.','Question','Your answer']): put(qu,f'{c}4',h,F(bold=True,color='FFFFFF'),NAVY,W('center'),True)
for i,q in enumerate(qs):
    r=5+i; qu.row_dimensions[r].height=40
    put(qu,f'A{r}',i+1,al=W('center'),b=True); put(qu,f'B{r}',q,b=True); put(qu,f'C{r}',None,f=YEL,b=True)
q1=4+len(qs); t=q1+2
put(qu,f'A{t}','Real choices from past projects',F(size=13,bold=True,color=NAVY),al=Alignment(vertical='center'))
put(qu,f'A{t+1}','Give a few, including a tricky one. We will use them to check that the tool gives the same answer you would.',F(color='444444'),al=Alignment(vertical='center'))
for c,h in zip('ABCD',['No.','The situation','Sensor you chose','Why']): put(qu,f'{c}{t+2}',h,F(bold=True,color='FFFFFF'),NAVY,W('center'),True)
ex=['','EXAMPLE: Meeting room for 12 people, needs fresh air control','Wall CO2 sensor','CO2 shows how full the room is']
for c,v in zip('ABCD',ex): put(qu,f'{c}{t+3}',v,F(italic=True,color='666666'),GREY,W(),True)
qu.row_dimensions[t+3].height=32
for i in range(5):
    r=t+4+i; qu.row_dimensions[r].height=40; put(qu,f'A{r}',i+1,al=W('center'),b=True)
    for c in 'BCD': put(qu,f'{c}{r}',None,f=YEL,b=True)

# Start
st.sheet_view.showGridLines=False
for c,w in zip('ABC',[20,78,22]): st.column_dimensions[c].width=w
put(st,'A1','HVAC sensor selection: information form',F(size=16,bold=True,color=NAVY),al=Alignment(vertical='center')); st.row_dimensions[1].height=30
st.merge_cells('A2:C2'); st.row_dimensions[2].height=48
put(st,'A2','We are building a simple tool that helps your employees pick the right sensor while they draw a design. To do that, it needs to know which sensors you use and how you choose between them. Please fill in the three sheets below.')
for c,h in zip('ABC',['Sheet','What to fill in','Filled so far']): put(st,f'{c}4',h,F(bold=True,color='FFFFFF'),NAVY,W('center'),True)
rows=[('1. Sensors','Every sensor you regularly use. If you already have a list or catalogue, send that instead. Skip this sheet and type the sensor names straight into Rules.',f'=COUNTA(Sensors!A{s0}:A{s1})&" added"'),
('2. Rules','Which sensor goes where. This is the most important sheet, because it is what only you know.',f'=COUNTA(Rules!E{r0}:E{r1})&" of "&COUNTA(Rules!A{r0}:A{r1})&" places"'),
('3. Questions','A few short questions about how you work, and some real past choices.',f'=COUNTA(Questions!C5:C{q1})&" of {len(qs)} answers"')]
for i,(a,b,c) in enumerate(rows):
    r=5+i; st.row_dimensions[r].height=36
    x=put(st,f'A{r}',a,F(bold=True,color='0563C1',underline='single'),b=True); x.hyperlink=f"#'{a[3:]}'!A1"; x.font=F(bold=True,color='0563C1',underline='single')
    put(st,f'B{r}',b,b=True); put(st,f'C{r}',c,al=W('center'),b=True)
put(st,'A9','Cell colours',F(size=12,bold=True,color=NAVY))
for i,(col,tx) in enumerate([(YEL,'Fill in here. Cells that already have text can be changed.'),(GREY,'Made-up example. Shows the format only, leave it as it is.'),(ORG,'Sensor name on the Rules sheet that is missing from the Sensors sheet. Check the spelling or add it.')]):
    r=10+i; put(st,f'A{r}',None,f=col,b=True); put(st,f'B{r}',tx); st.row_dimensions[r].height=30
put(st,'A14','Tips',F(size=12,bold=True,color=NAVY))
for i,tx in enumerate(['It does not have to be complete. A rough version with your 10 most common sensors is enough to start.','Write the rules the way you would explain them to a new employee.','Not sure about something? Leave it blank.']):
    st.merge_cells(f'A{15+i}:C{15+i}'); put(st,f'A{15+i}','•  '+tx); st.row_dimensions[15+i].height=20
page(st); page(se,'5:5'); page(ru,'6:6'); page(qu); page(li); li.sheet_state='hidden'
wb.save(Path(__file__).with_name('HVAC_Sensor_Selection_Form.xlsx'))
