# -*- coding: utf-8 -*-
"""ERP de Obras SIMPLES (.xlsm) - alimentacao por UMA aba central + cronograma/Gantt.
Abas: 0_LEIAME | 1_LANCAR (entrada diaria) | 1_CRONO (etapas do cronograma)
      2_CONFIG (cadastros c/ microdisciplinas reais) | 3_AUTO (calculos) | 4_GANTT | 4_PAINEL
Rodar: C:\\Users\\LUCAS\\AppData\\Local\\Python\\pythoncore-3.14-64\\python.exe build_erp_simples.py
"""
import zipfile, os, shutil
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.workbook.properties import CalcProperties

OUT=os.path.dirname(os.path.abspath(__file__))
XLSX=os.path.join(OUT,"_tmp_s.xlsx"); XLSM=os.path.join(OUT,"ERP_Obras_Simples.xlsm")

wb=Workbook(); wb.remove(wb.active)
wb.calculation=CalcProperties(fullCalcOnLoad=True)
HDR="1F3B57"; ACC="2F6DF6"; WHITE="FFFFFF"
thin=Side(style="thin",color="C9D3DC"); BORDER=Border(left=thin,right=thin,top=thin,bottom=thin)

def sheet(n,color=None,grid=False):
    ws=wb.create_sheet(n)
    if color: ws.sheet_properties.tabColor=color
    ws.sheet_view.showGridLines=grid
    return ws

def table(ws,name,col0,headers,rows,widths=None,hdr=HDR,style="TableStyleMedium2"):
    for j,h in enumerate(headers):
        c=ws.cell(row=1,column=col0+j,value=h)
        c.font=Font(bold=True,color=WHITE); c.fill=PatternFill("solid",fgColor=hdr)
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); c.border=BORDER
    for i,row in enumerate(rows):
        for j,v in enumerate(row):
            c=ws.cell(row=2+i,column=col0+j,value=v); c.border=BORDER
    n=max(len(rows),1)
    ref=f"{get_column_letter(col0)}1:{get_column_letter(col0+len(headers)-1)}{1+n}"
    t=Table(displayName=name,ref=ref)
    t.tableStyleInfo=TableStyleInfo(name=style,showRowStripes=True)
    ws.add_table(t)
    if widths:
        for j,w in enumerate(widths): ws.column_dimensions[get_column_letter(col0+j)].width=w
    return n

# ============ 0_LEIAME ============
ws=sheet("0_LEIAME","1F3B57")
ws.column_dimensions['B'].width=30; ws.column_dimensions['C'].width=100
ws.cell(row=2,column=2,value="ERP DE OBRAS - VERSAO SIMPLES").font=Font(bold=True,size=16,color=HDR)
ws.cell(row=3,column=2,value="Voce alimenta DUAS abas: 1_LANCAR (dia a dia) e 1_CRONO (cronograma). O resto e automatico.").font=Font(size=12,color="6B7A87")
rows=[
 ("1_LANCAR","Dia a dia. Cada linha = um lancamento. Tipos: Plano semanal | Medicao | Entrada estoque | Saida estoque | Diario.",False),
 ("1_CRONO","Cronograma: uma linha por etapa (Servico + Frente + Inicio/Fim previsto e real). Alimenta o GANTT.",False),
 ("2_CONFIG","Cadastros: microdisciplinas (com RUP e custo), materiais, consumo, equipes, frentes reais da obra.",False),
 ("3_AUTO","NAO MEXER. Compras automaticas, eficiencia, custos e curva S.",False),
 ("4_GANTT","Grafico de Gantt automatico (barras = previsto, verde = realizado). So olhar.",False),
 ("4_PAINEL","KPIs + graficos.",False),
 ("","",False),
 ("APP WEB","Abra ERP_Web/index.html > 'Carregar Excel' para dashboard + Gantt visuais.",True),
]
r=5
for a,b,bold in rows:
    ws.cell(row=r,column=2,value=a).font=Font(bold=True,color=HDR)
    ws.cell(row=r,column=3,value=b).font=Font(bold=bold)
    r+=1

# ============ 2_CONFIG ============
cfg=sheet("2_CONFIG","2E8B57")
servs=[
 ["Estacas","Fundação","m",0.05,90,"N"],
 ["Blocos de fundação","Fundação","m3",1.20,300,"N"],
 ["Baldrame","Fundação","m2",1.20,120,"N"],
 ["Supra - Formas","Estrutura","m2",1.60,180,"N"],
 ["Supra - Armação","Estrutura","kg",0.08,12,"N"],
 ["Supra - Concretagem","Estrutura","m3",0.55,600,"N"],
 ["Alvenaria","Alvenaria","m2",0.113,63,"S"],
 ["Encunhamento","Alvenaria","m",0.50,18,"S"],
 ["Chapisco interno","Reboco","m2",0.10,8,"S"],
 ["Reboco interno","Reboco","m2",0.53,36,"S"],
 ["Reboco externo","Reboco","m2",0.53,39,"S"],
 ["Reboco hall","Reboco","m2",0.53,39,"S"],
 ["Contrapiso","Contrapiso","m2",0.53,40,"S"],
 ["Nivelamento","Contrapiso","m2",0.15,12,"S"],
 ["Imperm. polimérica","Impermeabilização","m2",0.25,35,"S"],
 ["Manta asfáltica","Impermeabilização","m2",0.30,40,"S"],
 ["Proteção mecânica","Impermeabilização","m2",0.20,30,"S"],
 ["Revestimento cerâmico","Revestimento","m2",0.532,77,"S"],
 ["Piso cerâmico e rodapés","Pisos","m2",0.82,80,"S"],
 ["Piso porcelanato hall","Pisos","m2",0.70,92,"S"],
 ["Forro de gesso","Gesso","m2",0.40,54,"S"],
 ["Massa corrida","Pintura","m2",0.30,10,"S"],
 ["Selador","Pintura","m2",0.10,5,"S"],
 ["Acrílica parede 2x","Pintura","m2",0.40,14,"S"],
 ["Acrílica teto 2x","Pintura","m2",0.40,14,"S"],
 ["Pintura 3ª etapa","Pintura","m2",0.20,8,"S"],
 ["Textura interna","Pintura","m2",0.30,24,"S"],
 ["Chapisco fachada","Fachada","m2",0.52,12,"S"],
 ["Reboco fachada","Fachada","m2",0.83,45,"S"],
 ["Textura fachada","Fachada","m2",0.35,28,"S"],
 ["Pastilha fachada","Fachada","m2",1.10,95,"S"],
]
table(cfg,"tb_Servicos",1,["Servico","Disciplina","Un","RUP_Hh","CustoUnit","NoEscopo"],servs,
 widths=[24,16,7,9,11,10])
mats=[["Bloco cerâmico","un",500],["Argamassa assentamento","m3",2],["Verga pré-moldada","m",50],
 ["Argamassa de reboco","m3",3],["Argamassa de contrapiso","m3",3],["Placa cerâmica","m2",100],
 ["Argamassa colante AC-III","kg",300],["Placa de gesso","m2",100],["Massa corrida PVA","kg",150],
 ["Selador acrílico","L",100],["Tinta acrílica","L",200],["Textura acrílica","kg",200],["Pastilha cerâmica","m2",50]]
table(cfg,"tb_Materiais",8,["Material","Un","EstoqueMin"],mats,widths=[24,7,11])
table(cfg,"tb_Equipes",12,["Equipe","CustoHora"],
 [["Eq. Alvenaria",44],["Eq. Reboco",72],["Eq. Pintura",56],["Eq. Fachada",80]],widths=[16,10])
frentes=[["Térreo/Garagem"],["G1"],["G2/Lazer"],["Tipo 1 - Dif"],["Tipo 2"],["Tipo 3 (x8)"],
 ["Pav. Técnicos"],["Duplex Inferior"],["Duplex Superior"],["Barrilete/Cobertura"],["Caixa d'água"],
 ["Hall/Escadaria"],["Fachada TA - Frente"],["Fachada TA - Fundos"],["Fachada TA - Esquerda"],
 ["Fachada TA - Direita"],["Fachada TB"],["Embasamento A"],["Embasamento B"],["Embasamento C"]]
table(cfg,"tb_Frentes",15,["Frente"],frentes,widths=[19])
table(cfg,"tb_Param",17,["Chave","Valor"],
 [["META_AVANCO",0.95],["VALOR_CONTRATO",1500000]],widths=[16,14])

# ============ 1_LANCAR ============
ln=sheet("1_LANCAR","2F6DF6")
L=[
 [date(2025,8,20),"Medição","Alvenaria","Tipo 3 (x8)","",497,497,"Eq. Alvenaria",""],
 [date(2025,9,5),"Medição","Alvenaria","Tipo 2","",486,486,"Eq. Alvenaria",""],
 [date(2025,9,10),"Medição","Reboco interno","Tipo 3 (x8)","",652,620,"Eq. Reboco","Chuva"],
 [date(2025,9,20),"Medição","Contrapiso","Tipo 3 (x8)","",245,245,"Eq. Reboco",""],
 [date(2025,9,25),"Medição","Reboco interno","Tipo 2","",600,540,"Eq. Reboco","Equipe reduzida"],
 [date(2025,10,5),"Medição","Revestimento cerâmico","Tipo 3 (x8)","",199,180,"Eq. Reboco","Falta de material"],
 [date(2025,10,5),"Medição","Contrapiso","Tipo 2","",240,240,"Eq. Reboco",""],
 [date(2025,10,20),"Medição","Forro de gesso","Tipo 3 (x8)","",387,387,"Eq. Pintura",""],
 [date(2025,10,25),"Medição","Forro de gesso","Tipo 1 - Dif","",300,270,"Eq. Pintura","Chuva"],
 [date(2025,11,5),"Medição","Piso cerâmico e rodapés","Tipo 3 (x8)","",152,140,"Eq. Reboco","Retrabalho"],
 [date(2025,11,10),"Medição","Revestimento cerâmico","Tipo 1 - Dif","",214,214,"Eq. Reboco",""],
 [date(2025,11,20),"Medição","Massa corrida","Tipo 3 (x8)","",500,450,"Eq. Pintura","Chuva"],
 [date(2026,7,2),"Entrada estoque","","","Bloco cerâmico",1500,"","",""],
 [date(2026,7,2),"Entrada estoque","","","Argamassa assentamento",5,"","",""],
 [date(2026,7,3),"Entrada estoque","","","Argamassa de reboco",2,"","",""],
 [date(2026,7,3),"Entrada estoque","","","Placa cerâmica",200,"","",""],
 [date(2026,7,5),"Saída estoque","","","Bloco cerâmico",300,"","",""],
 [date(2026,7,6),"Plano semanal","Alvenaria","Tipo 1 - Dif","",220,"","Eq. Alvenaria","Chuva prevista"],
 [date(2026,7,6),"Plano semanal","Reboco interno","Tipo 1 - Dif","",300,"","Eq. Reboco",""],
 [date(2026,7,6),"Plano semanal","Contrapiso","Tipo 1 - Dif","",150,"","Eq. Reboco",""],
 [date(2026,7,6),"Plano semanal","Revestimento cerâmico","Tipo 1 - Dif","",120,"","Eq. Reboco",""],
 [date(2026,7,6),"Plano semanal","Forro de gesso","Duplex Superior","",100,"","Eq. Pintura",""],
 [date(2026,7,6),"Plano semanal","Massa corrida","Tipo 2","",400,"","Eq. Pintura",""],
 [date(2026,7,6),"Diário","","Tipo 1 - Dif","","","","Eq. Alvenaria","Clima bom. Alvenaria 180 m2. Sem problemas."],
 [date(2026,7,6),"Diário","","Tipo 1 - Dif","","","","Eq. Reboco","Chuva à tarde, parada de 2h. Falta argamassa."],
]
table(ln,"tb_Lanc",1,["Data","Tipo","Servico","Frente","Material","Qtde","QtdeExec","Equipe","Obs"],L,
 widths=[12,16,24,17,22,9,10,14,40],hdr=ACC)
for i in range(len(L)):
    ln.cell(row=2+i,column=1).number_format="dd/mm/yyyy"
ln.freeze_panes="A2"
def dv(ws,col,f,last=800):
    d=DataValidation(type="list",formula1=f,allow_blank=True); d.add(f"{col}2:{col}{last}"); ws.add_data_validation(d)
dv(ln,"B",'"Plano semanal,Medição,Entrada estoque,Saída estoque,Diário"')
dv(ln,"C","='2_CONFIG'!$A$2:$A$40")
dv(ln,"D","='2_CONFIG'!$O$2:$O$25")
dv(ln,"E","='2_CONFIG'!$H$2:$H$16")
dv(ln,"H","='2_CONFIG'!$L$2:$L$6")

# ============ 1_CRONO ============
cr=sheet("1_CRONO","8B5CF6")
fPct=('=IFERROR(SUMIFS(tb_Lanc[QtdeExec],tb_Lanc[Tipo],"Medição",tb_Lanc[Servico],[@Servico],tb_Lanc[Frente],[@Frente])'
      '/SUMIFS(tb_Lanc[Qtde],tb_Lanc[Tipo],"Medição",tb_Lanc[Servico],[@Servico],tb_Lanc[Frente],[@Frente]),"")')
CR=[
 ["Alvenaria","Tipo 3 (x8)",date(2025,8,1),date(2025,8,20),date(2025,8,1),date(2025,8,20)],
 ["Reboco interno","Tipo 3 (x8)",date(2025,8,21),date(2025,9,10),date(2025,8,22),date(2025,9,12)],
 ["Contrapiso","Tipo 3 (x8)",date(2025,9,11),date(2025,9,20),date(2025,9,11),date(2025,9,20)],
 ["Revestimento cerâmico","Tipo 3 (x8)",date(2025,9,21),date(2025,10,5),date(2025,9,22),date(2025,10,8)],
 ["Forro de gesso","Tipo 3 (x8)",date(2025,10,6),date(2025,10,20),date(2025,10,6),date(2025,10,20)],
 ["Piso cerâmico e rodapés","Tipo 3 (x8)",date(2025,10,21),date(2025,11,5),date(2025,10,22),date(2025,11,7)],
 ["Massa corrida","Tipo 3 (x8)",date(2025,11,6),date(2025,11,20),date(2025,11,6),date(2025,11,20)],
 ["Acrílica parede 2x","Tipo 3 (x8)",date(2025,11,21),date(2025,12,5),None,None],
 ["Alvenaria","Tipo 2",date(2025,8,15),date(2025,9,5),date(2025,8,15),date(2025,9,5)],
 ["Reboco interno","Tipo 2",date(2025,9,6),date(2025,9,25),date(2025,9,8),date(2025,9,28)],
 ["Contrapiso","Tipo 2",date(2025,9,26),date(2025,10,5),date(2025,9,29),date(2025,10,5)],
 ["Massa corrida","Tipo 2",date(2026,7,6),date(2026,7,24),None,None],
 ["Forro de gesso","Tipo 1 - Dif",date(2025,10,10),date(2025,10,25),date(2025,10,12),date(2025,10,28)],
 ["Revestimento cerâmico","Tipo 1 - Dif",date(2025,10,26),date(2025,11,10),date(2025,10,27),date(2025,11,10)],
 ["Alvenaria","Tipo 1 - Dif",date(2026,7,6),date(2026,7,28),None,None],
 ["Reboco interno","Tipo 1 - Dif",date(2026,7,29),date(2026,8,20),None,None],
 ["Forro de gesso","Duplex Superior",date(2026,7,6),date(2026,7,18),None,None],
 ["Chapisco fachada","Fachada TA - Frente",date(2026,7,15),date(2026,7,28),None,None],
 ["Reboco fachada","Fachada TA - Frente",date(2026,8,1),date(2026,9,10),None,None],
 ["Textura fachada","Fachada TA - Frente",date(2026,9,15),date(2026,10,5),None,None],
]
crf=[c+[fPct] for c in CR]
table(cr,"tb_Crono",1,["Servico","Frente","InicioPrev","FimPrev","InicioReal","FimReal","ExecPct"],crf,
 widths=[24,18,12,12,12,12,9],hdr="8B5CF6")
for i in range(len(CR)):
    for cc in (3,4,5,6): cr.cell(row=2+i,column=cc).number_format="dd/mm/yyyy"
    cr.cell(row=2+i,column=7).number_format="0%"
cr.freeze_panes="A2"
dv(cr,"A","='2_CONFIG'!$A$2:$A$40",300)
dv(cr,"B","='2_CONFIG'!$O$2:$O$25",300)

# ============ 3_AUTO ============
au=sheet("3_AUTO","C77E1B")
cons=[["Alvenaria","Bloco cerâmico",12.5],["Alvenaria","Argamassa assentamento",0.012],["Alvenaria","Verga pré-moldada",0.30],
 ["Reboco interno","Argamassa de reboco",0.024],["Reboco externo","Argamassa de reboco",0.026],
 ["Contrapiso","Argamassa de contrapiso",0.050],
 ["Revestimento cerâmico","Placa cerâmica",1.05],["Revestimento cerâmico","Argamassa colante AC-III",5.0],
 ["Piso cerâmico e rodapés","Placa cerâmica",1.05],["Piso cerâmico e rodapés","Argamassa colante AC-III",4.0],
 ["Forro de gesso","Placa de gesso",1.05],
 ["Massa corrida","Massa corrida PVA",0.80],["Selador","Selador acrílico",0.20],
 ["Acrílica parede 2x","Tinta acrílica",0.25],["Acrílica teto 2x","Tinta acrílica",0.25],
 ["Textura interna","Textura acrílica",1.20],["Textura fachada","Textura acrílica",1.30],
 ["Pastilha fachada","Pastilha cerâmica",1.05]]
fQP='=SUMIFS(tb_Lanc[Qtde],tb_Lanc[Tipo],"Plano semanal",tb_Lanc[Servico],[@Servico])'
consf=[c+[fQP,"=[@ConsumoUnit]*[@QtdePlanejada]"] for c in cons]
table(au,"tb_Consumo",1,["Servico","Material","ConsumoUnit","QtdePlanejada","Necessidade"],consf,
 widths=[24,22,12,13,12])
fNec='=SUMIFS(tb_Consumo[Necessidade],tb_Consumo[Material],[@Material])'
fSal='=SUMIFS(tb_Lanc[Qtde],tb_Lanc[Material],[@Material],tb_Lanc[Tipo],"Entrada estoque")-SUMIFS(tb_Lanc[Qtde],tb_Lanc[Material],[@Material],tb_Lanc[Tipo],"Saída estoque")'
fCom='=MAX(0,[@Necessaria]-[@Saldo])'
fUrg='=IF([@AComprar]<=0,"OK",IF([@Saldo]<=0,"Emergencial","Alta"))'
comprows=[[m[0],fNec,fSal,fCom,fUrg] for m in mats]
table(au,"tb_Compras",7,["Material","Necessaria","Saldo","AComprar","Urgencia"],comprows,
 widths=[24,11,9,10,12],hdr="B04A2E",style="TableStyleMedium3")
fPrev='=SUMIFS(tb_Lanc[Qtde],tb_Lanc[Tipo],"Medição",tb_Lanc[Servico],[@Servico])'
fExec='=SUMIFS(tb_Lanc[QtdeExec],tb_Lanc[Tipo],"Medição",tb_Lanc[Servico],[@Servico])'
fEf='=IFERROR([@Exec]/[@Prev],"")'
fCu='INDEX(tb_Servicos[CustoUnit],MATCH([@Servico],tb_Servicos[Servico],0))'
efrows=[[s[0],fPrev,fExec,fEf,f"=[@Prev]*IFERROR({fCu},0)",f"=[@Exec]*IFERROR({fCu},0)"] for s in servs]
table(au,"tb_Efic",13,["Servico","Prev","Exec","Eficiencia","CustoPrev","CustoReal"],efrows,
 widths=[24,9,9,10,12,12])
for i in range(len(servs)):
    au.cell(row=2+i,column=16).number_format="0%"
    au.cell(row=2+i,column=17).number_format='#,##0'
    au.cell(row=2+i,column=18).number_format='#,##0'
curva_prev=[6,13,22,33,45,57,68,78,86,92,96,99,100]
meses=[date(2025,7,1),date(2025,8,1),date(2025,9,1),date(2025,10,1),date(2025,11,1),date(2025,12,1),
 date(2026,1,1),date(2026,2,1),date(2026,3,1),date(2026,4,1),date(2026,5,1),date(2026,6,1),date(2026,7,1)]
fReal='=IFERROR(SUMPRODUCT((tb_Lanc[Tipo]="Medição")*(tb_Lanc[Data]<=EOMONTH([@Mes],0))*(tb_Lanc[QtdeExec]))/SUM(tb_Efic[Prev]),0)'
crows=[[meses[i],curva_prev[i],fReal] for i in range(13)]
table(au,"tb_CurvaS",20,["Mes","PrevPct","RealPct"],crows,widths=[11,9,9])
for i in range(13):
    au.cell(row=2+i,column=20).number_format="mmm/yy"
    au.cell(row=2+i,column=22).number_format="0%"

# ============ 4_GANTT ============
ga=sheet("4_GANTT","6B3FA0")
NROWS=60; NWEEKS=66; W0=date(2025,7,28)  # semanas a partir de jul/25
ga.cell(row=1,column=1,value="Servico").font=Font(bold=True,color=WHITE)
ga.cell(row=1,column=2,value="Frente").font=Font(bold=True,color=WHITE)
for c in (1,2):
    ga.cell(row=1,column=c).fill=PatternFill("solid",fgColor=HDR)
ga.column_dimensions['A'].width=22; ga.column_dimensions['B'].width=16
for c in (3,4,5,6):
    ga.column_dimensions[get_column_letter(c)].hidden=True
for k in range(NWEEKS):
    cell=ga.cell(row=1,column=7+k,value=W0+timedelta(weeks=k))
    cell.number_format="dd/mm"; cell.font=Font(size=7,bold=True,color=WHITE)
    cell.fill=PatternFill("solid",fgColor=HDR); cell.alignment=Alignment(textRotation=90,horizontal="center")
    ga.column_dimensions[get_column_letter(7+k)].width=2.6
for i in range(NROWS):
    rr=2+i; ex=i+1
    ga.cell(row=rr,column=1,value=f'=IFERROR(INDEX(tb_Crono[Servico],{ex}),"")').font=Font(size=9)
    ga.cell(row=rr,column=2,value=f'=IFERROR(INDEX(tb_Crono[Frente],{ex}),"")').font=Font(size=9)
    for j,coln in enumerate(["InicioPrev","FimPrev","InicioReal","FimReal"]):
        ga.cell(row=rr,column=3+j,value=f'=IFERROR(INDEX(tb_Crono[{coln}],{ex}),"")')
    for k in range(NWEEKS):
        cl=get_column_letter(7+k)
        f=(f'=IF($A{rr}="","",IF(AND($E{rr}<>"",$F{rr}<>"",{cl}$1>=$E{rr}-7,{cl}$1<=$F{rr}),2,'
           f'IF(AND({cl}$1>=$C{rr}-7,{cl}$1<=$D{rr}),1,"")))')
        c=ga.cell(row=rr,column=7+k,value=f); c.number_format=';;;'
rng=f"G2:{get_column_letter(6+NWEEKS)}{1+NROWS}"
ga.conditional_formatting.add(rng,CellIsRule(operator="equal",formula=["2"],
 fill=PatternFill("solid",fgColor="34C08B")))
ga.conditional_formatting.add(rng,CellIsRule(operator="equal",formula=["1"],
 fill=PatternFill("solid",fgColor="9DC3F7")))
ga.freeze_panes="C2"
ga.cell(row=NROWS+3,column=1,value="Azul = previsto | Verde = realizado. Alimentado por 1_CRONO.").font=Font(color="6B7A87",size=9)

# ============ 4_PAINEL ============
pa=sheet("4_PAINEL","0E7C66")
pa.cell(row=2,column=2,value="PAINEL EXECUTIVO").font=Font(bold=True,size=18,color=HDR)
pa.cell(row=3,column=2,value="Calculado automaticamente a partir de 1_LANCAR e 1_CRONO").font=Font(size=11,color="6B7A87")
kpis=[("Avanço físico",'=IFERROR(SUM(tb_Efic[Exec])/SUM(tb_Efic[Prev]),0)','0%'),
 ("Serviços na semana",'=COUNTIFS(tb_Lanc[Tipo],"Plano semanal")','0'),
 ("Compras emergenciais",'=COUNTIF(tb_Compras[Urgencia],"Emergencial")','0'),
 ("Etapas em atraso",'=SUMPRODUCT((tb_Crono[FimPrev]<TODAY())*(tb_Crono[FimReal]=""))','0'),
 ("Serviços abaixo da meta",'=COUNTIFS(tb_Efic[Eficiencia],"<0.95",tb_Efic[Prev],">0")','0'),
 ("Custo previsto (medido)",'=SUM(tb_Efic[CustoPrev])','"R$" #,##0'),
 ("Custo realizado",'=SUM(tb_Efic[CustoReal])','"R$" #,##0'),
 ("Desvio de custo",'=IFERROR(SUM(tb_Efic[CustoReal])/SUM(tb_Efic[CustoPrev])-1,0)','0.0%')]
for i,(lab,f,nf) in enumerate(kpis):
    rb=5+(i//4)*3; cb=2+(i%4)*3
    lc=pa.cell(row=rb,column=cb,value=lab); lc.font=Font(bold=True,size=10,color="42566B")
    lc.fill=PatternFill("solid",fgColor="EAF0F5"); lc.alignment=Alignment(horizontal="center")
    vc=pa.cell(row=rb+1,column=cb,value=f); vc.number_format=nf
    vc.font=Font(bold=True,size=20,color="0E7C66"); vc.alignment=Alignment(horizontal="center")
    for rr in (rb,rb+1):
        for cc in range(cb,cb+2): pa.cell(row=rr,column=cc).border=BORDER
    pa.merge_cells(start_row=rb,start_column=cb,end_row=rb,end_column=cb+1)
    pa.merge_cells(start_row=rb+1,start_column=cb,end_row=rb+1,end_column=cb+1)
for c in range(2,14): pa.column_dimensions[get_column_letter(c)].width=13

NS=len(servs)
ch1=LineChart(); ch1.title="Curva S - Avanço físico"; ch1.height=8; ch1.width=15
ch1.add_data(Reference(au,min_col=21,max_col=22,min_row=1,max_row=14),titles_from_data=True)
ch1.set_categories(Reference(au,min_col=20,min_row=2,max_row=14))
pa.add_chart(ch1,"B12")
ch2=BarChart(); ch2.type="col"; ch2.title="Custo por serviço (Prev x Real)"; ch2.height=8; ch2.width=15
ch2.add_data(Reference(au,min_col=17,max_col=18,min_row=1,max_row=1+NS),titles_from_data=True)
ch2.set_categories(Reference(au,min_col=13,min_row=2,max_row=1+NS))
pa.add_chart(ch2,"J12")
ch3=BarChart(); ch3.type="col"; ch3.title="Eficiência por serviço"; ch3.height=8; ch3.width=15
ch3.add_data(Reference(au,min_col=16,max_col=16,min_row=1,max_row=1+NS),titles_from_data=True)
ch3.set_categories(Reference(au,min_col=13,min_row=2,max_row=1+NS))
pa.add_chart(ch3,"B29")

# ordem: LEIAME, LANCAR, CRONO, CONFIG, AUTO, GANTT, PAINEL
wb._sheets=[wb["0_LEIAME"],wb["1_LANCAR"],wb["1_CRONO"],wb["2_CONFIG"],wb["3_AUTO"],wb["4_GANTT"],wb["4_PAINEL"]]
wb.save(XLSX); print("xlsx ok")
OLD="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
NEW="application/vnd.ms-excel.sheet.macroEnabled.main+xml"
target=XLSM
try:
    if os.path.exists(target): os.remove(target)
except PermissionError:
    target=os.path.join(OUT,"ERP_Obras_Simples_v2.xlsm")
    if os.path.exists(target): os.remove(target)
with zipfile.ZipFile(XLSX,"r") as zi, zipfile.ZipFile(target,"w",zipfile.ZIP_DEFLATED) as zo:
    for it in zi.namelist():
        d=zi.read(it)
        if it=="[Content_Types].xml": d=d.replace(OLD.encode(),NEW.encode())
        zo.writestr(it,d)
os.remove(XLSX)
shutil.copy(target, os.path.join(OUT,"ERP_Web","ERP_Obras_Simples.xlsm"))
print("SALVO:",target,"(+ copia em ERP_Web)")
