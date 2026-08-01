# -*- coding: utf-8 -*-
"""Gerador COMPLETO do ERP de Obras (.xlsm) - camadas 0 a 6.
Excel 365. Tabelas estruturadas + formulas vivas (INDEX/MATCH/SUMIFS) + graficos nativos.
Motor orientado ao ESCOPO CONTRATADO. Dados de exemplo ficticios (anonimizados).
Rodar com: C:\\Users\\LUCAS\\AppData\\Local\\Python\\pythoncore-3.14-64\\python.exe build_erp.py
"""
import zipfile, os
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.workbook.properties import CalcProperties

OUT_DIR = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(OUT_DIR, "_tmp_erp.xlsx")
XLSM = os.path.join(OUT_DIR, "ERP_Obras_ERIGE.xlsm")

wb = Workbook()
wb.remove(wb.active)
wb.calculation = CalcProperties(fullCalcOnLoad=True)

C_HDR="1F3B57"; C_ESC="8A5A00"; C_OPS="6B3FA0"; C_ANA="0E7C66"; WHITE="FFFFFF"
thin=Side(style="thin",color="C9D3DC"); BORDER=Border(left=thin,right=thin,top=thin,bottom=thin)

def add_sheet(name,color=None,grid=False):
    ws=wb.create_sheet(name)
    if color: ws.sheet_properties.tabColor=color
    ws.sheet_view.showGridLines=grid
    return ws

def add_table(ws,tname,headers,rows,start_row=2,start_col=2,style="TableStyleMedium2",
              widths=None,hdr_color=C_HDR,title=None):
    r0=start_row
    if title:
        c=ws.cell(row=r0-1,column=start_col,value=title); c.font=Font(bold=True,size=13,color=C_HDR)
    for j,h in enumerate(headers):
        c=ws.cell(row=r0,column=start_col+j,value=h)
        c.font=Font(bold=True,color=WHITE); c.fill=PatternFill("solid",fgColor=hdr_color)
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); c.border=BORDER
    for i,row in enumerate(rows):
        for j,val in enumerate(row):
            c=ws.cell(row=r0+1+i,column=start_col+j,value=val); c.border=BORDER
            c.alignment=Alignment(vertical="center")
    nrows=max(len(rows),1)
    first=f"{get_column_letter(start_col)}{r0}"; last=f"{get_column_letter(start_col+len(headers)-1)}{r0+nrows}"
    tbl=Table(displayName=tname,ref=f"{first}:{last}")
    tbl.tableStyleInfo=TableStyleInfo(name=style,showRowStripes=True,showColumnStripes=False)
    ws.add_table(tbl)
    if widths:
        for j,w in enumerate(widths): ws.column_dimensions[get_column_letter(start_col+j)].width=w
    ws.freeze_panes=ws.cell(row=r0+1,column=start_col); ws.row_dimensions[r0].height=28
    return ws,r0

def fmtcol(ws,col_idx,r0,n,numfmt):
    for i in range(n):
        ws.cell(row=r0+1+i,column=col_idx).number_format=numfmt

# =====================================================================
# INDICE
# =====================================================================
ws=add_sheet("00_Indice","1F3B57")
ws.column_dimensions['B'].width=4; ws.column_dimensions['C'].width=26; ws.column_dimensions['D'].width=88
def line(r,a,b,bold=False,color="000000",size=11):
    ws.cell(row=r,column=3,value=a).font=Font(bold=bold,color=color,size=size)
    ws.cell(row=r,column=4,value=b).font=Font(color=color,size=size)
ws.cell(row=2,column=3,value="ERP DE GESTAO E PLANEJAMENTO DE OBRAS").font=Font(bold=True,size=16,color=C_HDR)
ws.cell(row=3,column=3,value="Sistema completo (camadas 0-6) - ERIGE Engenharia").font=Font(size=12,color="6B7A87")
r=5
line(r,"COMO LER","Cada aba = uma tabela relacional. Prefixos: cfg_ config | dim_ cadastro | lib_ biblioteca | rel_ relacao | fat_ transacao | calc_ apoio a graficos.",True,C_HDR); r+=2
blocks=[
 ("0-3  FUNDACAO",[("cfg_/dim_/lib_/rel_","Config, cadastros, biblioteca tecnica (RUP) e ESCOPO contratado. Ver detalhe nas abas.")]),
 ("4  PLANEJAMENTO (fat_)",[
   ("fat_PlanExecutivo","Atividades: qtd, datas, equipe. Calcula RUP, horas e custo previsto. Marca EstaNoEscopo."),
   ("fat_PlanSemanal","Planejamento da semana ativa -> dispara necessidade de material e horas."),
   ("fat_Dependencias","Rede de precedencia entre atividades.")]),
 ("5  EXECUCAO / SUPRIMENTOS (fat_)",[
   ("fat_NecessidadeSemana","Plano semanal x lib_ConsumoMaterial (expansao automatica)."),
   ("fat_SolicitacaoCompra","AUTOMATICA: necessidade - saldo de estoque -> qtd a comprar + urgencia."),
   ("fat_Estoque / fat_Compra","Movimentos de estoque (saldo) e compras (atraso/emergencial)."),
   ("fat_Medicao / fat_DiarioObra","Avanco fisico, custo real, motivo do desvio, diario.")]),
 ("6  ANALISE",[
   ("6_Dashboard","KPIs + graficos (Curva S, custo x disciplina, eficiencia)."),
   ("6_LinhaBalanco","Matriz servico x frente com % de avanco (escala de cor)."),
   ("calc_*","Tabelas de apoio que alimentam os graficos.")]),
]
for t,items in blocks:
    line(r,t,"",True,C_HDR); r+=1
    for a,b in items: line(r,"   "+a,b); r+=1
    r+=1
line(r,"REGRA DE OURO","Todo modulo filtra: DisciplinaID IN (rel_EscopoContratado do contrato ativo com Incluida=S). Fora do escopo nao entra em compras/custos/dashboard.",True,C_ESC); r+=1
line(r,"RECALCULO","Arquivo abre recalculando tudo (fullCalcOnLoad). No Excel/WPS os numeros aparecem ao abrir.",False,"6B7A87")

# =====================================================================
# CAMADA 0
# =====================================================================
ws=add_sheet("0_cfg_Parametros","3C6E9E")
add_table(ws,"cfg_Parametros",["Chave","Valor","Unidade","Descricao"],[
 ["JORNADA_DIARIA",8.8,"h/dia","Horas por dia (base de duracao)"],
 ["DIAS_SEMANA",5,"dias","Dias uteis por semana"],
 ["FATOR_CHUVA",1.20,"x","Multiplicador de prazo por clima"],
 ["MOEDA","R$","-","Moeda (editavel: R$, EUR)"],
 ["META_AVANCO",0.95,"%","Meta minima de avanco por servico"],
 ["OBRA_ATIVA","OB01","-","Obra padrao do dashboard"],
 ["CONTRATO_ATIVO","CT01","-","Contrato ativo (define o escopo)"],
],widths=[20,12,10,50])
ws=add_sheet("0_cfg_Dominios","3C6E9E")
add_table(ws,"cfg_Dominios",["Dominio","Valor","Ordem"],[
 ["STATUS_OBRA","Planejada",1],["STATUS_OBRA","Em andamento",2],["STATUS_OBRA","Paralisada",3],["STATUS_OBRA","Concluida",4],
 ["SIT_CONTRATO","Ativo",1],["SIT_CONTRATO","Suspenso",2],["SIT_CONTRATO","Encerrado",3],
 ["STATUS_COMPRA","Solicitado",1],["STATUS_COMPRA","Em cotacao",2],["STATUS_COMPRA","Aprovado",3],["STATUS_COMPRA","Comprado",4],["STATUS_COMPRA","Entregue",5],["STATUS_COMPRA","Conferido",6],["STATUS_COMPRA","Cancelado",7],
 ["URGENCIA","Baixa",1],["URGENCIA","Normal",2],["URGENCIA","Alta",3],["URGENCIA","Emergencial",4],
 ["MOTIVO_DESVIO","Chuva",1],["MOTIVO_DESVIO","Falta de material",2],["MOTIVO_DESVIO","Equipamento",3],["MOTIVO_DESVIO","Retrabalho",4],["MOTIVO_DESVIO","Equipe reduzida",5],["MOTIVO_DESVIO","Outro",6],
 ["FONTE_RUP","TCPO",1],["FONTE_RUP","SINAPI",2],["FONTE_RUP","CYPE",3],["FONTE_RUP","IVE",4],["FONTE_RUP","BEDEC",5],
],widths=[18,20,8])

# =====================================================================
# CAMADA 1
# =====================================================================
ws=add_sheet("1_dim_Cliente","2E8B57")
add_table(ws,"dim_Cliente",["ClienteID","Nome","NIF/CNPJ","Contato","Telefone","Email"],
 [["CL01","Construtora Exemplo Ltda","--","--","--","--"]],widths=[10,28,16,20,16,24])
ws=add_sheet("1_dim_Obra","2E8B57")
add_table(ws,"dim_Obra",["ObraID","Codigo","Nome","ClienteID","Local","Responsavel","DataInicio","DataFim","ValorContratado","Status"],
 [["OB01","RES-01","Residencial Demo","CL01","Cidade/UF","--","2023-05-02","2026-03-24",3000000,"Em andamento"]],
 widths=[9,10,20,10,12,14,12,12,16,14])
ws=add_sheet("1_dim_Contrato","2E8B57")
add_table(ws,"dim_Contrato",["ContratoID","ObraID","Contratante","Objeto","Valor","Prazo","Responsavel","Situacao"],
 [["CT01","OB01","Construtora Exemplo Ltda","Alvenaria, reboco, contrapiso, gesso, revestimento, pintura e fachada",1500000,"Conforme cronograma","--","Ativo"]],
 widths=[11,9,18,42,14,18,12,10])
disc=[["D01","INF","Servicos iniciais"],["D02","EST","Estrutura"],["D03","ALV","Alvenaria de vedacao"],
 ["D04","ENC","Encunhamento"],["D05","REB","Chapisco e reboco"],["D06","CON","Contrapiso"],
 ["D07","NIV","Nivelamento de superficie"],["D08","IMP","Impermeabilizacao"],["D09","CER","Revestimento ceramico"],
 ["D10","GES","Forro de gesso"],["D11","PIS","Pisos e rodapes"],["D12","PIN","Pintura"],
 ["D13","TEX","Textura"],["D14","FAC","Fachada"],["D15","HID","Hidraulica"],["D16","ELE","Eletrica"],
 ["D17","GAS","Servicos de gas"],["D18","PRE","Preventivo/Incendio"],["D19","AR","Climatizacao"],["D20","ELV","Elevador"]]
ws=add_sheet("1_dim_Disciplina","2E8B57")
add_table(ws,"dim_Disciplina",["DisciplinaID","Prefixo","Nome"],disc,widths=[13,10,30])
ws=add_sheet("1_dim_CentroCusto","2E8B57")
add_table(ws,"dim_CentroCusto",["CentroCustoID","Codigo","Nome"],[[f"CC{d[1]}",d[1],d[2]] for d in disc],widths=[14,10,30])
serv=[["SUP","D02","Supraestrutura (formas/armacao/concreto)","m2","CCEST"],["BAL","D02","Baldrame","m2","CCEST"],
 ["BLO","D02","Blocos de fundacao","m3","CCEST"],["ESTC","D02","Estacas","m","CCEST"],
 ["ALV","D03","Alvenaria de vedacao","m2","CCALV"],["ENC","D04","Encunhamento","m","CCENC"],
 ["REB","D05","Chapisco e reboco interno","m2","CCREB"],["REBE","D05","Chapisco e reboco externo/escada","m2","CCREB"],
 ["REBH","D05","Chapisco e reboco hall","m2","CCREB"],["CON","D06","Contrapiso","m2","CCCON"],
 ["NIV","D07","Nivelamento de superficie","m2","CCNIV"],["PRO","D08","Protecao mecanica","m2","CCIMP"],
 ["POL","D08","Imp. argamassa polimerica","m2","CCIMP"],["MAN","D08","Manta asfaltica","m2","CCIMP"],
 ["CER","D09","Revestimento ceramico parede","m2","CCCER"],["GES","D10","Forro de gesso","m2","CCGES"],
 ["PISH","D11","Piso porcelanato hall","m2","CCPIS"],["PIS","D11","Pisos e rodapes ceramicos","m2","CCPIS"],
 ["PI1","D12","Pintura geral 1a etapa (massa+selador)","m2","CCPIN"],["PI1H","D12","Pintura hall 1a etapa","m2","CCPIN"],
 ["P2","D12","Pintura geral 2a etapa (acrilica)","m2","CCPIN"],["P2H","D12","Pintura hall 2a etapa","m2","CCPIN"],
 ["PI3","D12","Pintura 3a etapa","m2","CCPIN"],["PI3H","D12","Pintura hall 3a etapa","m2","CCPIN"],
 ["PIV","D12","Pintura vagas garagem","m","CCPIN"],["PIP","D12","Pintura epoxi piso","m2","CCPIN"],
 ["TEX","D13","Textura interna","m2","CCTEX"],["TEXESC","D13","Textura escadaria","m2","CCTEX"],
 ["FAC","D14","Fachada (chapisco/reboco/textura/pastilha)","m2","CCFAC"]]
ws=add_sheet("1_dim_Servico","2E8B57")
add_table(ws,"dim_Servico",["ServicoID","DisciplinaID","Nome","Unidade","CentroCustoID"],serv,widths=[10,12,42,9,13])
ws=add_sheet("1_dim_Categoria","2E8B57")
add_table(ws,"dim_Categoria",["CategoriaID","Nome"],[["CAT01","Alvenaria"],["CAT02","Argamassas"],["CAT03","Revestimentos"],["CAT04","Pintura"],["CAT05","Estrutura"],["CAT06","Gesso"],["CAT07","Impermeabilizacao"]],widths=[13,26])
mats=[["M001","Bloco ceramico 14x19x39","CAT01","un",500],["M002","Argamassa de assentamento","CAT02","m3",2],
 ["M003","Verga pre-moldada","CAT01","m",50],["M004","Argamassa de reboco","CAT02","m3",3],
 ["M005","Argamassa de chapisco","CAT02","m3",1],["M006","Argamassa de contrapiso","CAT02","m3",3],
 ["M007","Placa ceramica parede","CAT03","m2",100],["M008","Argamassa colante AC-III","CAT02","kg",300],
 ["M009","Rejunte","CAT03","kg",50],["M010","Placa de gesso (forro)","CAT06","m2",100],
 ["M011","Tinta acrilica","CAT04","L",200],["M012","Selador acrilico","CAT04","L",100],
 ["M013","Massa corrida PVA","CAT04","kg",150],["M014","Concreto usinado","CAT05","m3",0],
 ["M015","Aco CA-50","CAT05","kg",500],["M016","Madeira para forma","CAT05","m2",50],
 ["M017","Textura acrilica","CAT04","kg",200],["M018","Pastilha ceramica","CAT03","m2",50]]
ws=add_sheet("1_dim_Material","2E8B57")
add_table(ws,"dim_Material",["MaterialID","Nome","CategoriaID","Unidade","EstoqueMinimo"],mats,widths=[11,30,12,9,14])
ws=add_sheet("1_dim_Fornecedor","2E8B57")
add_table(ws,"dim_Fornecedor",["FornecedorID","Nome","CategoriaPrincipal","Contato","Telefone","PrazoMedioDias"],
 [["F001","Depos. Central","Argamassas/Alvenaria","--","--",3],["F002","Tintas Sul","Pintura","--","--",2],
  ["F003","Ceramica ABC","Revestimentos","--","--",5]],widths=[12,20,18,14,14,14])
cargos=[["CG01","Pedreiro",28],["CG02","Servente",16],["CG03","Carpinteiro",30],["CG04","Armador",30],
 ["CG05","Ajudante",15],["CG06","Pintor",27],["CG07","Gesseiro",29],["CG08","Oficial",26],
 ["CG09","Encarregado",38],["CG10","Impermeabilizador",30]]
ws=add_sheet("1_dim_Cargo","2E8B57")
add_table(ws,"dim_Cargo",["CargoID","Nome","CustoHora"],cargos,widths=[10,24,12])
ws=add_sheet("1_dim_Equipe","2E8B57")
add_table(ws,"dim_Equipe",["EquipeID","Nome","DisciplinaID","EncarregadoID","QtdFuncionarios","CustoHora"],
 [["EQ01","Equipe Alvenaria","D03","",2,44],["EQ02","Equipe Reboco/Acab.","D05","",3,72],["EQ03","Equipe Pintura/Gesso","D12","",2,56]],
 widths=[10,22,12,14,16,12])
locs=[["L01","OB01","Fundacao","Blocos/Baldrame/Estacas"],["L02","OB01","Torre","Caixa d'agua"],
 ["L03","OB01","Torre","Barrilete/Cobertura"],["L04","OB01","Pavimento","Tipo 3 (x8)"],
 ["L05","OB01","Pavimento","Tipo 2"],["L06","OB01","Pavimento","Tipo 1"],
 ["L07","OB01","Pavimento","Duplex Superior"],["L08","OB01","Pavimento","Duplex Inferior"],
 ["L09","OB01","Pavimento","G1"],["L10","OB01","Pavimento","G2/Lazer"],
 ["L11","OB01","Pavimento","Pavimentos Tecnicos"],["L12","OB01","Fachada","Torre A - Frente"],
 ["L13","OB01","Fachada","Torre A - Fundos"],["L14","OB01","Fachada","Torre A - Esquerda"],
 ["L15","OB01","Fachada","Torre A - Direita"],["L16","OB01","Fachada","Torre B"]]
ws=add_sheet("1_dim_Local","2E8B57")
add_table(ws,"dim_Local",["LocalID","ObraID","Tipo","Nome"],locs,widths=[9,9,14,24])
fer=[["1o de Janeiro","2023-01-01"],["Carnaval","2023-02-21"],["Paixao de Cristo","2023-04-07"],["Tiradentes","2023-04-21"],
 ["Dia do Trabalho","2023-05-01"],["Feriado Municipal","2023-06-15"],["Corpus Christi","2023-06-08"],["Independencia","2023-09-07"],
 ["N. Sra Aparecida","2023-10-12"],["Finados","2023-11-02"],["Proclamacao Republica","2023-11-15"],["Natal","2023-12-25"],
 ["Carnaval","2024-02-13"],["Paixao de Cristo","2024-03-29"],["Carnaval","2025-03-04"],["Paixao de Cristo","2025-04-18"],
 ["Carnaval","2026-02-17"],["Paixao de Cristo","2026-04-03"]]
ws=add_sheet("1_dim_Feriado","2E8B57")
add_table(ws,"dim_Feriado",["Nome","Data"],fer,widths=[24,14])

# =====================================================================
# CAMADA 2
# =====================================================================
ws=add_sheet("2_lib_RUP","C77E1B")
rup=[["SUP",1.07,"Hh/m2","TCPO","Forma laje"],["SUP",0.08,"Hh/kg","TCPO","Armacao aco"],
 ["ALV",0.113,"Hh/m2","TCPO","Alvenaria bloco"],["ENC",0.50,"Hh/m","TCPO","Encunhamento"],
 ["REB",0.53,"Hh/m2","TCPO","Reboco interno"],["REBE",0.53,"Hh/m2","TCPO","Reboco externo"],
 ["REBH",0.53,"Hh/m2","TCPO","Reboco hall"],["CON",0.53,"Hh/m2","TCPO","Contrapiso"],
 ["CER",0.532,"Hh/m2","SINAPI","Ceramica parede"],["GES",0.40,"Hh/m2","SINAPI","Forro gesso"],
 ["PIS",0.82,"Hh/m2","SINAPI","Piso ceramico"],["PISH",0.70,"Hh/m2","SINAPI","Piso hall"],
 ["PI1",0.30,"Hh/m2","TCPO","Massa corrida"],["P2",0.40,"Hh/m2","TCPO","Pintura acrilica"],
 ["PI3",0.20,"Hh/m2","SINAPI","Pintura 3a"],["TEX",0.30,"Hh/m2","TCPO","Textura interna"],
 ["FAC",0.83,"Hh/m2","TCPO","Reboco fachada"]]
add_table(ws,"lib_RUP",["ServicoID","RUP","Unidade","Fonte","Observacao"],rup,widths=[10,10,10,10,26])
comp=[["SUP","CG03",4],["SUP","CG04",2],["SUP","CG02",1],["ALV","CG01",1],["ALV","CG02",1],
 ["REB","CG01",2],["REB","CG02",1],["CON","CG01",2],["CON","CG02",1],["CER","CG01",2],["CER","CG02",1],
 ["GES","CG07",3],["GES","CG02",2],["PIS","CG01",2],["PIS","CG02",1],["PI1","CG06",1],["P2","CG06",1],
 ["PI3","CG06",1],["TEX","CG06",1],["FAC","CG01",5],["FAC","CG02",3]]
ws=add_sheet("2_lib_ComposicaoEquipe","C77E1B")
add_table(ws,"lib_ComposicaoEquipe",["ServicoID","CargoID","Quantidade"],comp,widths=[12,10,12])
cons=[["ALV","M001",12.5,"un/m2"],["ALV","M002",0.012,"m3/m2"],["ALV","M003",0.30,"m/m2"],
 ["REB","M004",0.020,"m3/m2"],["REB","M005",0.004,"m3/m2"],["CON","M006",0.050,"m3/m2"],
 ["CER","M007",1.05,"m2/m2"],["CER","M008",5.0,"kg/m2"],["CER","M009",0.50,"kg/m2"],
 ["GES","M010",1.05,"m2/m2"],["PI1","M013",0.80,"kg/m2"],["PI1","M012",0.15,"L/m2"],
 ["P2","M011",0.25,"L/m2"],["TEX","M017",1.20,"kg/m2"],["FAC","M018",1.05,"m2/m2"]]
consf=[[a,b,c,d,f"=[@ServicoID]&\"|\"&[@MaterialID]"] for a,b,c,d in cons]
ws=add_sheet("2_lib_ConsumoMaterial","C77E1B")
add_table(ws,"lib_ConsumoMaterial",["ServicoID","MaterialID","ConsumoUnitario","Unidade","Chave"],consf,widths=[12,12,16,10,14])
custo={"ALV":(45,18),"REB":(22,14),"REBE":(24,15),"REBH":(24,15),"CON":(28,12),"CER":(55,22),"GES":(38,16),
 "PIS":(60,20),"PISH":(70,22),"PI1":(8,9),"PI1H":(8,9),"P2":(12,10),"P2H":(12,10),"PI3":(10,8),"PI3H":(10,8),
 "TEX":(15,9),"TEXESC":(15,9),"FAC":(65,30),"SUP":(180,60),"BAL":(120,40),"BLO":(300,80),"ESTC":(90,50),
 "ENC":(10,8),"NIV":(6,7),"PRO":(30,12),"POL":(35,14),"MAN":(40,16),"PIV":(9,8),"PIP":(28,12)}
curows=[[s[0],custo.get(s[0],(0,0))[0],custo.get(s[0],(0,0))[1],"R$"] for s in serv]
ws=add_sheet("2_lib_CustoUnitario","C77E1B")
add_table(ws,"lib_CustoUnitario",["ServicoID","CustoMaterialUnit","CustoMaoObraUnit","Moeda"],curows,widths=[12,18,18,8])

# =====================================================================
# CAMADA 3
# =====================================================================
incl={"D03":"S","D04":"S","D05":"S","D06":"S","D07":"S","D08":"S","D09":"S","D10":"S","D11":"S","D12":"S","D13":"S","D14":"S",
 "D01":"N","D02":"N","D15":"N","D16":"N","D17":"N","D18":"N","D19":"N","D20":"N"}
esc=[["CT01",d[0],d[1],d[2],incl.get(d[0],"N")] for d in disc]
ws=add_sheet("3_rel_EscopoContratado","8A5A00")
add_table(ws,"rel_EscopoContratado",["ContratoID","DisciplinaID","Prefixo","Disciplina","Incluida"],esc,
 hdr_color=C_ESC,style="TableStyleMedium3",widths=[12,13,10,30,11])

# =====================================================================
# CAMADA 4 - PLANEJAMENTO
# =====================================================================
fDisc='=IFERROR(INDEX(dim_Servico[DisciplinaID],MATCH([@ServicoID],dim_Servico[ServicoID],0)),"")'
fUni ='=IFERROR(INDEX(dim_Servico[Unidade],MATCH([@ServicoID],dim_Servico[ServicoID],0)),"")'
fEsc ='=IF(COUNTIFS(rel_EscopoContratado[ContratoID],[@ContratoID],rel_EscopoContratado[DisciplinaID],[@Disciplina],rel_EscopoContratado[Incluida],"S")>0,"S","N")'
fRUP ='=IFERROR(INDEX(lib_RUP[RUP],MATCH([@ServicoID],lib_RUP[ServicoID],0)),0)'
fCMat='=[@Quantidade]*IFERROR(INDEX(lib_CustoUnitario[CustoMaterialUnit],MATCH([@ServicoID],lib_CustoUnitario[ServicoID],0)),0)'
fCMO ='=[@Quantidade]*IFERROR(INDEX(lib_CustoUnitario[CustoMaoObraUnit],MATCH([@ServicoID],lib_CustoUnitario[ServicoID],0)),0)'
pe_base=[["PE01","CT01","ALV","L04",497,"2025-08-01","2025-08-20","EQ01"],
 ["PE02","CT01","REB","L04",652,"2025-08-21","2025-09-10","EQ02"],
 ["PE03","CT01","CON","L04",245,"2025-09-11","2025-09-20","EQ02"],
 ["PE04","CT01","CER","L04",199,"2025-09-21","2025-10-05","EQ02"],
 ["PE05","CT01","GES","L04",387,"2025-10-06","2025-10-20","EQ03"],
 ["PE06","CT01","PIS","L04",152,"2025-10-21","2025-11-05","EQ02"],
 ["PE07","CT01","PI1","L04",500,"2025-11-06","2025-11-20","EQ03"],
 ["PE08","CT01","P2","L04",214,"2025-11-21","2025-12-05","EQ03"],
 ["PE09","CT01","ALV","L05",486,"2025-08-15","2025-09-05","EQ01"],
 ["PE10","CT01","REB","L05",600,"2025-09-06","2025-09-25","EQ02"],
 ["PE11","CT01","CON","L05",240,"2025-09-26","2025-10-05","EQ02"],
 ["PE12","CT01","FAC","L12",901,"2025-11-01","2025-12-10","EQ02"],
 ["PE13","CT01","GES","L06",300,"2025-10-10","2025-10-25","EQ03"],
 ["PE14","CT01","CER","L06",214,"2025-10-26","2025-11-10","EQ02"]]
pe=[b+[fDisc,fUni,fEsc,fRUP,"=[@Quantidade]*[@RUP]",fCMat,fCMO,"=[@CustoMatPrev]+[@CustoMOPrev]"] for b in pe_base]
ws=add_sheet("4_fat_PlanExecutivo",C_OPS)
w,r0=add_table(ws,"fat_PlanExecutivo",
 ["PlanID","ContratoID","ServicoID","LocalID","Quantidade","DataInicio","DataFim","EquipeID","Disciplina","Unidade","EstaNoEscopo","RUP","HorasPrev","CustoMatPrev","CustoMOPrev","CustoTotalPrev"],
 pe,hdr_color=C_OPS,widths=[8,10,9,8,11,12,12,9,10,9,12,8,11,13,13,14],title="Planejamento Executivo (atividades)")
fmtcol(ws,15,r0,len(pe),'#,##0'); fmtcol(ws,16,r0,len(pe),'#,##0'); fmtcol(ws,17,r0,len(pe),'#,##0'); fmtcol(ws,18,r0,len(pe),'"R$" #,##0')

sw_base=[["SW01","2026-07-06","CT01","ALV","L06",220,"EQ01","Chuva prevista"],
 ["SW02","2026-07-06","CT01","REB","L06",300,"EQ02",""],
 ["SW03","2026-07-06","CT01","CON","L06",150,"EQ02",""],
 ["SW04","2026-07-06","CT01","CER","L06",120,"EQ02",""],
 ["SW05","2026-07-06","CT01","GES","L07",100,"EQ03",""],
 ["SW06","2026-07-06","CT01","PI1","L05",400,"EQ03",""]]
sw=[b+[fDisc,fEsc,fRUP,"=[@QtdePlanejada]*[@RUP]"] for b in sw_base]
ws=add_sheet("4_fat_PlanSemanal",C_OPS)
w,r0=add_table(ws,"fat_PlanSemanal",
 ["SemanaID","Semana","ContratoID","ServicoID","LocalID","QtdePlanejada","EquipeID","Risco","Disciplina","EstaNoEscopo","RUP","HorasNecess"],
 sw,hdr_color=C_OPS,widths=[10,12,10,9,8,14,9,16,10,12,8,12],title="Planejamento Semanal (semana ativa) -> dispara compras e horas")
fmtcol(ws,13,r0,len(sw),'#,##0.0')

dep=[["PE01","PE02","FS"],["PE02","PE03","FS"],["PE03","PE04","FS"],["PE04","PE05","FS"],["PE05","PE06","FS"],
 ["PE06","PE07","FS"],["PE07","PE08","FS"],["PE09","PE10","FS"],["PE10","PE11","FS"]]
ws=add_sheet("4_fat_Dependencias",C_OPS)
add_table(ws,"fat_Dependencias",["Predecessora","Sucessora","Tipo"],dep,hdr_color=C_OPS,widths=[14,14,8],title="Rede de dependencias")

# =====================================================================
# CAMADA 5 - EXECUCAO
# =====================================================================
consby={}
for a,b,c,d in cons: consby.setdefault(a,[]).append(b)
nec=[]
for sid,_,_,svc,loc,qt,_,_ in sw_base:
    for mid in consby.get(svc,[]):
        nec.append([sid,svc,mid,
          '=[@ServicoID]&"|"&[@MaterialID]',
          '=IFERROR(INDEX(dim_Material[Unidade],MATCH([@MaterialID],dim_Material[MaterialID],0)),"")',
          '=IFERROR(INDEX(fat_PlanSemanal[QtdePlanejada],MATCH([@ServicoID],fat_PlanSemanal[ServicoID],0)),0)',
          '=IFERROR(INDEX(lib_ConsumoMaterial[ConsumoUnitario],MATCH([@Chave],lib_ConsumoMaterial[Chave],0)),0)',
          '=[@QtdeServico]*[@ConsumoUnit]'])
ws=add_sheet("5_fat_NecessidadeSemana",C_OPS)
w,r0=add_table(ws,"fat_NecessidadeSemana",
 ["SemanaID","ServicoID","MaterialID","Chave","Unidade","QtdeServico","ConsumoUnit","Necessidade"],
 nec,hdr_color=C_OPS,widths=[10,9,10,12,9,12,12,13],title="Necessidade de material (plano semanal x consumo)")
fmtcol(ws,9,r0,len(nec),'#,##0.00')

est=[["EM01","M001","2026-07-02","Entrada",1500,"OB01"],["EM02","M002","2026-07-02","Entrada",5,"OB01"],
 ["EM03","M004","2026-07-03","Entrada",2,"OB01"],["EM04","M007","2026-07-03","Entrada",200,"OB01"],
 ["EM05","M001","2026-07-05","Saida",300,"OB01"]]
ws=add_sheet("5_fat_Estoque",C_OPS)
add_table(ws,"fat_Estoque",["MovID","MaterialID","Data","Tipo","Quantidade","ObraID"],est,hdr_color=C_OPS,widths=[9,10,12,10,12,8],title="Movimento de estoque")

mat_need=[]
for sid,svc,mid,*_ in nec:
    if mid not in mat_need: mat_need.append(mid)
sol=[]
for i,mid in enumerate(mat_need,1):
    sol.append([f"SC{i:02d}","2026-07-06",mid,
      '=IFERROR(INDEX(dim_Material[Nome],MATCH([@MaterialID],dim_Material[MaterialID],0)),"")',
      '=IFERROR(INDEX(dim_Material[Unidade],MATCH([@MaterialID],dim_Material[MaterialID],0)),"")',
      '=SUMIFS(fat_NecessidadeSemana[Necessidade],fat_NecessidadeSemana[MaterialID],[@MaterialID])',
      '=SUMIFS(fat_Estoque[Quantidade],fat_Estoque[MaterialID],[@MaterialID],fat_Estoque[Tipo],"Entrada")-SUMIFS(fat_Estoque[Quantidade],fat_Estoque[MaterialID],[@MaterialID],fat_Estoque[Tipo],"Saida")',
      '=MAX(0,[@QtdeNecessaria]-[@SaldoEstoque])',
      "",
      '=IF([@QtdeAComprar]<=0,"Baixa",IF([@SaldoEstoque]<=0,"Emergencial","Alta"))',
      "Solicitado","Gerado pelo planejamento semanal"])
ws=add_sheet("5_fat_SolicitacaoCompra",C_OPS)
w,r0=add_table(ws,"fat_SolicitacaoCompra",
 ["SolID","Data","MaterialID","Descricao","Unidade","QtdeNecessaria","SaldoEstoque","QtdeAComprar","FornecedorID","Urgencia","Status","Justificativa"],
 sol,hdr_color="B04A2E",style="TableStyleMedium3",
 widths=[8,11,10,26,9,15,13,14,12,13,11,26],title="Solicitacao de Compra (AUTOMATICA)")
fmtcol(ws,7,r0,len(sol),'#,##0.00'); fmtcol(ws,8,r0,len(sol),'#,##0.00'); fmtcol(ws,9,r0,len(sol),'#,##0.00')

comp2=[["CP01","SC01","M001","F001",2.8,"NF1023","2026-07-04","2026-07-06","N",'=IFERROR([@EntregaRealizada]-[@EntregaPrevista],"")'],
 ["CP02","SC03","M003","F001",18,"NF1024","2026-07-05","2026-07-05","S",'=IFERROR([@EntregaRealizada]-[@EntregaPrevista],"")'],
 ["CP03","SC11","M013","F002",3.5,"NF2210","2026-07-05","2026-07-08","S",'=IFERROR([@EntregaRealizada]-[@EntregaPrevista],"")'],
 ["CP04","SC07","M007","F003",42,"NF7781","2026-07-04","2026-07-04","N",'=IFERROR([@EntregaRealizada]-[@EntregaPrevista],"")']]
ws=add_sheet("5_fat_Compra",C_OPS)
add_table(ws,"fat_Compra",["CompraID","SolID","MaterialID","FornecedorID","PrecoUnit","NF","EntregaPrevista","EntregaRealizada","Emergencial","AtrasoDias"],
 comp2,hdr_color=C_OPS,widths=[10,8,10,12,11,10,15,15,12,11],title="Controle de Compras")

fMedD='=IFERROR(INDEX(dim_Servico[DisciplinaID],MATCH([@ServicoID],dim_Servico[ServicoID],0)),"")'
fAv  ='=IFERROR([@QtdeExecutada]/[@QtdePrevista],0)'
fCR  ='=[@QtdeExecutada]*(IFERROR(INDEX(lib_CustoUnitario[CustoMaterialUnit],MATCH([@ServicoID],lib_CustoUnitario[ServicoID],0)),0)+IFERROR(INDEX(lib_CustoUnitario[CustoMaoObraUnit],MATCH([@ServicoID],lib_CustoUnitario[ServicoID],0)),0))'
med_base=[["MD01","CT01","ALV","L04",497,497,"2025-08-20","",""],["MD02","CT01","REB","L04",652,620,"2025-09-10","","Chuva"],
 ["MD03","CT01","CON","L04",245,245,"2025-09-20","",""],["MD04","CT01","CER","L04",199,180,"2025-10-05","","Falta de material"],
 ["MD05","CT01","GES","L04",387,387,"2025-10-20","",""],["MD06","CT01","PIS","L04",152,140,"2025-11-05","","Retrabalho"],
 ["MD07","CT01","ALV","L05",486,486,"2025-09-05","",""],["MD08","CT01","REB","L05",600,540,"2025-09-25","","Equipe reduzida"],
 ["MD09","CT01","CON","L05",240,240,"2025-10-05","",""],["MD10","CT01","GES","L06",300,270,"2025-10-25","","Chuva"],
 ["MD11","CT01","CER","L06",214,214,"2025-11-10","",""],["MD12","CT01","PI1","L04",500,450,"2025-11-20","","Chuva"]]
med=[b+[fMedD,fAv,fCR] for b in med_base]
ws=add_sheet("5_fat_Medicao",C_OPS)
w,r0=add_table(ws,"fat_Medicao",
 ["MedID","ContratoID","ServicoID","LocalID","QtdePrevista","QtdeExecutada","Data","Responsavel","MotivoDesvio","Disciplina","Avanco","CustoReal"],
 med,hdr_color=C_OPS,widths=[8,10,9,8,13,14,12,12,16,10,10,13],title="Medicoes / avanco fisico")
fmtcol(ws,12,r0,len(med),'0%'); fmtcol(ws,13,r0,len(med),'"R$" #,##0')

diario=[["DO01","2026-07-06","OB01","L06","EQ01","Bom","Alvenaria pav. Tipo 1",180,"Sem problemas","Nenhum","-"],
 ["DO02","2026-07-06","OB01","L06","EQ02","Chuva a tarde","Reboco interno",120,"Parada 2h por chuva","M004 em falta","Foto no drive"],
 ["DO03","2026-07-07","OB01","L07","EQ03","Bom","Forro de gesso",95,"-","-","-"]]
ws=add_sheet("5_fat_DiarioObra",C_OPS)
add_table(ws,"fat_DiarioObra",["DiarioID","Data","ObraID","LocalID","EquipeID","Clima","ServicosExec","QtdeExec","Problemas","MaterialFaltante","Ocorrencias"],
 diario,hdr_color=C_OPS,widths=[9,11,8,8,9,12,22,10,22,16,16],title="Diario de Obra")

# =====================================================================
# CAMADA 6 - ANALISE (calc + dashboard + linha de balanco)
# =====================================================================
dg=add_sheet("6_calc_Graficos",C_ANA)
dg.cell(row=2,column=2,value="Mes"); dg.cell(row=2,column=3,value="Fisico Previsto %")
dg.cell(row=2,column=4,value="Fisico Realizado %"); dg.cell(row=2,column=5,value="Financ. Previsto")
dg.cell(row=2,column=6,value="Financ. Realizado")
meses=["Jul/25","Ago/25","Set/25","Out/25","Nov/25","Dez/25","Jan/26","Fev/26","Mar/26","Abr/26","Mai/26","Jun/26","Jul/26"]
fisp=[6,13,22,33,45,57,68,78,86,92,96,99,100]
fisr=[5,11,19,29,41,53,63,72,80,None,None,None,None]
VAL=3000000
for i,m in enumerate(meses):
    rr=3+i
    dg.cell(row=rr,column=2,value=m); dg.cell(row=rr,column=3,value=fisp[i])
    if fisr[i] is not None: dg.cell(row=rr,column=4,value=fisr[i])
    dg.cell(row=rr,column=5,value=round(VAL*fisp[i]/100))
    if fisr[i] is not None: dg.cell(row=rr,column=6,value=round(VAL*fisr[i]/100))
dcs=[("D03","ALV"),("D05","REB"),("D06","CON"),("D09","CER"),("D10","GES"),("D11","PIS"),("D12","PIN"),("D14","FAC")]
dg.cell(row=2,column=8,value="DiscID"); dg.cell(row=2,column=9,value="Disciplina")
dg.cell(row=2,column=10,value="Custo Previsto"); dg.cell(row=2,column=11,value="Custo Realizado")
for i,(did,_) in enumerate(dcs):
    rr=3+i
    dg.cell(row=rr,column=8,value=did)
    dg.cell(row=rr,column=9,value=f'=IFERROR(INDEX(dim_Disciplina[Nome],MATCH(H{rr},dim_Disciplina[DisciplinaID],0)),"")')
    dg.cell(row=rr,column=10,value=f'=SUMIFS(fat_PlanExecutivo[CustoTotalPrev],fat_PlanExecutivo[Disciplina],H{rr})')
    dg.cell(row=rr,column=11,value=f'=SUMIFS(fat_Medicao[CustoReal],fat_Medicao[Disciplina],H{rr})')
    dg.cell(row=rr,column=10).number_format='"R$" #,##0'; dg.cell(row=rr,column=11).number_format='"R$" #,##0'
efs=["ALV","REB","CON","CER","GES","PIS","PI1","P2","FAC"]
dg.cell(row=2,column=13,value="ServID"); dg.cell(row=2,column=14,value="Servico"); dg.cell(row=2,column=15,value="Eficiencia")
for i,s in enumerate(efs):
    rr=3+i
    dg.cell(row=rr,column=13,value=s)
    dg.cell(row=rr,column=14,value=f'=IFERROR(INDEX(dim_Servico[Nome],MATCH(M{rr},dim_Servico[ServicoID],0)),M{rr})')
    dg.cell(row=rr,column=15,value=f'=IFERROR(SUMIFS(fat_Medicao[QtdeExecutada],fat_Medicao[ServicoID],M{rr})/SUMIFS(fat_Medicao[QtdePrevista],fat_Medicao[ServicoID],M{rr}),0)')
    dg.cell(row=rr,column=15).number_format='0%'
for col in ["B","C","D","E","F","G","H","I","J","K","L","M","N","O"]:
    dg.column_dimensions[col].width=15
for coltup in [(2,6),(8,11),(13,15)]:
    for c in range(coltup[0],coltup[1]+1):
        dg.cell(row=2,column=c).font=Font(bold=True,color=WHITE)
        dg.cell(row=2,column=c).fill=PatternFill("solid",fgColor=C_ANA)

db=add_sheet("6_Dashboard","0E7C66")
db.sheet_view.showGridLines=False
db.cell(row=2,column=2,value="DASHBOARD EXECUTIVO - Residencial Demo").font=Font(bold=True,size=18,color=C_HDR)
db.cell(row=3,column=2,value="Contrato CT01 - escopo: Alvenaria, reboco, contrapiso, gesso, revestimento, pintura, fachada").font=Font(size=11,color="6B7A87")
kpis=[("Avanco fisico medio",'=IFERROR(AVERAGE(fat_Medicao[Avanco]),0)','0%'),
 ("Servicos na semana",'=COUNTA(fat_PlanSemanal[ServicoID])','0'),
 ("Horas-homem (semana)",'=SUM(fat_PlanSemanal[HorasNecess])','#,##0'),
 ("Solicitacoes de compra",'=COUNTA(fat_SolicitacaoCompra[MaterialID])','0'),
 ("Compras emergenciais",'=COUNTIFS(fat_SolicitacaoCompra[Urgencia],"Emergencial")','0'),
 ("Servicos abaixo da meta",'=COUNTIFS(fat_Medicao[Avanco],"<0.95")','0'),
 ("Custo realizado acum.",'=SUM(fat_Medicao[CustoReal])','"R$" #,##0'),
 ("Custo previsto total",'=SUM(fat_PlanExecutivo[CustoTotalPrev])','"R$" #,##0')]
start=5
for i,(lab,frm,nf) in enumerate(kpis):
    rowb=start+(i//4)*3; colb=2+(i%4)*3
    lc=db.cell(row=rowb,column=colb,value=lab); lc.font=Font(bold=True,size=10,color="42566B")
    lc.fill=PatternFill("solid",fgColor="EAF0F5"); lc.alignment=Alignment(horizontal="center")
    vc=db.cell(row=rowb+1,column=colb,value=frm); vc.number_format=nf
    vc.font=Font(bold=True,size=20,color=C_ANA); vc.alignment=Alignment(horizontal="center")
    vc.fill=PatternFill("solid",fgColor="FFFFFF")
    for rr in (rowb,rowb+1):
        for cc in range(colb,colb+2): db.cell(row=rr,column=cc).border=BORDER
    db.merge_cells(start_row=rowb,start_column=colb,end_row=rowb,end_column=colb+1)
    db.merge_cells(start_row=rowb+1,start_column=colb,end_row=rowb+1,end_column=colb+1)
for c in range(2,14): db.column_dimensions[get_column_letter(c)].width=13

ch1=LineChart(); ch1.title="Curva S - Avanco Fisico (Previsto x Realizado)"; ch1.height=8; ch1.width=16
d1=Reference(dg,min_col=3,max_col=4,min_row=2,max_row=15)
c1=Reference(dg,min_col=2,min_row=3,max_row=15)
ch1.add_data(d1,titles_from_data=True); ch1.set_categories(c1); ch1.y_axis.title="% acumulado"
db.add_chart(ch1,"B12")
ch2=BarChart(); ch2.type="col"; ch2.title="Custo por disciplina (Previsto x Realizado)"; ch2.height=8; ch2.width=16
d2=Reference(dg,min_col=10,max_col=11,min_row=2,max_row=10)
c2=Reference(dg,min_col=9,min_row=3,max_row=10)
ch2.add_data(d2,titles_from_data=True); ch2.set_categories(c2); ch2.y_axis.title="R$"
db.add_chart(ch2,"J12")
ch3=BarChart(); ch3.type="col"; ch3.title="Eficiencia por servico (Executado / Previsto)"; ch3.height=8; ch3.width=16
d3=Reference(dg,min_col=15,max_col=15,min_row=2,max_row=11)
c3=Reference(dg,min_col=14,min_row=3,max_row=11)
ch3.add_data(d3,titles_from_data=True); ch3.set_categories(c3); ch3.y_axis.title="%"
db.add_chart(ch3,"B29")

lb=add_sheet("6_LinhaBalanco","0E7C66"); lb.sheet_view.showGridLines=False
lb.cell(row=2,column=2,value="LINHA DE BALANCO - % de avanco por servico x frente").font=Font(bold=True,size=14,color=C_HDR)
servs_lb=["ALV","REB","CON","CER","GES","PIS","PI1"]
locs_lb=[("L04","Tipo 3"),("L05","Tipo 2"),("L06","Tipo 1")]
hr=4
lb.cell(row=hr,column=2,value="Servico").font=Font(bold=True,color=WHITE)
lb.cell(row=hr,column=2).fill=PatternFill("solid",fgColor=C_HDR)
for j,(lid,lname) in enumerate(locs_lb):
    cc=lb.cell(row=hr,column=3+j,value=lname); cc.font=Font(bold=True,color=WHITE)
    cc.fill=PatternFill("solid",fgColor=C_HDR); cc.alignment=Alignment(horizontal="center")
for i,s in enumerate(servs_lb):
    rr=hr+1+i
    nm=lb.cell(row=rr,column=2,value=f'=IFERROR(INDEX(dim_Servico[Nome],MATCH("{s}",dim_Servico[ServicoID],0)),"{s}")')
    nm.font=Font(bold=True)
    for j,(lid,_) in enumerate(locs_lb):
        cell=lb.cell(row=rr,column=3+j,
          value=f'=IFERROR(SUMIFS(fat_Medicao[QtdeExecutada],fat_Medicao[ServicoID],"{s}",fat_Medicao[LocalID],"{lid}")/SUMIFS(fat_Medicao[QtdePrevista],fat_Medicao[ServicoID],"{s}",fat_Medicao[LocalID],"{lid}"),"")')
        cell.number_format='0%'; cell.alignment=Alignment(horizontal="center"); cell.border=BORDER
lb.column_dimensions['B'].width=30
for j in range(len(locs_lb)): lb.column_dimensions[get_column_letter(3+j)].width=12
rng=f"C{hr+1}:{get_column_letter(2+len(locs_lb))}{hr+len(servs_lb)}"
lb.conditional_formatting.add(rng,ColorScaleRule(start_type="num",start_value=0,start_color="F8696B",
 mid_type="num",mid_value=0.5,mid_color="FFEB84",end_type="num",end_value=1,end_color="63BE7B"))

def add_dv(sheet,col,formula,fr,lr=400):
    dv=DataValidation(type="list",formula1=formula,allow_blank=True); dv.add(f"{col}{fr}:{col}{lr}")
    wb[sheet].add_data_validation(dv)
add_dv("3_rel_EscopoContratado","F",'"S,N"',3)
add_dv("2_lib_RUP","E",'"TCPO,SINAPI,CYPE,IVE,BEDEC"',3)
add_dv("5_fat_Medicao","J",'"Chuva,Falta de material,Equipamento,Retrabalho,Equipe reduzida,Outro"',3)

wb.save(XLSX); print("XLSX ok")
OLD="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
NEW="application/vnd.ms-excel.sheet.macroEnabled.main+xml"
try:
    if os.path.exists(XLSM): os.remove(XLSM)
    target=XLSM
except PermissionError:
    target=os.path.join(OUT_DIR,"ERP_Obras_ERIGE_v2.xlsm")
    if os.path.exists(target): os.remove(target)
with zipfile.ZipFile(XLSX,"r") as zin, zipfile.ZipFile(target,"w",zipfile.ZIP_DEFLATED) as zout:
    for it in zin.namelist():
        data=zin.read(it)
        if it=="[Content_Types].xml": data=data.replace(OLD.encode(),NEW.encode())
        zout.writestr(it,data)
os.remove(XLSX); print("XLSM salvo:",target)
