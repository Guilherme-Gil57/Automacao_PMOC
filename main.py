import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches 
import pandas as pd
import numpy as np
import tkinter as tk
from datetime import datetime
from docx import Document

#função para passar o sheet para pd.DataFrame
def gsheets_to_pandas(id:str, wsname:str):
    url = 'https://docs.google.com/spreadsheets/d/{0}/gviz/tq?tqx=out:csv&sheet={1}'.format(id, wsname)
    table = pd.read_csv(url, index_col=False)
    table = table.fillna('')
    return table

def insert () -> dict:
    pmoc = {}
    for i in range(len(modelo_real)):
        pmoc[modelo_real[i]] = int(qtd_mod_real[i])
    return pmoc

def search(table: pd.DataFrame) -> pd.DataFrame:
    df = pd.DataFrame()
    dic = insert()
    for keys, values in dic.items():
        df_concat = pd.concat([table.loc[table['Modelo'] == keys]]*values, ignore_index = True)
        df = pd.concat([df,df_concat],ignore_index=True)
    return df

def merge14cell(a,b,c,d,e,f,g,h,i,j,k,l,m,n):
    A = merge6cell(a,b,c,d,e,f).merge(merge6cell(g,h,i,j,k,l))
    B = m.merge(n)
    C = A.merge(B)
    return C

def merge12cell(a,b,c,d,e,f,g,h,i,j,k,l):
    A = merge6cell(a,b,c,d,e,f).merge(merge6cell(g,h,i,j,k,l)) 
    return A
    
def merge6cell(a,b,c,d,e,f):
    A = merge3cell(a,b,c).merge(merge3cell(d,e,f))
    return A

def merge3cell(a,b,c):
    A = a.merge(b)
    B = A.merge(c)
    return B

def merge4cell(a,b,c,d):
    A = a.merge(b)
    C = A.merge(c)
    C.merge(d)

table = gsheets_to_pandas('Sheet_code', 'Name_of_Sheet')
modelo_real = np.array([])
qtd_mod_real = np.array([])
def obter_input():
    global modelo_real, qtd_mod_real
    if (table == modelo.get()).any().any():
        Spa_4["text"]="Adicionado com sucesso!"
        modelo_real = np.append(modelo_real,modelo.get())
        qtd_mod_real = np.append(qtd_mod_real,qtd_mod.get())
    else:
        Spa_4["text"]="Modelo não encontrado!"

def limpar_caixa():
    modelo.delete(0, tk.END)
    qtd_mod.delete(0, tk.END)

def auxiliar():
    obter_input()
    limpar_caixa()

def new_window():
    janela.withdraw()

    janela_2 = tk.Toplevel()

    janela_2.configure(bg="#F35829")

    janela_2.geometry("400x220")
    janela_2.title("Código do PMOC - Precisão Engenharia")

    Spa_5 = tk.Label(janela_2,text="Montando documento...",fg="#FFFFFF",bg="#F35829")
    Spa_5.place(x=135,y=150)

#Janela de visualização:

janela = tk.Tk()

janela.configure(bg="#F35829")

janela.geometry("400x220")
janela.title("Código do PMOC - Precisão Engenharia")

txt_model = tk.Label(janela,text="Digite os modelos:",bg="#F35829",fg="#FFFFFF")
txt_model.place(x=80,y=50)

txt_qtd = tk.Label(janela,text="Digite a quantidade:",bg="#F35829",fg="#FFFFFF")
txt_qtd.place(x=220,y=50)

Spa_4 = tk.Label(janela,text="",fg="#FFFFFF",bg="#F35829")
Spa_4.place(x=135,y=150)

modelo = tk.Entry(janela)
modelo.place(x=70,y=75)

qtd_mod = tk.Entry(janela)
qtd_mod.place(x=214,y=75)

button = tk.Button(janela, text="Requerir",fg="#FFFFFF",bg="#F35829",command=auxiliar)
button.place(x=177,y=115)

janela.mainloop()
#Importação dos dados requeridos do google sheet:

new_table = search(table)

#Formatação do documento:

doc = docx.Document() 

doc.add_picture('Logo_precisao.png', width=Inches(6), height=Inches(1.5))

doc.add_paragraph('')

paragraph = doc.add_paragraph()
(paragraph.add_run('PLANO DE MANUNTENÇÃO, OPERAÇÃO E CONTROLE')).bold = True
paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
doc.add_paragraph('')

#Banco de dados e modelos:

data_indentificacao = (
    ('Nome (Edifício/Entidade):','','',''),
    ('Endereço completo:','','','Nº:'),
    ('Complemento:','Bairro:','Cidade:','UF:'),
    ('Telefone:','','Fax:',''),
)

data_responsavel = (
    ('Nome/Razão Social:','CIC/CGC:'),
    ('Registro no Conselho de Classe:','ART:'),
)

data_proprietario = (
    ('Nome/Razão Social: ','CNPJ:'),
    ('Endereço completo: ','Tel./Fax/Endereço Eletrônico:'),
)

data_ambientes = (
    ('Local','Nº de Ocupantes','','Identificação do Ambiente ou Conjunto de Ambientes','Área climatizada total (m²)',"Carga Térmica Total (BTU's)"),
    ('','Fixos','Flutuantes','','',''),
)

#Tabela de identificação do ambiente:

table_indentificacao = doc.add_table(rows=5, cols=4)
table_indentificacao.style = 'Table Grid'

table_indentificacao.cell(0,0).text = '1 - Identificação do Ambiente ou Conjunto de Ambientes'

for i in range (4):
    table_indentificacao.cell(i+1,0).text = data_indentificacao[(i)][0]
  
for i in range (3):
    table_indentificacao.cell(3,i+1).text = data_indentificacao[2][i+1]

table_indentificacao.cell(4,2).text = data_indentificacao[3][2]
table_indentificacao.cell(2,2).text = data_indentificacao[1][3]

doc.add_paragraph('')

#Tabela de identificação nossa:

table_proprietario = doc.add_table(rows=3, cols=2) 
table_proprietario.style = 'Table Grid'

table_proprietario.cell(0,0).text = '2 - Identificação do (X) Proprietário, ( ) Locatário ou ( ) Preposto:'

table_proprietario.cell(1,0).text = data_proprietario[0][0]
table_proprietario.cell(2,0).text = data_proprietario[1][0]
table_proprietario.cell(1,1).text = data_proprietario[0][1]
table_proprietario.cell(2,1).text = data_proprietario[1][1]

doc.add_paragraph('')

#Tabela de identificação do responsável técnico:

table_responsavel = doc.add_table(rows=3, cols=2) 
table_responsavel.style = 'Table Grid'

table_responsavel.cell(0,0).text = '3 - Identificação do Responsável Técnico:'

table_responsavel.cell(1,0).text = data_responsavel[0][0]
table_responsavel.cell(2,0).text = data_responsavel[1][0]
table_responsavel.cell(1,1).text = data_responsavel[0][1]
table_responsavel.cell(2,1).text = data_responsavel[1][1]

doc.add_paragraph('')

#Tabela de Relação dos Ambientes Climatizados:

table_ambientes = doc.add_table(rows=6, cols=6) 
table_ambientes.style = 'Table Grid'

table_ambientes.cell(0,0).text = '4 - Relação dos Ambientes Climatizados:'

table_ambientes.cell(1,0).text = data_ambientes[0][0]
table_ambientes.cell(1,1).text = data_ambientes[0][1]
  
for i in range (3):
    table_ambientes.cell(1,i+3).text = data_ambientes[0][i+3]

table_ambientes.cell(2,1).text = data_ambientes[1][1]
table_ambientes.cell(2,2).text = data_ambientes[1][2]

doc.add_paragraph('')

#Auxilio da formatação das tabelas:

merge6cell(table_ambientes.cell(0,0),table_ambientes.cell(0,1),table_ambientes.cell(0,2),table_ambientes.cell(0,3),table_ambientes.cell(0,4),table_ambientes.cell(0,5))
table_ambientes.cell(1,0).merge(table_ambientes.cell(2,0))
table_ambientes.cell(1,1).merge(table_ambientes.cell(1,2))
table_responsavel.cell(0,0).merge(table_responsavel.cell(0,1))
table_proprietario.cell(0,0).merge(table_proprietario.cell(0,1))
table_indentificacao.cell(4,0).merge(table_indentificacao.cell(4,1))
table_indentificacao.cell(4,2).merge(table_indentificacao.cell(4,3))
table_indentificacao.cell(2,0).merge(table_indentificacao.cell(2,1))
table_indentificacao.cell(2,2).merge(table_indentificacao.cell(2,3))

for i in range (3):
    table_ambientes.cell(1,i+3).merge(table_ambientes.cell(2,i+3))

for i in range(2):
    a = table_indentificacao.cell(i,0) 
    b = table_indentificacao.cell(i,1)
    c = table_indentificacao.cell(i,2)
    d = table_indentificacao.cell(i,3)
    merge4cell(a,b,c,d)

#Tabela de legenda:

data_legenda = (
                ('J: Janeiro','F: Fevereiro','M: Março','A: Abril'),
                ('M: Maio','J: Junho','J: Julho','A: Agosto'),
                ('S: Setembro','O: Outrubro','N: Novembro','D: Dezembro'))

table_legenda = doc.add_table(rows=8, cols=4) 
table_legenda.style = 'Table Grid'

table_legenda.cell(0,0).text = '5 - Legenda:'
table_legenda.cell(1,0).text = 'Periodicidade:'
table_legenda.cell(2,0).text = 'M: Mensal'
table_legenda.cell(2,2).text = 'T: Trimestral'
table_legenda.cell(3,0).text = 'S: Semestral'
table_legenda.cell(3,2).text = 'Q: Quinzenal'
table_legenda.cell(4,0).text = 'Meses:'

for i in range(3):
    for k in range(4):
        table_legenda.cell(i+5,k).text = data_legenda[i][k]

merge4cell(table_legenda.cell(0,0),table_legenda.cell(0,1),table_legenda.cell(0,2),table_legenda.cell(0,3))
merge4cell(table_legenda.cell(1,0),table_legenda.cell(1,1),table_legenda.cell(1,2),table_legenda.cell(1,3))
merge4cell(table_legenda.cell(4,0),table_legenda.cell(4,1),table_legenda.cell(4,2),table_legenda.cell(4,3))
table_legenda.cell(2,0).merge(table_legenda.cell(2,1))
table_legenda.cell(2,2).merge(table_legenda.cell(2,3))
table_legenda.cell(3,0).merge(table_legenda.cell(3,1))
table_legenda.cell(3,2).merge(table_legenda.cell(3,3))

for i in range(7):
    for k in range(4):
        for paragraph in table_legenda.cell(i+1,k).paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_paragraph('')

#Tabela de controle de manutenção:

table_controle = doc.add_table(rows=14, cols=3) 
table_controle.style = 'Table Grid'

table_controle.cell(0,0).text = '6 - Controle de manutenção:'
table_controle.cell(1,0).text = 'Data:'
table_controle.cell(1,1).text = 'Técnico:'
table_controle.cell(1,2).text = 'Visto:'

(table_controle.cell(0,0).merge(table_controle.cell(0,1))).merge(table_controle.cell(0,2))

for i in range(3):
    for paragraph in table_controle.cell(1,i).paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_paragraph('')

#Tabela de Plano de Manutenção e Controle:

data_atual = datetime.now()
mes_atual = data_atual.month

mes = {1:'J',2:'F',3:'M',4:'A',5:'M',6:'J',7:'J',8:'A',9:'S',10:'O',11:'N',12:'D'}
mes_corrigido_num = np.empty(12, dtype=object)
mes_corrigido = np.empty(12, dtype=object)
for i in range (12):
    mes_corrigido_num[i] = mes_atual + i
    if mes_corrigido_num[i]>12:
        mes_corrigido_num[i] = mes_atual + i - 12

mes_corrigido_num = mes_corrigido_num.astype(int)

for i in range (12):
    mes_corrigido[i] = mes[mes_corrigido_num[i]]

for i in range(len(new_table)):
    data = (
        ('a) Condicionador de Ar (do tipo "expansão direta" e "água gelada")','','','','','','','','','','','','',new_table.loc[i,'Modelo']+'/Lugar'), 
        ('Periodicidade','Descrição da atividade','Mês que foi realizada a manutenção','','','','','','','','','','',''), 
        ('','',mes_corrigido[0],mes_corrigido[1],mes_corrigido[2],mes_corrigido[3],mes_corrigido[4],mes_corrigido[5],mes_corrigido[6],mes_corrigido[7],mes_corrigido[8],mes_corrigido[9],mes_corrigido[10],mes_corrigido[11]),
        (new_table.loc[i,'Verificar e eliminar sujeira, danos e corrosão no gabinete, na moldura da serpentina e na bandeja'],'Verificar e eliminar sujeira, danos e corrosão no gabinete, na moldura da serpentina e na bandeja;','','','','','','','','','','','',''),
        (new_table.loc[i,'Limpar as serpentinas e bandejas'],'Limpar as serpentinas e bandejas;','','','','','','','','','','','',''),
        (new_table.loc[i,'Verificar a operação de drenagem de água da bandeja'],'Verificar a operação de drenagem de água da bandeja;','','','','','','','','','','','',''),
        (new_table.loc[i,'Lavar as bandejas e serpentinas com remoção do biofilme (lodo), sem o uso de produtos desengraxantes e corrosivos'],'Lavar as bandejas e serpentinas com remoção do biofilme (lodo), sem o uso de produtos desengraxantes e corrosivos;','','','','','','','','','','','',''),
        (new_table.loc[i,'Verificar a operação dos controles de vazão'],'Verificar a operação dos controles de vazão;','','','','','','','','','','','',''),
        (new_table.loc[i,'Verificar o estado de conservação do isolamento termoacústico'],'Verificar o estado de conservação do isolamento termoacústico;','','','','','','','','','','','',''),
        (new_table.loc[i,'Verificar a vedação dos painéis de fechamento do gabinete'],'Verificar a vedação dos painéis de fechamento do gabinete;','','','','','','','','','','','',''),
        (new_table.loc[i,'Verificar a tensão das correias para evitar o escorregamento'],'Verificar a tensão das correias para evitar o escorregamento;','','','','','','','','','','','',''),
        (new_table.loc[i,'Limpar o gabinete do condicionador e ventiladores (carcaça e rotor)'],'Limpar o gabinete do condicionador e ventiladores (carcaça e rotor).','','','','','','','','','','','',''),
        ('Filtros de ar (secos)','','','','','','','','','','','','',''),
        (new_table.loc[i,'sVerificar e eliminar sujeira, danos e corrosão'],'Verificar e eliminar sujeira, danos e corrosão;','','','','','','','','','','','',''),
        (new_table.loc[i,'sMedir o diferencial de pressão'],'Medir o diferencial de pressão;','','','','','','','','','','','',''),
        (new_table.loc[i,'sVerificar e eliminar as frestas dos filtros'],'Verificar e eliminar as frestas dos filtros;','','','','','','','','','','','',''),
        (new_table.loc[i,'sPeriodicidade da informação variável'],new_table.loc[i,'Informação variável'],'','','','','','','','','','','',''),
        ('Filtros de ar (embebidos em óleo)','','','','','','','','','','','','',''),
        (new_table.loc[i,'oVerificar e eliminar sujeira, danos e corrosão'],'Verificar e eliminar sujeira, danos e corrosão;','','','','','','','','','','','',''),
        (new_table.loc[i,'oMedir o diferencial de pressão'],'Medir o diferencial de pressão;','','','','','','','','','','','',''),
        (new_table.loc[i,'oVerificar e eliminar as frestas dos filtros'],'Verificar e eliminar as frestas dos filtros;','','','','','','','','','','','',''),
        (new_table.loc[i,'Lavar o filtro com produto desengraxante e inodoro'],'Lavar o filtro com produto desengraxante e inodoro;','','','','','','','','','','','',''),
        (new_table.loc[i,'Pulverizar com óleo (inodoro) e escorrer, mantendo uma fina película de óleo'],'Pulverizar com óleo (inodoro) e escorrer, mantendo uma fina película de óleo.','','','','','','','','','','','',''),
        (new_table.loc[i,'Informação variável'],'','','','','','','','','','','','',''),
        (new_table.loc[i,'Informações adicionais sobre a máquina'],'','','','','','','','','','','','',''),
    ) 
    table = doc.add_table(rows=27, cols=14) 
    table.style = 'Table Grid'

    table.cell(0,0).text = f'{i+7} - Plano de Manutenção e Controle:'
  
    for i in range (3):
        table.cell(3,i).text = data[1][i]
     
    for i in range (12):
        table.cell(4,i+2).text = data[2][i+2]

    table.cell(1,0).text = data[0][0]
    table.cell(2,0).text = data[0][13]

    for i in range (9):
        table.cell(i+5,0).text = data[i+3][0]
        table.cell(i+5,1).text = data[i+3][1]

    table.cell(14,0).text = data[12][0]

    for i in range (4):
        table.cell(i+15,0).text = data[i+13][0]
        table.cell(i+15,1).text = data[i+13][1]

    table.cell(19,0).text = data[17][0]

    for i in range (5):
        table.cell(i+20,0).text = data[i+18][0]
        table.cell(i+20,1).text = data[i+18][1]

    table.cell(25,0).text = f'Observação sobre os filtros: {data[23][0]}'
    table.cell(26,0).text = f'Informações adicionais: {data[24][0]}'

    doc.add_paragraph('')

    merge14cell(table.cell(0,0),table.cell(0,1),table.cell(0,2),table.cell(0,3),table.cell(0,4),table.cell(0,5),table.cell(0,6),table.cell(0,7),table.cell(0,8),table.cell(0,9),table.cell(0,10),table.cell(0,11),table.cell(0,12),table.cell(0,13))
    merge14cell(table.cell(1,0),table.cell(1,1),table.cell(1,2),table.cell(1,3),table.cell(1,4),table.cell(1,5),table.cell(1,6),table.cell(1,7),table.cell(1,8),table.cell(1,9),table.cell(1,10),table.cell(1,11),table.cell(1,12),table.cell(1,13))
    merge14cell(table.cell(2,0),table.cell(2,1),table.cell(2,2),table.cell(2,3),table.cell(2,4),table.cell(2,5),table.cell(2,6),table.cell(2,7),table.cell(2,8),table.cell(2,9),table.cell(2,10),table.cell(2,11),table.cell(2,12),table.cell(2,13))
    merge14cell(table.cell(14,0),table.cell(14,1),table.cell(14,2),table.cell(14,3),table.cell(14,4),table.cell(14,5),table.cell(14,6),table.cell(14,7),table.cell(14,8),table.cell(14,9),table.cell(14,10),table.cell(14,11),table.cell(14,12),table.cell(14,13))
    merge14cell(table.cell(19,0),table.cell(19,1),table.cell(19,2),table.cell(19,3),table.cell(19,4),table.cell(19,5),table.cell(19,6),table.cell(19,7),table.cell(19,8),table.cell(19,9),table.cell(19,10),table.cell(19,11),table.cell(19,12),table.cell(19,13))
    merge14cell(table.cell(25,0),table.cell(25,1),table.cell(25,2),table.cell(25,3),table.cell(25,4),table.cell(25,5),table.cell(25,6),table.cell(25,7),table.cell(25,8),table.cell(25,9),table.cell(25,10),table.cell(25,11),table.cell(25,12),table.cell(25,13))
    merge14cell(table.cell(26,0),table.cell(26,1),table.cell(26,2),table.cell(26,3),table.cell(26,4),table.cell(26,5),table.cell(26,6),table.cell(26,7),table.cell(26,8),table.cell(26,9),table.cell(26,10),table.cell(26,11),table.cell(26,12),table.cell(26,13))

    merge12cell(table.cell(3,2),table.cell(3,3),table.cell(3,4),table.cell(3,5),table.cell(3,6),table.cell(3,7),table.cell(3,8),table.cell(3,9),table.cell(3,10),table.cell(3,11),table.cell(3,12),table.cell(3,13))
    table.cell(3,0).merge(table.cell(4,0))
    table.cell(3,1).merge(table.cell(4,1))


section = doc.sections.add()
header = section.header
footer = section.footer
header.is_linked_to_previous = True
footer.is_linked_to_previous = True

# Add the watermark image to the header
header.add_picture('path/to/watermark.png', width=docx.shared.Inches(5), height=docx.shared.Inches(3))


doc.save('Rascunho_PMOC.docx')
 