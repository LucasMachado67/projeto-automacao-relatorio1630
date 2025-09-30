#!/usr/bin/env python
# coding: utf-8

# In[1]:


"""
IMPORT win32
serve para que scripts Python interajam com outros aplicativos do Windows que expõem uma Interface de Programação de Aplicativos (API),
como o excel ou outlook
"""
import win32com.client as win32
"""
IMPORT OS
fornece funções para interagir com o sistema operativo do computador,
permitindo realizar tarefas como manipular arquivos e pastas (criar, ler, remover)
"""
import os


# In[2]:


pasta_entrada = r"C:\Relatorio\1630\input"
pasta_saida = r"C:\Relatorio\1630\output"

#Garante que a pasta de saida existe
os.makedirs(pasta_saida, exist_ok=True)

#Inicia o excel em segundo plano
excel = win32.gencache.EnsureDispatch('Excel.Application')
excel.Visible = False


# In[3]:


# pega todos os arquivos .csv na pasta
for arquivo in os.listdir(pasta_entrada):
    if arquivo.endswith(".xlsb"):
        #Junta o nome da pasta (pasta_entrada) com o nome do arquivo (arquivo) para formar o caminho completo até o arquivo de entrada.
        caminho_entrada = os.path.join(pasta_entrada, arquivo)
        #os.path.splitext(arquivo) separa o nome e a extensão.
        #Se o arquivo for meu_arquivo.xlsx, o [0] pega só meu_arquivo.
        #Depois adiciona .xlsb, ficando meu_arquivo.xlsb
        
        #nome_saida = os.path.splitext(arquivo)[0] + ".xlsb"
        
        #Cria o caminho completo onde o arquivo salvo em .xlsb vai ficar
        caminho_saida = os.path.join(pasta_saida, arquivo)

        print(f"Processando:  {arquivo}")

        #Abre o arquivo
        #A variável wb é o arquivo excel inteiro que foi aberto
        wb = excel.Workbooks.Open(caminho_entrada)
        #Pegando as planilhas dentro do arquivo...
        # ws - worksheet - é a planilha que iremos mexer, no caso a primeira
        ws1630 = wb.Sheets(1)
        wsSF4 = wb.Sheets(2)
        wsCFOP = wb.Sheets(3)

        """
            APLICADANDO AS ALTERAÇÕES NA PLANILHA
        """
        #Abrindo 5 colunas no começo
        ws1630.Range("A:E").EntireColumn.Insert()
        #Nomeando as colunas
        ws1630.Cells(1,1).Value = "Gera Financeiro"
        ws1630.Cells(1,2).Value = "SF4"
        ws1630.Cells(1,3).Value = "Tipo CFOP"
        ws1630.Cells(1,4).Value = "STATUS"
        ws1630.Cells(1,5).Value = "Descrição CFOP"

        #Descobre qual a ultima linha da coluna F
        last_row = ws1630.Cells(ws1630.Rows.Count, 6).End(-4162).Row
        # -4162 equivale a xlUp → "Ctrl + ↑"
        
        # Monta o range dinâmico (da linha 2 até a última linha encontrada) e aplica a formula na coluna A
        ws1630.Range(f"A2:A{last_row}").FormulaLocal = "=PROCX(M2;'SF4'!B:B;'SF4'!I:I)"
        #Aplica a formula na coluna B
        ws1630.Range(f"B2:B{last_row}").FormulaLocal = "=PROCX(M2;'SF4'!B:B;'SF4'!AF:AF)"
        #Aplica formula na coluna C
        ws1630.Range(f"C2:C{last_row}").FormulaLocal = "=PROCX(Y2;CFOP!A:A;CFOP!D:D)"
        #Aplica formula na coluna E        
        ws1630.Range(f"E2:E{last_row}").FormulaLocal = "=PROCX(Y2;CFOP!A:A;CFOP!C:C)"

        
        #for celula in range(2, last_row + 1):
        #    valor = str(ws1630.Cells(celula, 9).Value).strip()
        #    if valor in ["NF CANCELADA", "NF INUTILIZADA"]:
        #        ws1630.Cells(celula,4).Value = "CANCELADA"
        #    elif valor not in ["NF CANCELADA", "NF INUTILIZADA"] and str(ws1630.Cells(celula, 73).Value).strip() in ["0",""] and str(ws1630.Cells(celula,8).Value).strip() in ["SPED","CTE"]:
        #        ws1630.Cells(celula,4).Value = "Pendente Autorização"
        #    else:
        #        ws1630.Cells(celula,4).Value = "ATIVA"
                
        #Salva em formato binário
        wb.SaveAs(caminho_saida, FileFormat=50)
        wb.Close(SaveChanges=True)

excel.Quit()


# In[ ]:




