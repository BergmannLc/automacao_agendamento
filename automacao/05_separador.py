import os
import win32com.client as win32

# =====================================================================
# CONFIGURAÇÕES DE CAMINHO DINÂMICO
# =====================================================================
# Identifica a pasta 'automacao'
CAMINHO_ATUAL = os.path.dirname(os.path.abspath(__file__)) 
# Sobe um nível para a raiz 'automação_agendamento'
RAIZ = os.path.dirname(CAMINHO_ATUAL) 

# Caminho da planilha mestra na pasta Agendamento
PASTA_AGENDAMENTO = os.path.join(RAIZ, "Agendamento")
PLANILHA_MESTRA = os.path.join(PASTA_AGENDAMENTO, "ENTREGA E AGENDAMENTO DE PEDIDOS - ED00.xlsm")

def pintar_linha_separadora():
    if not os.path.exists(PLANILHA_MESTRA):
        print(f"❌ Erro: Planilha não encontrada em: {PLANILHA_MESTRA}")
        return

    print("🖌️ Localizando última linha para aplicar o separador preto...")
    excel = None
    
    try:
        # 1. Abre o Excel de forma invisível
        excel = win32.DispatchEx('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        
        # 2. Abre o arquivo e foca na aba correta
        wb = excel.Workbooks.Open(PLANILHA_MESTRA)
        ws = wb.Worksheets("DIGITADOS")

        # 3. Localiza a última linha preenchida na coluna B (SOLD)
        ultima_linha = ws.Cells(ws.Rows.Count, "B").End(-4162).Row # -4162 é o comando xlUp
        linha_preta = ultima_linha + 1

        print(f"📌 Última linha com dados: {ultima_linha}. Pintando a linha {linha_preta}...")

        # 4. Define o intervalo (Colunas A até J) e aplica a cor preta
        intervalo = ws.Range(f"A{linha_preta}:J{linha_preta}")
        intervalo.Interior.Color = 0  # 0 é o código para cor Preta no Excel
        
        # 5. Garante que a linha preta não tenha nenhum texto residual
        intervalo.ClearContents()

        # 6. Salva as alterações e FECHA o arquivo
        print("💾 Salvando e fechando planilha...")
        wb.Save()
        wb.Close()
        print(f"✅ Separador aplicado com sucesso na linha {linha_preta}!")

    except Exception as e:
        print(f"❌ Erro ao aplicar separador: {e}")
    
    finally:
        # 7. ENCERRA o processo do Excel para liberar o arquivo para o próximo script
        if excel:
            excel.Quit()
            print("門 Processo do Excel encerrado.")
        print("-" * 55)

if __name__ == "__main__":
    pintar_linha_separadora()