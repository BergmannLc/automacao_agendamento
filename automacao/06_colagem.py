import os
import win32com.client as win32

# =====================================================================
# CONFIGURAÇÕES DE CAMINHO
# =====================================================================
PASTA_DERIVADOS = r"Z:\Logistica\automação_agendamento\Derivados"
PASTA_AGENDAMENTO = r"Z:\Logistica\automação_agendamento\Agendamento"

ARQUIVO_FILTRADO = os.path.join(PASTA_DERIVADOS, "Recolhimento Filtrado.xlsx")
ARQUIVO_MESTRE = os.path.join(PASTA_AGENDAMENTO, "ENTREGA E AGENDAMENTO DE PEDIDOS - ED00.xlsm")

def executar_colagem_segura():
    if not os.path.exists(ARQUIVO_FILTRADO) or not os.path.exists(ARQUIVO_MESTRE):
        print("❌ Erro: Um dos arquivos não foi encontrado.")
        return

    excel = None
    try:
        print("🤖 Iniciando processamento em segundo plano...")
        excel = win32.Dispatch("Excel.Application")
        
        # Agora o Excel fica invisível
        excel.Visible = False  
        excel.DisplayAlerts = False

        # Abre as planilhas
        wb_origem = excel.Workbooks.Open(ARQUIVO_FILTRADO)
        ws_origem = wb_origem.ActiveSheet

        wb_mestre = excel.Workbooks.Open(ARQUIVO_MESTRE)
        ws_mestre = wb_mestre.Worksheets("DIGITADOS")

        # 1. Localiza a última linha preenchida com DADOS na Coluna B
        u_linha_mestre_dados = ws_mestre.Cells(ws_mestre.Rows.Count, "B").End(-4162).Row
        
        # 2. Define o início da colagem: Últimos dados + 2 (Pula os dados e pula a linha preta)
        linha_inicio_colagem = u_linha_mestre_dados + 2
        
        # Localiza última linha na origem
        u_linha_origem = ws_origem.Cells(ws_origem.Rows.Count, "E").End(-4162).Row

        if u_linha_origem < 2:
            print("⚠ Nenhum dado encontrado para colagem.")
            wb_origem.Close(False)
            wb_mestre.Close(False)
            return

        print(f"📌 Últimos dados em: {u_linha_mestre_dados}. Preparando colagem na linha: {linha_inicio_colagem}")

        # Loop de colagem
        for i in range(2, u_linha_origem + 1):
            nova_linha = linha_inicio_colagem + (i - 2)
            
            # Colagem dos dados (Garantindo formato numérico onde solicitado)
            ws_mestre.Cells(nova_linha, 2).Value = ws_origem.Cells(i, 5).Value
            ws_mestre.Cells(nova_linha, 4).Value = ws_origem.Cells(i, 6).Value
            
            setor_val = ws_origem.Cells(i, 4).Value
            if setor_val is not None:
                try:
                    ws_mestre.Cells(nova_linha, 6).Value = int(float(setor_val))
                except:
                    ws_mestre.Cells(nova_linha, 6).Value = setor_val
            
            ws_mestre.Cells(nova_linha, 9).Value = ws_origem.Cells(i, 7).Value
            ws_mestre.Cells(nova_linha, 10).Value = ws_origem.Cells(i, 8).Value
            ws_mestre.Cells(nova_linha, 1).Value = ws_origem.Cells(i, 3).Value

        print(f"✅ Sucesso! Dados processados até a linha {nova_linha}.")
        
        # Salva e fecha antes de encerrar o Excel
        wb_mestre.Save()
        wb_mestre.Close()
        wb_origem.Close(False)
        print("💾 Alterações salvas e arquivos liberados.")

    except Exception as e:
        print(f"❌ Erro no processo: {e}")
    finally:
        if excel:
            # Encerra o processo do Excel para você poder abrir o arquivo manualmente
            excel.Quit()
            print("門 Processo do Excel encerrado com sucesso.")

if __name__ == "__main__":
    executar_colagem_segura()