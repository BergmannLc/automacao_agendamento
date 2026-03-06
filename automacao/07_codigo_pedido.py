import os
import win32com.client as win32
from datetime import date

# CONFIGURAÇÕES DE CAMINHO
PASTA_AGENDAMENTO = r"Z:\Logistica\automação_agendamento\Agendamento"
PASTA_DERIVADOS = r"Z:\Logistica\automação_agendamento\Derivados"

ARQUIVO_CLoud = os.path.join(PASTA_AGENDAMENTO, "Relação de Entregas - CLoud.xls")
ARQUIVO_MESTRE = os.path.join(PASTA_AGENDAMENTO, "ENTREGA E AGENDAMENTO DE PEDIDOS - ED00.xlsm")
ARQUIVO_FILTRADO = os.path.join(PASTA_DERIVADOS, "Recolhimento Filtrado.xlsx")

def buscar_pedido_por_valor_proximo():
    excel = None
    try:
        try:
            excel = win32.GetActiveObject("Excel.Application")
        except:
            excel = win32.Dispatch("Excel.Application")

        excel.Visible = True
        excel.DisplayAlerts = False 

        # 1. PREPARAÇÃO DA CLOUD
        print(f"📂 Abrindo e atualizando data na CLoud...")
        wb_cloud = excel.Workbooks.Open(ARQUIVO_CLoud)
        ws_cloud = wb_cloud.Worksheets(1)
        
        data_hoje = date.today().strftime("%d/%m/%Y")
        ws_cloud.Cells(1, 4).Value = data_hoje  # Muda Data na Coluna D Linha 1
        
        print(f"🔄 Executando macro 'Atugeral'...")
        try:
            excel.Run("Atugeral")
        except Exception as e:
            print(f"⚠️ Erro na Macro: {e}. Verifique se a janela de Parâmetro apareceu.")

        # 2. ABERTURA DO MESTRE
        print(f"📂 Abrindo Mestre...")
        wb_mestre = excel.Workbooks.Open(ARQUIVO_MESTRE)
        ws_mestre = wb_mestre.ActiveSheet

        # Determina o alcance dos dados
        u_mestre = ws_mestre.Cells(ws_mestre.Rows.Count, "B").End(-4162).Row # Coluna B (Sold)
        u_cloud = ws_cloud.Cells(ws_cloud.Rows.Count, "A").End(-4162).Row  # Coluna A (Sold/Código)

        print(f"🔎 Iniciando busca inteligente por valor próximo em {u_mestre - 1} linhas...")

        # 3. LÓGICA DE COMPARAÇÃO
        for i in range(2, u_mestre + 1):
            sold_mestre = ws_mestre.Cells(i, 2).Value # Coluna B
            valor_mestre = ws_mestre.Cells(i, 9).Value # Coluna I (Valor Pedido)
            
            if not sold_mestre or not valor_mestre:
                continue

            melhor_pedido = None
            menor_diferenca = float('inf')

            # Percorre a CLoud buscando o Sold e comparando o valor
            for j in range(2, u_cloud + 1):
                sold_cloud = ws_cloud.Cells(j, 1).Value # Coluna A
                
                if str(sold_cloud) == str(sold_mestre):
                    valor_cloud = ws_cloud.Cells(j, 10).Value # Coluna J
                    
                    try:
                        dif = abs(float(valor_cloud) - float(valor_mestre))
                        if dif < menor_diferenca:
                            menor_diferenca = dif
                            melhor_pedido = ws_cloud.Cells(j, 7).Value # Coluna G (Pedido)
                    except:
                        continue
            
            # Cola o resultado no Mestre
            if melhor_pedido:
                ws_mestre.Cells(i, 8).Value = melhor_pedido # Coluna H

        wb_mestre.Save()
        print("✅ Processo concluído com sucesso!")

    except Exception as e:
        print(f"❌ Erro: {e}")
    finally:
        print("🏁 Fim da execução.")

if __name__ == "__main__":
    buscar_pedido_por_valor_proximo()