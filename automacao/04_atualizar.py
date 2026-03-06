import os
import win32com.client as win32

# =====================================================================
# CONFIGURAÇÕES DE CAMINHO DINÂMICO
# =====================================================================
# Identifica a pasta 'automacao' onde o script está
CAMINHO_ATUAL = os.path.dirname(os.path.abspath(__file__)) 
# Sobe um nível para a raiz 'automação_agendamento'
RAIZ = os.path.dirname(CAMINHO_ATUAL) 

# Caminho exato da planilha mestra
PASTA_AGENDAMENTO = os.path.join(RAIZ, "Agendamento")
PLANILHA_MESTRA = os.path.join(PASTA_AGENDAMENTO, "ENTREGA E AGENDAMENTO DE PEDIDOS - ED00.xlsm")

def atualizar_planilha_mestra():
    if not os.path.exists(PLANILHA_MESTRA):
        print(f"❌ Erro: Planilha não encontrada em: {PLANILHA_MESTRA}")
        return

    print("🚀 Iniciando atualização das conexões (em segundo plano)...")
    excel = None
    
    try:
        # 1. Abre o Excel de forma invisível
        excel = win32.DispatchEx('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False 
        
        # 2. Abre a planilha mestra
        wb = excel.Workbooks.Open(PLANILHA_MESTRA)
        
        # 3. Configura cada conexão para esperar o Python (Desativa segundo plano)
        print("⏳ Sincronizando com o banco de dados/sistema...")
        for conn in wb.Connections:
            try:
                # Tenta desativar atualização em segundo plano para OLEDB ou ODBC
                conn.OLEDBConnection.BackgroundQuery = False
            except:
                try:
                    conn.ModelConnection.BackgroundQuery = False
                except:
                    pass

        # 4. Executa o "Atualizar Tudo"
        wb.RefreshAll()
        
        # 5. Garante que todas as consultas assíncronas terminaram
        excel.CalculateUntilAsyncQueriesDone()
        
        # 6. Salva as alterações e FECHA o arquivo
        print("💾 Salvando e fechando planilha...")
        wb.Save()
        wb.Close()
        print("✅ Dados atualizados com sucesso!")

    except Exception as e:
        print(f"❌ Erro durante a atualização: {e}")
    
    finally:
        # 7. ENCERRA o processo do Excel para liberar a memória e o arquivo
        if excel:
            excel.Quit()
            print("🚪 Processo do Excel encerrado.")
        print("-" * 50)

if __name__ == "__main__":
    atualizar_planilha_mestra()