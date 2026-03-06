import os
import shutil
from datetime import datetime

# =====================================================================
# CONFIGURAÇÕES DE CAMINHO
# =====================================================================
CAMINHO_ATUAL = os.path.dirname(os.path.abspath(__file__)) 
RAIZ = os.path.dirname(CAMINHO_ATUAL) 

PASTA_AGENDAMENTO = os.path.join(RAIZ, "Agendamento")
PLANILHA_ORIGINAL = os.path.join(PASTA_AGENDAMENTO, "ENTREGA E AGENDAMENTO DE PEDIDOS - ED00.xlsm")

# Pasta específica para os backups automáticos
PASTA_BACKUP_AUTO = os.path.join(PASTA_AGENDAMENTO, "BACKUP", "BACKUPS AUTOMATICOS")

def gerenciar_limite_backups(pasta, limite=10):
    """Identifica e remove o arquivo mais antigo se houver 10 ou mais."""
    arquivos = [os.path.join(pasta, f) for f in os.listdir(pasta) if os.path.isfile(os.path.join(pasta, f))]
    
    if len(arquivos) >= limite:
        # Ordena pelo tempo de modificação (getmtime) - o mais antigo fica no índice 0
        arquivos.sort(key=os.path.getmtime)
        
        # Remove quantos forem necessários para liberar espaço para o novo
        quantidade_excedente = (len(arquivos) - limite) + 1
        for i in range(quantidade_excedente):
            try:
                os.remove(arquivos[i])
                print(f"🗑️ Limite de {limite} atingido. Removido: {os.path.basename(arquivos[i])}")
            except Exception as e:
                print(f"⚠️ Erro ao deletar backup antigo: {e}")

def realizar_backup():
    if not os.path.exists(PASTA_BACKUP_AUTO):
        os.makedirs(PASTA_BACKUP_AUTO)
        print(f"📁 Pasta criada: {PASTA_BACKUP_AUTO}")

    # 1. Checa e limpa a pasta antes de criar o novo
    gerenciar_limite_backups(PASTA_BACKUP_AUTO, limite=10)

    # 2. Gera o nome exatamente no seu padrão: DD.MM.AAAA - HH-MM - NOME
    agora = datetime.now()
    data_formatada = agora.strftime("%d.%m.%Y")
    hora_formatada = agora.strftime("%H-%M")
    nome_arquivo = f"{data_formatada} - {hora_formatada} - ENTREGA E AGENDAMENTO DE PEDIDOS.xlsm"
    
    caminho_final = os.path.join(PASTA_BACKUP_AUTO, nome_arquivo)

    # 3. Faz a cópia
    try:
        if os.path.exists(PLANILHA_ORIGINAL):
            shutil.copy2(PLANILHA_ORIGINAL, caminho_final)
            print(f"✅ Backup criado: {nome_arquivo}")
        else:
            print("❌ Erro: Planilha original não encontrada.")
    except Exception as e:
        print(f"❌ Falha no backup: {e}")
    finally:
        print("-" * 60)

if __name__ == "__main__":
    realizar_backup()