import os
import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side

# =====================================================================
# CONFIGURAÇÕES DE CAMINHO
# =====================================================================
PASTA_DERIVADOS = r"Z:\Logistica\automação_agendamento\Derivados"
ARQUIVO_ORIGEM = os.path.join(PASTA_DERIVADOS, "Recolhimento Whatsapp.xlsx")
ARQUIVO_DESTINO = os.path.join(PASTA_DERIVADOS, "Recolhimento Filtrado.xlsx")

def filtrar_com_formatacao_limpa():
    if not os.path.exists(ARQUIVO_ORIGEM):
        print(f"❌ Erro: Arquivo de origem não encontrado: {ARQUIVO_ORIGEM}")
        return

    # 1. Solicita a data para filtragem
    data_filtro = input("📅 Digite a data para filtrar (ex: 24/02/2026): ").strip()
    
    if not data_filtro:
        print("⚠ Nenhuma data informada. Operação cancelada.")
        return

    try:
        print(f"📖 Lendo e filtrando dados da coluna B...")
        df = pd.read_excel(ARQUIVO_ORIGEM)
        
        # Coluna B é o índice 1 (Data de Envio)
        coluna_data = df.columns[1] 
        df_filtrado = df[df[coluna_data].astype(str).str.contains(data_filtro)].copy()

        if df_filtrado.empty:
            print(f"⚠ Nenhum registro encontrado para {data_filtro}.")
            return

        # 2. Tratamento para não gerar '0' em células vazias
        # Convertemos para numérico, mas mantemos o que for nulo como NaN (vazio no Excel)
        colunas_num = ['Setor', 'Sold', 'Sold de Entrega']
        for col in colunas_num:
            if col in df_filtrado.columns:
                df_filtrado[col] = pd.to_numeric(df_filtrado[col], errors='coerce')

        # Salva o arquivo base
        df_filtrado.to_excel(ARQUIVO_DESTINO, index=False)

        # =====================================================================
        # APLICAÇÃO DA FORMATAÇÃO ESTÉTICA ORIGINAL
        # =====================================================================
        wb = load_workbook(ARQUIVO_DESTINO)
        ws = wb.active

        azul = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
        branco = Font(color="FFFFFF", bold=True)
        borda = Border(left=Side(style='thin'), right=Side(style='thin'), 
                       top=Side(style='thin'), bottom=Side(style='thin'))

        larguras = {'A': 15, 'B': 22, 'C': 15, 'D': 12, 'E': 12, 'F': 15, 'G': 15, 'H': 65}
        
        for col in ws.columns:
            char = col[0].column_letter
            ws.column_dimensions[char].width = larguras.get(char, 20)
            
            # Formata Cabeçalho
            col[0].fill = azul
            col[0].font = branco
            col[0].alignment = Alignment(horizontal="center", vertical="center")
            col[0].border = borda
            
            # Formata Dados
            for cell in col[1:]:
                cell.border = borda
                cell.alignment = Alignment(horizontal="center" if cell.column < 8 else "left", 
                                         vertical="top", wrap_text=True)
                
                # Regra: Se a célula tiver valor, formata como número. Se estiver vazia, ignora.
                if char in ['D', 'E', 'F']:
                    if cell.value is not None:
                        try:
                            cell.value = int(float(cell.value))
                            cell.number_format = '0'
                        except:
                            pass 
                
                # Moeda para Valor Pedido (G)
                if char == 'G' and cell.value is not None:
                    cell.number_format = '"R$" #,##0.00'

        wb.save(ARQUIVO_DESTINO)
        print(f"✅ Sucesso! Gerado 'Recolhimento Filtrado.xlsx' sem zeros indesejados.")

    except Exception as e:
        print(f"❌ Erro: {e}")

if __name__ == "__main__":
    filtrar_com_formatacao_limpa()