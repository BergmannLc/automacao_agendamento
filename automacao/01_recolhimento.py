import re
import time
import os
from datetime import date, datetime
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from webdriver_manager.chrome import ChromeDriverManager

# =====================================================================
# CONFIGURAÇÕES DE CAMINHO DINÂMICO
# =====================================================================
CAMINHO_ATUAL = os.path.dirname(os.path.abspath(__file__)) 
SERVIDOR = os.path.dirname(CAMINHO_ATUAL) 

PASTA_DERIVADOS = os.path.join(SERVIDOR, "Derivados")
EXCEL_SAIDA = os.path.join(PASTA_DERIVADOS, "Recolhimento Whatsapp.xlsx")

# Ajuste este caminho se o seu perfil estiver em outro lugar
PROFILE = r"C:\Users\AV\Desktop\Automação SAR\ChromeProfile"
GRUPO = "Agendamento/ Prioridade"

# Cabeçalho atualizado com Setor
CABECALHO = [
    "Data da Coleta", "Data de Envio (WhatsApp)", "Tipo", "Setor",
    "Sold", "Sold de Entrega", "Valor Pedido", "Data de Agendamento / Motivo"
]

# =====================================================================
# FUNÇÕES DE TRATAMENTO
# =====================================================================

def converter_para_float(texto_valor: str) -> float:
    if not texto_valor: return 0.0
    limpo = texto_valor.replace("R$", "").replace(" ", "").strip()
    if "," in limpo:
        limpo = limpo.replace(".", "").replace(",", ".")
    elif "." in limpo:
        partes = limpo.split(".")
        if len(partes[-1]) == 2:
            decimal = partes.pop()
            milhares = "".join(partes)
            limpo = f"{milhares}.{decimal}"
        else:
            limpo = limpo.replace(".", "")
    try:
        valor_final = re.sub(r"[^0-9.]", "", limpo)
        return float(valor_final)
    except: return 0.0

def limpar_apenas_numeros(texto: str):
    if not texto or texto.strip() in ["-", ""]: return None
    limpo = re.sub(r"\D", "", texto)
    return int(limpo) if limpo else None

def padronizar_data_texto(texto: str) -> str:
    """Valida se a data já contém o ano antes de formatar"""
    if not texto: return ""
    
    # Verifica se já existe um ano com 4 dígitos (ex: 2026)
    if re.search(r"\d{4}", texto):
        # Apenas garante o formato DD/MM/AAAA caso esteja com pontos ou espaços
        padrao_existente = r"(\b\d{1,2})[\s./]+(\d{1,2})[\s./]+(\d{4})\b"
        return re.sub(padrao_existente, r"\1/\2/\3", texto)
    
    # Caso não tenha o ano, adiciona /2026
    padrao_sem_ano = r"(\b\d{1,2})[\s./]+(\d{1,2})\b"
    def formatar(match):
        dia = match.group(1).zfill(2)
        mes = match.group(2).zfill(2)
        return f"{dia}/{mes}/2026"
    return re.sub(padrao_sem_ano, formatar, texto)

def extrair_data_whatsapp(meta_text: str) -> str:
    match = re.search(r"(\d{2}/\d{2}/\d{4})|(\d{2}/\d{2}/\d{2})", meta_text)
    if match: return match.group(0)
    return date.today().strftime("%d/%m/%Y")

# =====================================================================
# MOTOR DO WHATSAPP
# =====================================================================

def abrir_whatsapp():
    options = webdriver.ChromeOptions()
    options.add_argument(f"user-data-dir={PROFILE}")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-blink-features=AutomationControlled")
    
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=options)
    driver.get("https://web.whatsapp.com/")
    
    print("⏳ Aguardando carregamento do WhatsApp...")
    WebDriverWait(driver, 90).until(EC.presence_of_element_located((By.ID, "side")))
    return driver

def abrir_grupo(driver):
    search = WebDriverWait(driver, 40).until(
        EC.presence_of_element_located((By.XPATH, '//div[@contenteditable="true"][@data-tab="3"]'))
    )
    search.click()
    search.send_keys(GRUPO)
    time.sleep(2)
    grupo = WebDriverWait(driver, 40).until(EC.element_to_be_clickable((By.XPATH, f"//span[@title='{GRUPO}']")))
    grupo.click()
    time.sleep(2)

def coletar_mensagens(driver, num_scrolls=15):
    print(f"📜 Coletando mensagens em {GRUPO}...")
    try: driver.find_element(By.ID, "main").click()
    except: pass
    
    mensagens_unicas = {}
    body = driver.find_element(By.TAG_NAME, "body")

    for i in range(num_scrolls):
        body.send_keys(Keys.PAGE_UP)
        time.sleep(0.8)
        
        elementos = driver.find_elements(By.XPATH, "//div[@data-pre-plain-text]")
        for el in elementos:
            texto = el.text.strip()
            if "SOLD" in texto.upper() or "PRIORIDADE" in texto.upper():
                meta = el.get_attribute("data-pre-plain-text") or ""
                chave = f"{meta}_{texto}"
                if chave not in mensagens_unicas:
                    mensagens_unicas[chave] = {"texto": texto, "data_envio": extrair_data_whatsapp(meta)}
        
        print(f"    🔄 Scroll {i+1}/{num_scrolls} - Acumulado: {len(mensagens_unicas)} mensagens")

    return list(mensagens_unicas.values())

def extrair_campos(dados_msg: dict) -> list:
    texto = dados_msg["texto"]
    data_envio = dados_msg["data_envio"]
    
    base_info = {c: "" for c in CABECALHO}
    base_info["Data da Coleta"] = date.today().strftime("%d/%m/%Y")
    base_info["Data de Envio (WhatsApp)"] = data_envio
    
    linhas = [l.strip() for l in texto.splitlines() if l.strip()]

    if "AGENDAMENTO" in texto.upper(): base_info["Tipo"] = "AGENDAMENTO"
    elif "PRIORIDADE" in texto.upper(): base_info["Tipo"] = "PRIORIDADE"

    motivo_acumulado = []
    valor_bruto = ""

    for linha in linhas:
        l_up = linha.upper()
        # Captura do Setor
        if "SETOR:" in l_up:
            base_info["Setor"] = limpar_apenas_numeros(linha.split(":", 1)[1])
        elif "SOLD:" in l_up and "ENTREGA" not in l_up:
            base_info["Sold"] = limpar_apenas_numeros(linha.split(":", 1)[1])
        elif "SOLD" in l_up and "ENTREGA" in l_up and ":" in linha:
            conteudo_sold_ent = linha.split("OSE:", 1)[1] if "OSE:" in linha else linha.split(":", 1)[1]
            base_info["Sold de Entrega"] = limpar_apenas_numeros(conteudo_sold_ent)
        elif "VALOR" in l_up and ":" in linha:
            valor_bruto = linha.split(":", 1)[1].strip()
        elif any(x in l_up for x in ["MOTIVO:", "DATA DE AGENDAMENTO:", "DATA DO AGENDAMENTO:"]):
            conteudo = padronizar_data_texto(linha.split(":", 1)[1].strip())
            motivo_acumulado.append(conteudo.strip())
        elif l_up not in ["AGENDAMENTO", "PRIORIDADE"] and "SOLD:" not in l_up and "SETOR:" not in l_up:
            motivo_acumulado.append(padronizar_data_texto(linha))

    if not base_info.get("Sold"): return []

    base_info["Data de Agendamento / Motivo"] = " | ".join([m for m in motivo_acumulado if m])

    separadores = r'\s+e\s+|\s+E\s+|&|\s+-\s+'
    valores_limpos = [v.strip() for v in re.split(separadores, valor_bruto) if v.strip()] if valor_bruto else ["0"]

    registros = []
    for val in valores_limpos:
        novo = base_info.copy()
        novo["Valor Pedido"] = converter_para_float(val)
        registros.append(novo)
    return registros

# =====================================================================
# SALVAMENTO E ESTÉTICA
# =====================================================================

def salvar_dados(registros):
    if not registros:
        print("⚠ Nenhuma mensagem válida para salvar.")
        return
    
    if not os.path.exists(PASTA_DERIVADOS): os.makedirs(PASTA_DERIVADOS)

    df = pd.DataFrame(registros)
    try:
        df.to_excel(EXCEL_SAIDA, index=False)
        wb = load_workbook(EXCEL_SAIDA)
        ws = wb.active
        
        azul = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
        branco = Font(color="FFFFFF", bold=True)
        borda = Border(left=Side(style='thin'), right=Side(style='thin'), 
                      top=Side(style='thin'), bottom=Side(style='thin'))

        # Larguras atualizadas para 8 colunas
        larguras = {'A': 15, 'B': 22, 'C': 15, 'D': 12, 'E': 12, 'F': 15, 'G': 15, 'H': 65}
        for col in ws.columns:
            char = col[0].column_letter
            ws.column_dimensions[char].width = larguras.get(char, 20)
            col[0].fill = azul
            col[0].font = branco
            col[0].alignment = Alignment(horizontal="center", vertical="center")
            col[0].border = borda
            for cell in col[1:]:
                cell.border = borda
                # Alinhamento: Centraliza tudo exceto o Motivo (coluna H/8)
                cell.alignment = Alignment(horizontal="center" if cell.column < 8 else "left", 
                                          vertical="top", wrap_text=True)
                
                # Formatação Numérica para Setor (D), Sold (E) e Sold Entrega (F)
                if char in ['D', 'E', 'F']: 
                    cell.number_format = '0'
                # Formatação de Moeda para Valor Pedido (G)
                if char == 'G': 
                    cell.number_format = '"R$" #,##0.00'

        wb.save(EXCEL_SAIDA)
        print(f"✅ Sucesso! {len(registros)} registros salvos em: {EXCEL_SAIDA}")
    except PermissionError:
        print("❌ Erro: O arquivo Excel está aberto! Feche-o para salvar.")

def iniciar():
    driver = None
    try:
        driver = abrir_whatsapp()
        abrir_grupo(driver)
        mensagens = coletar_mensagens(driver, num_scrolls=12)
        final = []
        for m in mensagens:
            final.extend(extrair_campos(m))
        salvar_dados(final)
    except Exception as e:
        print(f"❌ Ocorreu um erro: {e}")
    finally:
        if driver:
            time.sleep(2)
            driver.quit()

if __name__ == "__main__":
    iniciar()