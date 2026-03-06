📦 Automação de Agendamento e Logística (SAR)
Este ecossistema de scripts em Python foi desenvolvido para automatizar a coleta de dados do WhatsApp, filtragem de registros diários e integração segura com a planilha mestre de agendamento, garantindo a integridade dos dados e do arquivo.

🚀 Fluxo de Trabalho
O projeto é dividido em três etapas principais, executadas sequencialmente:

01_recolhimento.py: Realiza o Web Scraping do WhatsApp no grupo "Agendamento/ Prioridade". Utiliza lógica de Regex para padronizar datas e evitar duplicidade de anos (ex: corrigindo 2026/26 para 2026).

02_filtragem.py: Filtra a base bruta com base em uma data informada pelo usuário. Garante que colunas de identificação (Setor/Sold) não sejam preenchidas com "0" caso estejam vazias na origem [cite: 2026-02-23].

06_colagem.py: Transfere os dados filtrados para a planilha ENTREGA E AGENDAMENTO DE PEDIDOS - ED00.xlsm. Utiliza a biblioteca win32com para interagir nativamente com o Excel, o que evita erros de corrupção de conteúdo em arquivos com macro.

🛠️ Tecnologias Utilizadas
Python 3.14+

Selenium & Webdriver Manager: Extração automatizada do WhatsApp Web.

Pandas: Processamento e filtragem de dados.

Openpyxl: Formatação estética e estrutural de arquivos .xlsx.

PyWin32 (win32com): Manipulação nativa de arquivos .xlsm para preservação de macros.

📋 Regras de Negócio Implementadas
🔢 Tratamento de Números e Células Vazias
Inteiros Reais: As colunas de Setor e Sold são tratadas como números inteiros para evitar o erro de "Número armazenado como texto" [cite: 2026-02-23].

Preservação de Vazios: Caso o Setor (Coluna D) ou o Sold de Entrega (Coluna F) não estejam preenchidos, o sistema mantém a célula vazia em vez de inserir o valor zero [cite: 2026-02-23].

📅 Padronização de Datas (WhatsApp)
O sistema identifica automaticamente se o vendedor enviou a data completa, apenas dia/mês ou com o ano abreviado (2 dígitos).

A lógica impede a geração de formatos inválidos como 27/02/2026/26, garantindo que o ano apareça apenas uma vez.

🔗 Mapeamento de Colunas na Colagem
A integração no arquivo mestre segue o mapeamento solicitado:

Coluna E (Origem) ➔ Coluna B (Destino): Sold

Coluna F (Origem) ➔ Coluna D (Destino): Sold de Entrega

Coluna D (Origem) ➔ Coluna F (Destino): Setor (como número)

Coluna G (Origem) ➔ Coluna I (Destino): Valor do Pedido

Coluna H (Origem) ➔ Coluna J (Destino): Data de Agendamento / Motivo

Coluna C (Origem) ➔ Coluna A (Destino): Tipo
