📊 Sistema de Relatórios de Vendas com Outlook
Sistema automatizado para análise de vendas e envio de relatórios por email usando Microsoft Outlook.

🚀 Funcionalidades
✅ Leitura e análise de planilha de vendas Excel

✅ Cálculo de faturamento por loja

✅ Análise de quantidade vendida por loja

✅ Cálculo de ticket médio por produto

✅ Envio automático de relatório por Outlook

📋 Pré-requisitos
1. Instalar Python
Download: https://www.python.org/downloads/

Versão: 3.6 ou superior

2. Instalar Bibliotecas Necessárias

pip install pandas pywin32
3. Requisitos do Sistema
Windows (obrigatório para pywin32)

Microsoft Outlook instalado e configurado

Arquivo Vendas.xlsx na mesma pasta do script

🏗️ Estrutura do Projeto
text
projeto-vendas/
├── relatorio_vendas.py    # Código principal
├── Vendas.xlsx           # Base de dados de vendas
└── README.md             # Este arquivo
📊 Estrutura Esperada do Arquivo Vendas.xlsx
O arquivo Excel deve conter as colunas:

ID Loja - Identificador da loja

Valor Final - Valor da venda

Quantidade - Quantidade de produtos vendidos

🚀 Como Usar
1. Preparação
Coloque o arquivo Vendas.xlsx na mesma pasta do script

Certifique-se que o Outlook está instalado e configurado

2. Execução

python relatorio_vendas.py
3. O que Acontece
📈 O sistema lê e analisa os dados de vendas

💰 Calcula métricas por loja

📧 Envia relatório automaticamente pelo Outlook

✅ Mostra confirmação no console

📧 Saída do Relatório
O email enviado contém:

📋 Métricas Incluídas:
Faturamento por Loja - Soma dos valores finais

Quantidade Vendida - Total de produtos por loja

Ticket Médio - Valor médio por venda em cada loja

✉️ Detalhes do Email:
Para: pedrogabrieldanielmendes@gmail.com

Assunto: Relatório de Vendas por Loja

Formato: HTML com tabelas formatadas

Dados: Valores em Real brasileiro (R$)

🔧 Código Principal

import pandas as pd
import win32com.client as win32

# Estrutura básica do script
tabela_vendas = pd.read_excel('Vendas.xlsx')
# ... análises e cálculos ...
# ... envio por Outlook ...
⚠️ Solução de Problemas
Erro: ModuleNotFoundError: No module named 'win32com'

pip install pywin32
Erro: Outlook não encontrado
Verifique se o Microsoft Outlook está instalado

Confirme que está aberto e configurado com uma conta de email

Erro: Arquivo Vendas.xlsx não encontrado
Certifique-se que o arquivo está na mesma pasta do script

Verifique o nome exato do arquivo

Email não chega
Verifique a pasta de spam

Confirme o email destino no código

Certifique-se que o Outlook pode enviar emails

🎯 Personalização
Alterar Email Destino
Modifique a linha:


mail.To = 'seu-email@dominio.com'
Alterar Assunto

mail.Subject = 'Seu Assunto Personalizado'
Adicionar Mais Métricas
Inclua novos cálculos antes da seção de email

📈 Exemplo de Saída no Console

            ID Loja  Valor Final
Loja A       150000.00
Loja B       200000.00

            ID Loja  Quantidade
Loja A       1500
Loja B       1800

            Ticket Médio
Loja A       100.00
Loja B       111.11

Email Enviado
🔒 Segurança
⚠️ O script usa o Outlook configurado na máquina

📧 Os emails são enviados pela sua conta Outlook

🔐 Não armazena senhas no código

📞 Suporte
Problemas comuns:

Outlook não instalado - Instale o Microsoft Outlook

Arquivo não encontrado - Verifique nome e localização do Vendas.xlsx

Falha no envio - Confirme que o Outlook pode enviar emails

🚀 Próximos Passos
✅ Execute o script pela primeira vez

📊 Verifique se o email chegou

🔄 Modifique para suas necessidades

⏰ Agende execução automática (opcional)