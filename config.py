# -- coding: utf-8 --

# config.py
# Arquivo de configuração para o consolidador de planilhas Excel

# --- Configurações de Pastas e Arquivos ---
PASTA_ENTRADA = "Entrada"
PASTA_SAIDA = "Saida"
PASTA_PROCESSADOS = "Processados"
NOME_ARQUIVO_SAIDA = "consolidado_final.xlsx"

# --- Configurações de E-mail ---
# ATENÇÃO: Por segurança, considere usar variáveis de ambiente para dados sensíveis.
EMAIL_REMETENTE = "seu_email@gmail.com"  # Altere para o seu e-mail
SENHA_EMAIL = "sua_senha_aqui"  # Altere para a sua senha de e-mail ou senha de aplicativo
EMAIL_DESTINATARIO = "limavinicius195@gmail.com"
ASSUNTO_EMAIL = "Relatório de Consolidação de Excel"
CORPO_EMAIL = """Prezado(a),

Segue em anexo o arquivo Excel consolidado.

Atenciosamente,
Seu Script de Automação"""


# ===================================================================
# NOVAS REGRAS DE TRANSFORMAÇÃO E LIMPEZA
# ===================================================================

# Mapeia nomes de colunas antigos para novos nomes padronizados.
# Exemplo: {"Nome Antigo": "nome_novo", "ID Cliente": "id_cliente"}
# Deixe vazio {} se não precisar renomear.
MAPA_COLUNAS_PADRAO = {
    "ID da Venda": "id_venda",
    "Data": "data_venda",
    "Cliente": "nome_cliente",
    "Valor Total": "valor_total",
    "Produto": "nome_produto",
}

# Lista de colunas que são essenciais. Se não existirem, serão criadas com valores nulos.
COLUNAS_ESSENCIAIS = [
    "id_venda",
    "data_venda",
    "nome_cliente",
    "valor_total",
    "nome_produto",
]

# Define os tipos de dados esperados para colunas específicas.
# Tipos suportados: 'float', 'int', 'datetime'.
TIPOS_DE_DADOS = {
    "valor_total": "float",
    "data_venda": "datetime",
}

# Define colunas que serão usadas para identificar linhas duplicadas após a consolidação.
# Se todas as colunas devem ser consideradas, deixe a lista vazia [].
COLUNAS_CHAVE_DUPLICADOS = ["id_venda", "nome_produto"]
# ===================================================================

