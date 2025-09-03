# -*- coding: utf-8 -*-

# CONSOLIDADOR AUTOMÁTICO DE PLANILHAS EXCEL (Refatorado)
# Autor: Manus AI
# Descrição: Consolida múltiplos arquivos Excel em um único arquivo, seguindo princípios de Clean Code.

import pandas as pd
import glob
import os
from datetime import datetime
import shutil
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders


from config import (
    PASTA_ENTRADA,
    PASTA_SAIDA,
    PASTA_PROCESSADOS,
    NOME_ARQUIVO_SAIDA,
    EMAIL_REMETENTE,
    SENHA_EMAIL,
    EMAIL_DESTINATARIO,
    ASSUNTO_EMAIL,
    CORPO_EMAIL,
)


# --- Funções de Consolidação ---

def _criar_pasta_se_nao_existir(caminho_pasta: str):
    """Cria uma pasta se ela não existir."""
    if not os.path.exists(caminho_pasta):
        os.makedirs(caminho_pasta)
        print(f" Criada pasta: {caminho_pasta}")


def encontrar_arquivos_excel(pasta_entrada: str) -> list[str]:
    """Encontra todos os arquivos Excel (.xlsx) na pasta de entrada especificada.

    Args:
        pasta_entrada (str): O caminho para a pasta onde os arquivos Excel estão localizados.

    Returns:
        list[str]: Uma lista de caminhos absolutos para os arquivos Excel encontrados.
    """
    caminho_absoluto_entrada = os.path.abspath(pasta_entrada)
    padrao_arquivos = os.path.join(caminho_absoluto_entrada, "*.xlsx")
    lista_arquivos = glob.glob(padrao_arquivos)

    if not lista_arquivos:
        print(f" Nenhum arquivo Excel encontrado em: {caminho_absoluto_entrada}")
        print(f" Coloque os arquivos .xlsx na pasta \'{pasta_entrada}\' e execute novamente.")

    return lista_arquivos


def ler_e_processar_arquivo(caminho_arquivo: str, pasta_processados: str) -> pd.DataFrame | None:
    """Lê um arquivo Excel, adiciona metadados e o move para a pasta de processados.

    Args:
        caminho_arquivo (str): O caminho completo para o arquivo Excel a ser lido.
        pasta_processados (str): O caminho para a pasta onde o arquivo será movido após o processamento.

    Returns:
        pd.DataFrame | None: O DataFrame do arquivo lido com metadados, ou None em caso de erro.
    """
    nome_arquivo = os.path.basename(caminho_arquivo)
    try:
        df = pd.read_excel(caminho_arquivo)
        df["fonte_arquivo"] = nome_arquivo
        df["data_processamento"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        _criar_pasta_se_nao_existir(pasta_processados)
        shutil.move(caminho_arquivo, os.path.join(pasta_processados, nome_arquivo))
        print(f" Arquivo '{nome_arquivo}' processado e movido para '{pasta_processados}'.")
        return df
    except Exception as e:
        print(f" Erro ao ler ou mover arquivo '{nome_arquivo}': {e}")
        return None


def consolidar_dataframes(lista_dataframes: list[pd.DataFrame]) -> pd.DataFrame | None:
    """Concatena uma lista de DataFrames em um único DataFrame consolidado.

    Args:
        lista_dataframes (list[pd.DataFrame]): Uma lista de DataFrames a serem concatenados.

    Returns:
        pd.DataFrame | None: O DataFrame consolidado, ou None se a lista estiver vazia.
    """
    if not lista_dataframes:
        print(" Nenhuma planilha foi lida com sucesso para consolidação.")
        return None

    print(" Consolidando dados...")
    df_consolidado = pd.concat(lista_dataframes, ignore_index=True)
    return df_consolidado


def salvar_dataframe_consolidado(df_consolidado: pd.DataFrame, pasta_saida: str, nome_arquivo_saida: str) -> str | None:
    """Salva o DataFrame consolidado em um arquivo Excel na pasta de saída.

    Args:
        df_consolidado (pd.DataFrame): O DataFrame consolidado a ser salvo.
        pasta_saida (str): O caminho para a pasta onde o arquivo consolidado será salvo.
        nome_arquivo_saida (str): O nome do arquivo Excel de saída.

    Returns:
        str | None: O caminho completo do arquivo salvo, ou None em caso de erro.
    """
    _criar_pasta_se_nao_existir(pasta_saida)
    caminho_saida = os.path.join(pasta_saida, nome_arquivo_saida)

    try:
        df_consolidado.to_excel(caminho_saida, index=False)
        print(f" Arquivo salvo: {caminho_saida}")
        print(f" Total de linhas consolidadas: {len(df_consolidado)}")
        print(" Processo de consolidação concluído com sucesso!")
        return caminho_saida
    except Exception as e:
        print(f" Erro ao salvar arquivo consolidado: {e}")
        return None


# --- Função Principal de Automação ---

def executar_consolidacao_excel(
    pasta_entrada: str,
    pasta_saida: str,
    pasta_processados: str,
    nome_arquivo_saida: str
) -> str | None:
    """Executa o processo completo de consolidação de arquivos Excel.

    Args:
        pasta_entrada (str): Pasta onde estão os Excels de entrada.
        pasta_saida (str): Pasta onde salvar o resultado consolidado.
        pasta_processados (str): Pasta para onde os arquivos processados serão movidos.
        nome_arquivo_saida (str): Nome do arquivo Excel de saída.

    Returns:
        str | None: O caminho do arquivo consolidado se o processo for bem-sucedido, caso contrário, None.
    """
    print("\n Iniciando processo de consolidação de planilhas Excel...")

    arquivos_para_processar = encontrar_arquivos_excel(pasta_entrada)
    if not arquivos_para_processar:
        return None

    print(f" Encontrados {len(arquivos_para_processar)} arquivo(s) Excel para processar.")

    dataframes_lidos = []
    for arquivo in arquivos_para_processar:
        df = ler_e_processar_arquivo(arquivo, pasta_processados)
        if df is not None:
            dataframes_lidos.append(df)

    df_consolidado = consolidar_dataframes(dataframes_lidos)
    if df_consolidado is None:
        return None

    caminho_arquivo_consolidado = salvar_dataframe_consolidado(df_consolidado, pasta_saida, nome_arquivo_saida)
    return caminho_arquivo_consolidado


# --- Funções de E-mail ---

def enviar_email(
    remetente: str,
    senha: str,
    destinatario: str,
    assunto: str,
    corpo: str,
    anexo: str | None = None
) -> bool:
    """Envia um e-mail com ou sem anexo.

    Args:
        remetente (str): O endereço de e-mail do remetente.
        senha (str): A senha do e-mail do remetente (ou senha de aplicativo).
        destinatario (str): O endereço de e-mail do destinatário.
        assunto (str): O assunto do e-mail.
        corpo (str): O corpo do e-mail.
        anexo (str | None): O caminho completo para o arquivo a ser anexado (opcional).

    Returns:
        bool: True se o e-mail foi enviado com sucesso, False caso contrário.
    """
    msg = MIMEMultipart()
    msg["From"] = remetente
    msg["To"] = destinatario
    msg["Subject"] = assunto
    msg.attach(MIMEText(corpo, "plain"))

    if anexo:
        try:
            with open(anexo, "rb") as attachment:
                part = MIMEBase("application", "octet-stream")
                part.set_payload(attachment.read())
            encoders.encode_base64(part)
            part.add_header(
                "Content-Disposition",
                f"attachment; filename= {os.path.basename(anexo)}",
            )
            msg.attach(part)
        except Exception as e:
            print(f"Erro ao anexar arquivo '{anexo}': {e}")
            return False

    try:
        server = smtplib.SMTP("smtp.gmail.com", 587)
        server.starttls()
        server.login(remetente, senha)
        server.sendmail(remetente, destinatario, msg.as_string())
        server.quit()
        print(" E-mail enviado com sucesso!")
        return True
    except smtplib.SMTPAuthenticationError:
        print(" Erro de autenticação SMTP. Verifique seu e-mail e senha (ou senha de aplicativo).")
        print(" Para contas Gmail, pode ser necessário usar uma senha de aplicativo.")
        return False
    except Exception as e:
        print(f" Erro ao enviar e-mail: {e}")
        return False


# --- Execução Principal ---

if __name__ == "__main__":
    # Executa a consolidação
    caminho_consolidado = executar_consolidacao_excel(
        PASTA_ENTRADA,
        PASTA_SAIDA,
        PASTA_PROCESSADOS,
        NOME_ARQUIVO_SAIDA
    )

    # Envia o e-mail se a consolidação foi bem-sucedida
    if caminho_consolidado:
        enviar_email(
            EMAIL_REMETENTE,
            SENHA_EMAIL,
            EMAIL_DESTINATARIO,
            ASSUNTO_EMAIL,
            CORPO_EMAIL,
            caminho_consolidado
        )

    input("\n Pressione Enter para sair...")


