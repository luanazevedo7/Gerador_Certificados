# motor_base.py

import pandas as pd
import docx
import os
from datetime import datetime
from docx2pdf import convert
from pandas import Series, isna
import sys
import os

def resource_path(relative_path):
    """Obtém o caminho absoluto para o recurso, para PyInstaller."""
    try:
        # Pega o caminho temporário gerado pelo PyInstaller
        base_path = sys._MEIPASS
    except Exception:
        # Caminho normal quando executado como script Python
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# ==============================================================================
# --- FUNÇÕES DE LÓGICA DE NEGÓCIO E UTILITÁRIAS (Compartilhadas) ---
# ==============================================================================

def calcular_carga_horaria_e_periodo(data_ingresso_str):
    """
    Calcula a carga horária (100h ou 50h) e define os meses de início e final.
    Regra Atualizada:
    - Se a data de ingresso for de Jan a Jun: 100h (Período: Fevereiro a Dezembro)
    - Se a data de ingresso for de Jul a Dez: 50h (Período: Julho a Dezembro)

    Retorna uma tupla: (carga_horaria, mes_inicio, mes_final)
    """
    meses_pt = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
                "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]

    carga_horaria = 'N/A'
    mes_inicio = 'N/A'
    mes_final = 'Dezembro'

    try:
        data_ingresso = None
        if isinstance(data_ingresso_str, str):
            for fmt in ('%Y-%m-%d %H:%M:%S', '%d/%m/%Y', '%Y/%m/%d', '%d-%m-%Y'):
                try:
                    data_ingresso = datetime.strptime(data_ingresso_str.split(' ')[0], fmt)
                    break
                except ValueError:
                    continue
        elif isinstance(data_ingresso_str, datetime):
            data_ingresso = data_ingresso_str

        if data_ingresso is None or isna(data_ingresso):
            return carga_horaria, mes_inicio, mes_final

        mes_de_ingresso = data_ingresso.month

        if 1 <= mes_de_ingresso <= 6:
            carga_horaria = '100' # Ajustar a carga horária necessária
            mes_inicio = meses_pt[1]  # Fevereiro
            mes_final = meses_pt[11]  # Dezembro
        elif 7 <= mes_de_ingresso <= 12:
            carga_horaria = '50' # Ajustar a carga horária necessária
            mes_inicio = meses_pt[6]  # Julho
            mes_final = meses_pt[11]  # Dezembro

    except Exception:
        pass

    return carga_horaria, mes_inicio, mes_final


def obter_data_formatada():
    """Retorna a data atual formatada por extenso em português."""
    now = datetime.now()
    meses = ["janeiro", "fevereiro", "março", "abril", "maio", "junho",
             "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
    return f"{now.day} de {meses[now.month - 1]} de {now.year}"


# ==============================================================================
# --- FUNÇÃO PRINCIPAL DE SUBSTITUIÇÃO (Core do Motor) ---
# ==============================================================================

def substituir_e_gerar(caminho_modelo, PASTA_SAIDA, registro, MapeamentoConfig, ANO_CERTIFICADO):
    """
    Carrega o modelo, faz a substituição, salva .docx, converte para .pdf e limpa.
    Recebe um dicionário de registro (linha do dataframe) e uma configuração.
    """
    nome_identificador = registro[MapeamentoConfig['coluna_identificadora']]

    try:
        documento = docx.Document(caminho_modelo)
        substituicoes = {}

        # 1. Substituições do mapeamento específico
        substituicoes.update(
            {placeholder: registro[col] for col, placeholder in MapeamentoConfig['mapeamento_colunas'].items()})

        # 2. Dados calculados/fixos
        substituicoes['[data_atual]'] = obter_data_formatada()

        # Estas colunas devem existir no DataFrame, mesmo que vazias
        substituicoes['[carga_horaria]'] = registro.get('carga_horaria', 'N/A')
        substituicoes['[mes_inicio]'] = registro.get('mes_inicio', 'N/A')
        substituicoes['[mes_final]'] = registro.get('mes_final', 'N/A')

        # 3. Injeta o ano no certificado
        substituicoes['[ano_certificado]'] = ANO_CERTIFICADO

        # NOVO: Adicione esta linha para pegar o placeholder [ano_atual]
        # que foi injetado no dicionário 'registro' pelo gerador_cifa.py:
        substituicoes['[ano_atual]'] = registro.get('[ano_atual]', ANO_CERTIFICADO)

        # --- LÓGICA DE SUBSTITUIÇÃO QUE PRESERVA A FORMATAÇÃO (FIELD.RUNS) ---
        text_fields = list(documento.paragraphs)
        for table in documento.tables:
            for row in table.rows:
                for cell in row.cells:
                    text_fields.extend(cell.paragraphs)

        for field in text_fields:
            for placeholder, valor in substituicoes.items():
                if placeholder in field.text:
                    inline = field.runs
                    for i in range(len(inline)):
                        if placeholder in inline[i].text:
                            text = inline[i].text.replace(placeholder, str(valor))
                            inline[i].text = text
        # ---------------------------------------------------------------------

        # --- PREPARAR NOME DE ARQUIVO AJUSTADO ---
        # Exemplo de coluna para ser usada no nome do arquivo além do identificador
        coluna_auxiliar_nome = MapeamentoConfig.get('coluna_auxiliar_nome', None)

        partes_nome_arquivo = [MapeamentoConfig['prefixo_saida']]

        if coluna_auxiliar_nome and coluna_auxiliar_nome in registro:
            valor_aux_seguro = ''.join(
                c for c in registro[coluna_auxiliar_nome] if c.isalnum() or c in (' ', '_')).rstrip().replace(' ', '_')
            partes_nome_arquivo.append(valor_aux_seguro)

        nome_aluno_seguro = ''.join(
            c for c in nome_identificador if c.isalnum() or c in (' ', '_')).rstrip().replace(' ', '_')
        partes_nome_arquivo.append(nome_aluno_seguro)
        partes_nome_arquivo.append(str(ANO_CERTIFICADO))

        novo_nome_arquivo = "_".join(partes_nome_arquivo)

        caminho_saida_docx = os.path.join(PASTA_SAIDA, f"{novo_nome_arquivo}.docx")
        caminho_saida_pdf = os.path.join(PASTA_SAIDA, f"{novo_nome_arquivo}.pdf")

        # Salva o arquivo DOCX (temporário)
        documento.save(caminho_saida_docx)

        # CONVERTE PARA PDF
        convert(caminho_saida_docx, caminho_saida_pdf)

        # Remove o DOCX após a conversão
        os.remove(caminho_saida_docx)

        print(f"  ✔ Certificado para '{nome_identificador}' gerado como '{novo_nome_arquivo}.pdf' com sucesso!")
        return 1  # Sucesso

    except Exception as e:
        print(f"\n[ERRO] Ocorreu um erro ao gerar o certificado para {nome_identificador}. Detalhe: {e}")
        return 0  # Falha