# gerador_curso2.py
# Módulo para geração de Certificados do curso2

import pandas as pd
import os
from motor_base import substituir_e_gerar, resource_path

# ==============================================================================
# --- PAINEL DE CONTROLE (CONFIGURAÇÕES ESPECÍFICAS DE CURSO2) ---
# ==============================================================================
PASTA_DADOS = 'dados'
NOME_ARQUIVO_EXCEL = 'banco_de_dados.xlsx'
NOME_ABA_EXCEL = 'curso2'  # Nome da aba na planilha
PASTA_MODELO = 'modelo'
NOME_ARQUIVO_MODELO = 'modelo_certificado_curso2.docx'
PASTA_SAIDA = 'certificados_curso2_gerados'

# Colunas da planilha -> Placeholders (marcadores) no documento .docx
CONFIG_MAPA = {
    'prefixo_saida': 'Certificado_CURSO2',
    'coluna_identificadora': 'nome',  # DEVE ser o nome EXATO da coluna na aba 'curso2'
    'coluna_auxiliar_nome': None,
    'mapeamento_colunas': {
        # Apenas a coluna de nome é necessária para o mapeamento
        'nome': '[nome_completo]',
    }
}

# Placeholder no DOCX para o ano.
PLACEHOLDER_ANO_DOCX = '[ano_atual]'


# O motor_base já lida com [ano_certificado], mas se você usa [ano_atual]
# garantiremos que ele seja mapeado para a variável que você definir.


# ==============================================================================

def motor_gerador_curso2():
    """Função principal que orquestra todo o processo de geração para Curso2."""
    print(f"--- Iniciando Motor de Geração de Certificados: CURSO2 ({CONFIG_MAPA['prefixo_saida']}) ---")

    caminho_excel = resource_path(os.path.join(PASTA_DADOS, NOME_ARQUIVO_EXCEL))
    caminho_modelo = resource_path(os.path.join(PASTA_MODELO, NOME_ARQUIVO_MODELO))

    # --- 0. SOLICITAR O ANO DE EMISSÃO ---
    while True:
        ano_input = input("\n[CONFIG] Por favor, digite o ANO (ex: 2025) que deve constar nos certificados: ")
        if ano_input.isdigit() and len(ano_input) == 4:
            ANO_CERTIFICADO = ano_input
            print(f"Ano selecionado: {ANO_CERTIFICADO}")
            break
        else:
            print("[ERRO] Entrada inválida. Digite um ano com 4 dígitos (ex: 2025).")

    # --- 1. CARREGAR DADOS ---
    try:
        # Carrega os dados, focando apenas na aba e nas colunas necessárias
        df_dados = pd.read_excel(caminho_excel, sheet_name='curso2')
        df_dados.dropna(how='all', inplace=True)

        # Converte a coluna identificadora para string para garantir compatibilidade
        col_id = CONFIG_MAPA['coluna_identificadora']
        if col_id in df_dados.columns:
            df_dados[col_id] = df_dados[col_id].astype(str).str.strip()

    except FileNotFoundError:
        print(f"\n[ERRO] Arquivo Excel não encontrado em: {caminho_excel}")
        input("\nPressione Enter para sair.")
        return
    except Exception as e:
        print(f"\n[ERRO] Não foi possível ler o arquivo Excel ou processar dados. Detalhe: {e}")
        input("\nPressione Enter para sair.")
        return

    # --- 2. APRESENTAR E SELECIONAR ITENS ---
    try:
        if df_dados.empty:
            print(f"\n[AVISO] A aba '{'curso2'}' está vazia ou não tem dados válidos.") # altere o nome da aba dentro da {}
            input("\nPressione Enter para sair.")
            return

        print("\n--- Lista de Alunos Disponíveis ---")
        for index, row in df_dados.iterrows():
            print(f"{index + 1}: {row[col_id]}")
    except KeyError as e:
        print(
            f"\n[ERRO] A coluna '{e}' (que deve ser '{col_id}') não foi encontrada na planilha. Verifique o nome da coluna identificadora.")
        input("\nPressione Enter para sair.")
        return

    print("\n--- Seleção de Certificados ---")
    escolha_todos = input("Deseja gerar certificados para TODOS os alunos listados? (S/N): ").upper()

    if escolha_todos == 'S':
        indices_selecionados = df_dados.index.tolist()
    else:
        input_usuario = input("Digite os números dos alunos, separados por vírgula: ")
        try:
            indices_selecionados = [int(i.strip()) - 1 for i in input_usuario.split(',')]
        except ValueError:
            print("\n[ERRO] Seleção inválida. Por favor, digite apenas números.")
            input("\nPressione Enter para sair.")
            return

    # --- 3. LOOP DE GERAÇÃO (Chama a função central) ---
    os.makedirs(PASTA_SAIDA, exist_ok=True)
    total_gerado = 0

    print("\n--- Processando Certificados ---")
    for index in indices_selecionados:
        if index in df_dados.index:
            registro = df_dados.loc[index].to_dict()  # Converte a linha para um dicionário

            # ADIÇÃO DO ANO: Adiciona o ano digitado pelo usuário ao registro
            # para que ele possa ser substituído no DOCX.
            registro[PLACEHOLDER_ANO_DOCX] = ANO_CERTIFICADO

            # Chama o motor base, passando o ANO_CERTIFICADO como argumento
            total_gerado += substituir_e_gerar(
                caminho_modelo,
                PASTA_SAIDA,
                registro,
                CONFIG_MAPA,
                ANO_CERTIFICADO
            )
        else:
            print(f"\n[AVISO] O índice {index} é inválido e será ignorado.")

    print("\n--- Processo Finalizado! ---")
    print(f"{total_gerado} certificado(s) foram gerados na pasta '{PASTA_SAIDA}'.")
    input("\nPressione Enter para sair.")