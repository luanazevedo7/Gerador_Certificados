# 🏆 Gerador de Certificados Multi-Módulo (Python/DOCX)

Este é um projeto em Python desenvolvido para automatizar a geração de diferentes tipos de certificados (Oficinas, CIFA, FEESTI, CONTAAI) a partir de um único painel de controle e uma planilha Excel. O programa utiliza a biblioteca python-docx para substituir *placeholders* em modelos Word (.docx) e docx2pdf para a conversão final para PDF.

## ✨ Funcionalidades

* **Menu de Seleção:** Permite escolher qual dos quatro módulos de certificado será executado.
* **Modularidade:** Cada tipo de certificado possui um módulo (.py) e um conjunto de configurações dedicado.
* **Geração em Lote:** Opção de selecionar participantes específicos ou gerar certificados para todos.
* **Conversão Automática:** Converte os certificados de DOCX para PDF.

## ⚙️ Estrutura de Pastas

A organização das pastas é essencial para o funcionamento do executável:
```
├── main.py 
├── motor_base.py 
├── gerador_*.py 
│
├── dados/ 
│ └── banco_de_dados.xlsx <--- Planilha com todas as abas e informações 
│ 
└── modelo/ 
	└──  modelo_certificado_oficina.docx

## 🛠️ Requisitos e Instalação

### Instalação de Dependências

Abra seu terminal na pasta do projeto e instale as bibliotecas necessárias:

```bash
pip install pandas python-docx docx2pdf openpyxl

Estrutura para o Executável (.exe)
Ao usar o executável, certifique-se de que ele esteja ao lado das pastas dados e modelo, mantendo a estrutura acima.

🚀 Como Usar
Prepare o Excel: Preencha o banco_de_dados.xlsx com os dados dos participantes, garantindo que os nomes das abas e colunas correspondam (ex: aba 'cifa', coluna 'nome_aluno').

Execute o Programa:

Bash

python main.py
Selecione a Opção: Digite o número correspondente ao tipo de certificado (1, 2, 3 ou 4).

Configure o Ano: Insira o ano que deve constar no certificado.

Selecione os Participantes: Escolha gerar para todos (S) ou digite os números separados por vírgula.

Saída: Os certificados gerados em PDF serão salvos automaticamente em suas respectivas pastas de saída (ex: certificados_cifa_gerados).

📝 Placeholders e Configuração
Marcadores de Texto nos Modelos DOCX
Os modelos .docx devem conter os seguintes marcadores:

[nome_completo]: Nome do participante (lido do Excel).

[ano_atual]: Ano inserido pelo usuário no início da execução.

[data_atual]: Data de emissão por extenso (gerada automaticamente).

Configuração por Módulo
Para adicionar ou alterar as colunas lidas, edite o dicionário CONFIG_MAPA dentro de cada arquivo gerador_*.py.

## 💻 Tecnologias Utilizadas

| Tecnologia | Finalidade |
| :--- | :--- |
| **Python** | Linguagem de programação principal. |
| **Pandas** | Leitura e manipulação da planilha Excel (`.xlsx`). |
| **python-docx** | Biblioteca para leitura, manipulação e substituição de texto em documentos Word (`.docx`). |
| **docx2pdf** | Conversão automática dos documentos gerados de DOCX para PDF. |
| **PyInstaller** | Empacotamento do código em um arquivo executável (`.exe`). |


Autor: Luan Azevedo 
GitHub: luanazevedo7
