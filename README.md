🏆 Gerador de Certificados Multi-Módulo (Python/DOCX)
Este é um projeto em Python desenvolvido para automatizar a geração de diferentes tipos de certificados (Oficinas, CIFA, FEESTI, CONTAAI) a partir de um único painel de controle e uma planilha Excel. O programa utiliza a biblioteca python-docx para substituir placeholders em modelos Word (.docx) e docx2pdf para a conversão final para PDF.

✨ Funcionalidades
Menu de Seleção: Permite escolher qual dos quatro módulos de certificado (Oficinas, CIFA, FEESTI, CONTAAI) será executado.

Modularidade: Cada tipo de certificado possui um módulo (.py) e um conjunto de configurações dedicado, facilitando a manutenção e a adição de novos modelos.

Dados Externos: Lê dados de uma planilha Excel (banco_de_dados.xlsx).

Geração em Lote: Opção de selecionar participantes específicos ou gerar certificados para todos os listados.

Conversão Automática: Converte os certificados de DOCX para PDF.

⚙️ Estrutura do Projeto
A organização das pastas é essencial para o funcionamento do executável:

├── main.py                     # Ponto de entrada e menu principal
├── motor_base.py               # Lógica de substituição, utilidades e tratamento PyInstaller
├── gerador_*.py                # Módulos específicos para cada tipo de certificado
│
├── dados/                      # Contém a fonte de dados (Planilha Excel)
│   └── banco_de_dados.xlsx
│
└── modelo/                     # Contém os templates Word
    ├── modelo_certificado_oficina.docx
    ├── modelo_certificado_cifa.docx
    └── ...

🛠️ Requisitos e Instalação
Requisitos de Ambiente
Para rodar o projeto a partir do código-fonte, você precisará ter o Python instalado (recomendado 3.8+).

Instalação de Dependências
Abra seu terminal na pasta do projeto e instale as bibliotecas necessárias:

pip install pandas python-docx docx2pdf openpyxl

Estrutura de Pastas
Para que o programa funcione (tanto o código quanto o executável), certifique-se de que a pasta dados/ e a pasta modelo/ existam e contenham os arquivos necessários:

dados/banco_de_dados.xlsx: Deve conter as abas (feesti, cifa, contaai, oficinas) com as colunas de dados (ex: nome, nome_aluno).

🚀 Como Usar
Prepare o Excel: Preencha o banco_de_dados.xlsx com os dados dos participantes, garantindo que os nomes das abas e das colunas correspondam às configurações nos arquivos gerador_*.py.

Execute o Programa: 
python main.py

Selecione a Opção: Digite o número correspondente ao tipo de certificado que deseja gerar (ex: 2 para CIFA).

Configure o Ano: Insira o ano que deve constar no certificado ([ano_atual]).

Selecione os Participantes: Escolha gerar para todos (S) ou digite os números dos participantes separados por vírgula.

Os certificados gerados em PDF serão salvos automaticamente em suas respectivas pastas de saída (ex: certificados_cifa_gerados).

✍️ Configurações e Placeholders
Placeholders Comuns nos Modelos DOCX
Todos os modelos .docx devem conter os seguintes marcadores de texto:

Placeholder,Origem,Função
[nome_completo],Coluna do Excel (Ex: nome ou nome_aluno),Nome do participante.
[ano_atual],Entrada manual do usuário no início da execução.,Ano de emissão do certificado.
[data_atual],Gerado automaticamente pelo motor_base.py.,"Data de emissão por extenso (Ex: ""4 de novembro de 2025"")."

Configuração por Módulo
Para adicionar ou alterar as colunas lidas, edite o dicionário CONFIG_MAPA dentro de cada arquivo gerador_*.py.

Autor: Luan Azevedo
GitHub: luanazevedo7

