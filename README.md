README.md — Anonimização de Processos Jurídicos (MVP)
🔒 Supressão • Hashing • Ruído Laplace • PDFs • Métricas • Relatórios • Gráficos
📘 Visão Geral

Este projeto implementa um pipeline completo de anonimização de documentos jurídicos no formato .docx, utilizando três técnicas:

Supressão — remoção/substituição direta de dados sensíveis

Hashing (SHA-256) — substituição determinística preservando unicidade

Ruído Laplace — adição de ruído controlado para números conforme privacidade diferencial

Ao final do processamento, o sistema:

Gera PDFs anonimizados por técnica

Gera gráficos comparativos (nível, precisão, perda, radar)

Gera um PDF de relatório consolidado

Produz um DataFrame com todas as métricas

Permite configuração via JSON para adicionar termos sensíveis extras

Este projeto foi desenvolvido como MVP para demonstração ao cliente, mas com padrão de código profissional e extensível.

📂 Estrutura do Projeto
anonimizacao-processos/
│
├── anonimizador/
│   ├── anonimiza.py              # núcleo do sistema
│   └── config_anonimizacao.json  # termos sensíveis extras
│
├── exemplos/
│   └── teste.docx                # arquivo de teste
│
├── notebooks/
│   └── analise_tecnicas.ipynb    # análise original do cliente
│
├── referencias/                  # notebooks do cliente convertidos
│   ├── hashing.py
│   ├── ruido.py
│   └── supressao.py
│
├── resultados/                   # PDFs e gráficos gerados automaticamente
│   ├── hashing/
│   ├── ruido/
│   ├── supressao/
│   └── graficos/
│
├── run.py                        # CLI para processar os arquivos
├── requirements.txt
└── README.md

⚙️ Instalação
1. Criar ambiente virtual (recomendado)
python -m venv .venv
source .venv/bin/activate        # Linux / Mac
.venv\Scripts\activate           # Windows

2. Instalar dependências
pip install -r requirements.txt
Como Executar
📌 Processar um único arquivo DOCX
python run.py --docx exemplos/teste.docx

📌 Processar todos os arquivos .docx da pasta exemplos/
python run.py --entrada-dir exemplos

📌 Definir epsilon customizado para ruído Laplace
python run.py --docx exemplos/teste.docx --epsilon 0.1

📌 Usar arquivo de configuração JSON externo
python run.py --config config_anonimizacao.json

🛠️ O que o sistema produz

Ao processar o documento, o script cria automaticamente a pasta:

resultados/


Dentro dela serão criados:

📄 PDFs anonimizados
resultados/
 ├── supressao/arquivo_SUPRIMIDO.pdf
 ├── hashing/arquivo_HASHING.pdf
 └── ruido/arquivo_RUIDO_ln2.pdf

📊 Gráficos gerados
resultados/graficos/
 ├── arquivo_grafico_nivel_anonimizacao.png
 ├── arquivo_grafico_precisao.png
 ├── arquivo_grafico_perda_informacao.png
 ├── arquivo_grafico_radar_indicadores.png
 └── arquivo_grafico_categorias_tecnicas.png

📝 Relatório consolidado
resultados/arquivo_relatorio_metricas.pdf

📐 Como funciona cada técnica
🔴 1. Supressão

Remove dados sensíveis por substituição direta, incluindo:

CPF (mascarado e numérico)

RG

Datas

Emails

Nomes em caixa alta

Nomes após rótulos (Nome:, Nome completo:)

Termos sensíveis configuráveis (config_anonimizacao.json)

Retorna métricas como:

total de itens suprimidos

% de modificação do texto

categorias suprimidas (CPF, RG, Nome, Termos Sensíveis)

🟣 2. Hashing (SHA-256)

Transforma CPFs, RGs e identificadores numéricos em hashes irreversíveis.

Preserva:

unicidade

comparabilidade

integridade dos grupos

Métricas geradas:

total de tokens hashados

quantidade de tokens distintos

impacto no tamanho do texto

taxa de anonimização

🔵 3. Ruído Laplace

Aplica ruído aleatório a números inteiros com base em um parâmetro ε (epsilon).

Quanto menor o epsilon:

maior o ruído

maior o nível de privacidade

Métricas geradas:

quantidade de valores alterados

MSE (erro quadrático médio)

desvio médio

desvio máximo

impacto no texto

📊 Indicadores Comparativos

Depois das métricas brutas, o sistema calcula automaticamente indicadores normalizados entre 0 e 1:

Nível de anonimização

Precisão

Perda de informação

Além disso, gera gráficos que ajudam na interpretação dos resultados.

🧩 Configuração via JSON

Arquivo: anonimizador/config_anonimizacao.json

Exemplo:

{
    "termos_sensiveis_extra": [
        "hipertensão",
        "biometria facial",
        "doença rara"
    ]
}


Esses termos serão substituídos como [DADO_SENSIVEL_SUPRIMIDO].

🧪 Notebooks de referência

Dentro de /referencias/ estão as versões reconstruídas dos notebooks originais do cliente:

supressao.py

hashing.py

ruido.py

Foram usados apenas como material de estudo, sem reutilização direta do código, garantindo anti-plágio.

🚀 Tecnologias Utilizadas

Python 3.10+

python-docx

reportlab

numpy

pandas

matplotlib

docx2pdf (opcional)

📌 Comandos úteis

Reinstalar dependências:

pip install --upgrade -r requirements.txt


Rodar tudo com epsilon custom + config JSON:

python run.py --entrada-dir exemplos --epsilon 0.05 --config anonimizador/config_anonimizacao.json

🤝 Contribuição

Pull requests são bem-vindos.
Sugestões de novas técnicas de anonimização (k-anonymity, tokenização, subword hashing, etc.) podem ser abertas via Issue.

📜 Licença

Este projeto é distribuído sob a licença MIT.