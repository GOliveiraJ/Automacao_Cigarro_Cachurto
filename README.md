# Automação DOU — Atualização de Listas de Produtos Fumígenos (Word, PDF e Excel)

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=flat&logo=python&logoColor=white)
![Status](https://img.shields.io/badge/Status-Em%20Produção-22c55e?style=flat)
![Automação](https://img.shields.io/badge/Foco-RPA%20%2F%20DOU%20ANVISA-1F4E78?style=flat)

Automação em Python desenvolvida para processar semanalmente as Resoluções-RE do **Diário Oficial da União (DOU)** referentes a produtos fumígenos (GGTAB/ANVISA), atualizando automaticamente os documentos oficiais em **Word (`.docx`)**, exportando **PDFs limpos prontos para publicação (`.pdf`)** e mantendo uma **planilha única de monitoramento de prazos de caducidade (`.xlsx`)**.

---

## Principais Funcionalidades

* **Leitura inteligente de PDFs do DOU (Multi-modelos + OCR):**
  * Detecta automaticamente o layout de colunas da página (1, 2 ou 3 colunas) analisando a posição real das palavras, evitando cortes ou mistura de texto entre seções.
  * Suporta múltiplos formatos de data (Extrato Diário, cabeçalho oficial do DOU e fallback pelo código de autenticidade da Imprensa Nacional).
  * Aciona **OCR (`pytesseract`)** automaticamente quando encontra PDFs salvos como imagem/escaneados.
  * Filtra exclusivamente resoluções de **Produtos Fumígenos**, ignorando retificações (`RETIFICAÇÃO` / `Onde se lê:`) e outras gerências da ANVISA, com deduplicação automática por número de processo.
* **Atualização fiel dos documentos Word (`.docx`):**
  * Edita os documentos base preservando 100% do layout oficial (brasão, margens, rodapé, numeração de páginas, índice de empresas, decisões judiciais e recursos).
  * Clona o XML exato das linhas existentes para inserir novas marcas em **ordem alfabética** com a mesma fonte, bordas e numeração automática.
  * Padroniza a data no cabeçalho `(ATUALIZADA EM DD DE MÊS DE AAAA)` em **Calibri 9pt Negrito** nos dois documentos.
  * Separa automaticamente **Cigarros** (`cigarro com filtro`, `sem filtro`, `kretek`) de **Charutos e Diversos** (`charuto`, `cigarro de palha`, `fumo desfiado`, `fumo para narguilé`, etc.), extraindo medidas de charuto (ex.: `127 x 63`) para a coluna `TAMANHO`.
* **Preservação interna vs. PDF limpo para publicação:**
  * Mantém eventuais destaques amarelos de controle interno no arquivo **`.docx`**.
  * Gera o **`.pdf`** a partir de uma cópia temporária com **100% das marcações amarelas removidas** via XML (incluindo destaques dentro de hiperlinks no índice de empresas).
* **Verificação inteligente de atualização:**
  * Se o Word já estiver atualizado na data de hoje e sem pendências do DOU, o script não gera um novo `.docx` duplicado e pergunta no terminal se você deseja apenas gerar o PDF limpo.
* **Planilha única contínua de caducidades (`Controle_Produtos_Para_Cancelamento.xlsx`):**
  * Mantém e atualiza sempre o **mesmo arquivo Excel** (sem proliferar versões).
  * Organiza os produtos aguardando o término do prazo de 30 dias em **1 aba por tipo de produto** e **1 coluna por empresa**, com ordenação por urgência, legenda fixa e esquema de cores.

---

## Regras de Negócio Aplicadas

| Código / Assunto no DOU | Ação no Word | Observação |
| :--- | :--- | :--- |
| **6001 / 6071** (Deferimento de Registro) | Insere nova linha na tabela da empresa (ordem alfabética) | Se a empresa ainda não existir no Word, exibe alerta no checklist manual (o DOU não informa endereço/CEP). |
| **6012** (Cancelamento por Caducidade) | Mantém a marca e adiciona o texto oficial de recolhimento em **30 dias** (`Data do DOU + 30d`) | Passa a ser monitorada automaticamente no radar do terminal e na planilha Excel. |
| **6011** (Cancelamento Definitivo ANVISA) | Remove a linha do produto da tabela | Se a empresa ficar sem marcas, alerta no checklist manual para remoção do bloco e do índice. |
| **6003 / 6072** (Renovação) e **Retificações** | Ignorados | Não geram inclusão/exclusão nesta rotina. |

---

## Esquema de Cores da Planilha Excel

A planilha `Controle_Produtos_Para_Cancelamento.xlsx` exibe uma legenda fixa no topo de todas as abas e classifica cada produto conforme a data limite de recolhimento:

| Cor | Status | Regra de Prazo | Ação Esperada |
| :--- | :--- | :--- | :--- |
| **Vermelho** | `VENCIDO` | Prazo de 30 dias já expirou (`< 0 dias`) | Remover o produto definitivamente do Word |
| **Laranja** | `CRÍTICO` | Vence entre **0 e 7 dias** | Monitorar remoção para a próxima segunda-feira |
| **Amarelo** | `ATENÇÃO` | Vence entre **8 e 15 dias** | Em contagem intermediária |
| **Verde** | `NO PRAZO` | Mais de **15 dias** restantes | Acompanhamento regular |

---

## Estrutura de Pastas

```text
Projeto_Listas_ANVISA/
├── atualizar_listas_word.py                        # Script principal da automação
├── requirements.txt                                # Dependências Python
├── README.md                                       # Esta documentação
├── Lista de Cigarros_AAAA-MM-DD.docx               # Arquivo Word mais recente (Cigarros)
├── Lista de Charutos e diversos_AAAA-MM-DD.docx    # Arquivo Word mais recente (Charutos e Diversos)
├── Controle_Produtos_Para_Cancelamento.xlsx        # Planilha única gerada/atualizada pelo robô
├── arquivos_dou/                                   # Pasta de entrada: PDFs do DOU da semana
│   ├── RE_XXXX_Deferimento.pdf
│   └── RE_YYYY_Caducidade.pdf
└── saida/                                          # Criada automaticamente com os arquivos finais
    ├── Relação de Cigarros - AAAA-MM-DD.docx
    ├── Relação de Cigarros - AAAA-MM-DD.pdf
    ├── Relação de Charutos e Diversos - AAAA-MM-DD.docx
    └── Relação de Charutos e Diversos - AAAA-MM-DD.pdf