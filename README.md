# Automação DOU — Atualização de Listas de Produtos Fumígenos (Word, PDF e Excel)

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=flat&logo=python&logoColor=white)
![Status](https://img.shields.io/badge/Status-Em%20Produção-22c55e?style=flat)
![Automação](https://img.shields.io/badge/Foco-RPA%20%2F%20DOU%20ANVISA-1F4E78?style=flat)

Automação em Python desenvolvida para processar semanalmente as Resoluções-RE do **Diário Oficial da União (DOU)** referentes a produtos fumígenos (GGTAB/ANVISA), atualizando automaticamente os documentos oficiais em **Word (`.docx`)**, realizando **auditoria e saneamento assistido da base**, exportando **PDFs limpos prontos para publicação (`.pdf`)** e mantendo uma **planilha única de monitoramento de prazos de caducidade (`.xlsx`)**.

---

## Principais Funcionalidades

* **Leitura inteligente de PDFs do DOU (Multi-modelos + OCR):**
  * Detecta automaticamente o layout de colunas da página (1, 2 ou 3 colunas) analisando a posição real das palavras, preservando o início de cada coluna e evitando mistura de texto entre seções.
  * Suporta múltiplos formatos de data (Extrato Diário, cabeçalho oficial do DOU e fallback pelo código de autenticidade da Imprensa Nacional).
  * Aciona **OCR (`pytesseract`)** automaticamente quando encontra PDFs salvos como imagem/escaneados.
  * Filtra exclusivamente resoluções de **Produtos Fumígenos**, com deduplicação automática por número de processo.
* **Alertas de Retificação e Sinalização de Indeferimentos:**
  * Extrai e exibe no terminal todos os pares **`Onde se lê:` / `Leia-se:`** dos blocos de **RETIFICAÇÃO** da GGTAB para conferência manual rápida (ex.: ajustes de embalagem ou correções de nº de processo).
  * Sinaliza no resumo do terminal os **indeferimentos** da edição (sem alterar o Word automaticamente, respeitando eventuais recursos administrativos com efeito suspensivo).
* **Auditoria e Saneamento Assistido do Word Base (CNPJs e Duplicatas):**
  * **Padronização assistida de CNPJs (`XX.XXX.XXX/XXXX-XX`):** identifica CNPJs com 14 dígitos válidos fora da máscara oficial e pergunta no terminal se deseja padronizá-los automaticamente, preservando fonte, tamanho e negrito originais no Word e no PDF. CNPJs realmente inválidos (quantidade incorreta de dígitos ou falha no dígito verificador módulo 11) não são alterados e seguem para o checklist manual.
  * **Exclusão assistida de empresas duplicadas:** detecta blocos duplicados com o **mesmo CNPJ**, **mesmos produtos (processos)** e **mesmo endereço** (normalizando abreviações como `R`/`RUA`, acentos e CEP). Ao confirmar (`S`), remove o bloco repetido do corpo, exclui a entrada correspondente no índice (`EMPRESAS`) preservando a estrutura XML do campo `TOC` e **renumera todo o índice sequencialmente** (`1.`, `2.`, ..., `N.`) sem deixar falhas visuais no PDF. Caso o mesmo CNPJ apareça com produtos ou endereços divergentes, o script não remove e sinaliza para revisão manual.
* **Atualização fiel dos documentos Word (`.docx`):**
  * Edita os documentos base preservando 100% do layout oficial (brasão, margens, rodapé, numeração de páginas, índice de empresas, decisões judiciais e recursos).
  * Clona o XML exato das linhas existentes para inserir novas marcas em **ordem alfabética** com a mesma fonte, bordas e numeração automática.
  * Padroniza a data no cabeçalho `(ATUALIZADA EM DD DE MÊS DE AAAA)` em **Calibri 9pt Negrito** nos dois documentos.
  * Separa automaticamente **Cigarros** (`cigarro com filtro`, `sem filtro`, `kretek`) de **Charutos e Diversos** (`charuto`, `cigarro de palha`, `fumo desfiado`, `fumo para narguilé`, etc.), extraindo medidas de charuto (ex.: `127 x 63`) para a coluna `TAMANHO`.
  * **Mapeamento exato de empresas:** associa cada tabela ao parágrafo não-vazio imediatamente anterior ao `CNPJ:`, garantindo precisão mesmo para empresas sem sufixos societários (`LTDA`, `ME`, `EPP`).
* **Preservação interna vs. PDF limpo para publicação:**
  * Mantém eventuais destaques amarelos de controle interno no arquivo **`.docx`**.
  * Gera o **`.pdf`** a partir de uma cópia temporária com **100% das marcações amarelas removidas** via XML (incluindo destaques dentro de hiperlinks no índice de empresas).
* **Remoção assistida de caducidades vencidas (> 30 dias):**
  * Detecta automaticamente produtos cujo prazo de 30 dias de recolhimento já expirou e pergunta no terminal se você deseja removê-los do Word, refletindo a atualização no PDF limpo e na planilha Excel.
* **Verificação inteligente de atualização e arquivamento de PDFs:**
  * Se o Word já estiver atualizado na data de hoje, sem correções aplicadas e sem pendências do DOU, não gera um `.docx` duplicado e pergunta se você deseja gerar apenas o PDF limpo.
  * Ao final, oferece mover os PDFs já lidos para **`arquivos_dou/processados/`**, evitando releituras lentas nas semanas seguintes.
* **Planilha única contínua de caducidades (`Controle_Produtos_Para_Cancelamento.xlsx`):**
  * Mantém e atualiza sempre o **mesmo arquivo Excel** (sem proliferar versões).
  * Organiza os produtos em **1 aba por tipo de produto** e **1 coluna por empresa**, ordenados por urgência, com legenda fixa e esquema de cores.
* **Controle visual de alterações no Word vs. PDF limpo para publicação:**
  * Ao gerar uma nova versão do **`.docx`**, remove automaticamente os destaques amarelos da semana anterior e marca em **amarelo exclusivamente o que mudou nesta edição** (novos registros inseridos, avisos de caducidade adicionados, CNPJs padronizados, data atualizada do cabeçalho e empresas alteradas no índice `EMPRESAS`).
  * Gera o **`.pdf`** a partir de uma cópia temporária com **100% das marcações amarelas removidas** via XML (corpo, tabelas, cabeçalho e hiperlinks do índice), mantendo o arquivo oficial intacto para publicação.

---

## Regras de Negócio Aplicadas

| Código / Evento | Ação no Word / Terminal | Observação |
| :--- | :--- | :--- |
| **6001 / 6071** (Deferimento de Registro) | Insere nova linha na tabela da empresa (ordem alfabética) | Se a empresa ainda não existir no Word, exibe alerta no checklist manual (o DOU não informa endereço/CEP). |
| **6012** (Cancelamento por Caducidade) | Mantém a marca e adiciona o texto oficial de recolhimento em **30 dias** (`Data do DOU + 30d`) | Monitorada automaticamente no radar do terminal e no Excel; após vencer, entra na **remoção assistida**. |
| **6011** (Cancelamento Definitivo ANVISA) | Remove a linha do produto da tabela | Se a empresa ficar sem marcas, alerta no checklist manual para remoção do bloco e do índice. |
| **Indeferimentos** (RE de Indeferimento) | Apenas sinalização informativa no terminal | Não altera o Word automaticamente devido à possibilidade de recurso com efeito suspensivo. |
| **Retificações** (`Onde se lê` / `Leia-se`) | Exibe alerta comparativo no terminal | Facilita conferência manual de ajustes de embalagem ou número de processo. |
| **CNPJ fora do padrão** (no `.docx` base) | Pergunta (`S/N`) se deseja formatar para `XX.XXX.XXX/XXXX-XX` | Aplica apenas em CNPJs com 14 dígitos válidos (módulo 11); inválidos vão para o checklist manual. |
| **Empresa duplicada** (no `.docx` base) | Pergunta (`S/N`) se deseja excluir o bloco repetido e renumerar o índice | Só oferece exclusão automática quando **CNPJ, produtos e endereço** coincidem integralmente. |
| **6003 / 6072** (Deferimento de Renovação) | Ignorados | Produtos já constam nas listas oficiais. |

---

## Esquema de Cores da Planilha Excel

A planilha `Controle_Produtos_Para_Cancelamento.xlsx` exibe uma legenda fixa no topo de todas as abas e classifica cada produto conforme a data limite de recolhimento:

| Cor | Status | Regra de Prazo | Ação Esperada |
| :--- | :--- | :--- | :--- |
| **Vermelho** | `VENCIDO` | Prazo de 30 dias já expirou (`< 0 dias`) | Remover definitivamente (pode usar a remoção assistida no terminal) |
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
│   ├── RE_YYYY_Caducidade.pdf
│   └── processados/                                # Criada automaticamente se optar por arquivar os PDFs lidos
└── saida/                                          # Criada automaticamente com os arquivos finais
    ├── Relação de Cigarros - AAAA-MM-DD.docx
    ├── Relação de Cigarros - AAAA-MM-DD.pdf
    ├── Relação de Charutos e Diversos - AAAA-MM-DD.docx
    └── Relação de Charutos e Diversos - AAAA-MM-DD.pdf