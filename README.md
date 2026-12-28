# Buscar_andamento_com_nome-cnpj
Automação em Python para captura de citações, intimações e distribuição de novas ações por nome/CNPJ via API do DJEN (PJe), com validação de data de ajuizamento no DataJud (CNJ) e exportação de planilhas consolidadas em Excel.

# Bot DJEN — Captura de Citações, Intimações e Distribuição de Ações

Automação em Python para monitorar **citações e intimações** e identificar **novas ações distribuídas** a partir de uma planilha de empresas, CNPJs e termos de busca.

O projeto consulta a API pública do **DJEN** (Diário de Justiça Eletrônico Nacional — `comunicaapi.pje.jus.br`), que traz os destinatários (partes), órgão julgador, classe, tipo de comunicação e o teor completo das publicações.

---

## Funcionalidades

- **Leitura flexível de termos:** importa planilha `.xlsx`, `.csv` ou `.txt` com empresas, CNPJs e variações de nomes (removendo sufixos como `S/A`, `LTDA`, `SPE` e separando nomes compostos).
- **Atribuição inteligente de empresa:** vincula cada publicação ao grupo correto priorizando o termo mais específico (evitando colisões entre empresas do mesmo grupo).
- **Controle de taxa adaptativo:** limitador compartilhado entre threads com *retry* automático e backoff em erros `429` e `5xx`.
- **Diagnóstico automático:** valida se a API do DJEN está respondendo e se o filtro `nomeParte` está ativo antes de iniciar a coleta.
- **Classificação automática do teor:**
  - Natureza (`CITAÇÃO` ou `INTIMAÇÃO`) e flag para ordens de citação (`cite-se`).
  - Identificação de **prazo**, **tutela/liminar** (com trecho para conferência) e **audiência designada** (data e hora).
  - Extração de **polo ativo/passivo**, **comarca** e **UF**.
- **Exportação de 3 planilhas Excel** (salvas em `Downloads`):
  1. `INTIMAÇÕES ENERGIA DISP dd.mm.aaaa.xlsx` — base de intimações no layout padrão (7 colunas).
  2. `ENERGIA - CONSOLIDADO CNPJ - CÍVEL - dd.mm.aaaa.xlsx` — aba `PAINEL` com totalizadores por empresa/UF e uma aba por empresa listando processos novos (com citação no ano corrente marcados como *"DISTRIBUIÇÃO A CONFIRMAR"*).
  3. `APOIO_CONFERENCIA_dd.mm.aaaa.xlsx` — abas `DETALHES`, `REVISAR` (canceladas ou não confirmadas) e `RESUMO_TERMOS` (status da coleta por termo/dia).

---

## Estrutura do Projeto

```text
.
├── bot_djen_citacoes_intimacoes.py   # Funções principais (leitura, DJEN, classificação e exportação)
└── rodar_paralelo_djen.py            # Script de execução paralela com painel e checkpoint
