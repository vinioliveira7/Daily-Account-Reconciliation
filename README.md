# Conciliador Diário — Banco do Brasil (`OFX` → `Excel`)

Sistema local com interface web leve em **Streamlit** e manipulação nativa de planilhas via **OpenPyXL** para importar extratos `.ofx` do **Banco do Brasil**, eliminar lançamentos já registrados, apoiar a classificação com base no histórico da planilha e incrementar os novos lançamentos após a última linha de um diário `.xlsx` local.

---

## 1. Contexto e Objetivo do Sistema

* **Problema resolvido:** Eliminar a digitação manual e repetitiva de entradas e saídas diárias do extrato bancário na planilha do diário financeiro.
* **Conta e formato de entrada:** Exclusivamente conta do **Banco do Brasil** no formato **OFX** (`.ofx`).
* **Destino e saída:** Planilha local no formato **Excel** (`.xlsx`), incrementando os novos registros logo após a última linha preenchida da aba principal (`Plan1`), preservando formatações, demais abas e fórmulas existentes.
* **Ambiente de execução:** 100% local na máquina do usuário, com interface web leve (Streamlit) e ambiente Python isolado (`.venv`) dentro da própria pasta do projeto.

---

## 2. Regras de Negócio e Mapeamento da Planilha (`Plan1`)

Com base na estrutura do arquivo de exemplo (`exemplo planilha do diario.xlsx`, aba `Plan1`), o sistema segue este mapeamento de colunas:

| Coluna | Cabeçalho / Papel | Regra no Sistema |
| :--- | :--- | :--- |
| **A** | `DATA` | Data do lançamento (`mm-dd-yy` no Excel; exibida em `DD/MM/YYYY` na revisão). |
| **B** | `CODIGO` | Código/categoria principal. Preenchido manualmente na revisão com apoio de sugestão e seleção de valores existentes ou criação de novo. |
| **C** | `SUB CODIGO` | Subcódigo/subcategoria. Preenchido manualmente na revisão com apoio de sugestão e seleção de valores existentes ou criação de novo. |
| **D** | `EVENTO` | Histórico do lançamento. Inicia preenchido com o **histórico original do banco** vindo do OFX para edição durante a revisão. |
| **E** | `EXERCÍCIO` | Mantido em branco (`None`) conforme o padrão da planilha. |
| **F** | *(Sem cabeçalho)* | Preenchido automaticamente com **`BB`** em todos os novos registros. |
| **G** | `TIPO` | Inserido/ajustado manualmente na hora da revisão (com apoio de sugestões/valores já usados). |
| **H** | `DESPESAS` | Valor numérico (`#,##0.00`) quando for saída/despesa; fica **em branco** quando for receita. |
| **I** | `RECEITAS` | Valor numérico (`#,##0.00`) quando for entrada/receita; fica **em branco** quando for despesa. |
| **J** | `SALDO` | Fórmula dinâmica no padrão `=J{linha_anterior}-H{linha_atual}+(I{linha_atual})` (`#,##0.00`). |

### Regras de Deduplicação e Sugestão
* **Deduplicação:** Uma transação do OFX é considerada duplicada quando a **assinatura normalizada do histórico** (texto sem acentos, em maiúsculas e com espaços normalizados) **e o valor absoluto** já existem na planilha (`EVENTO` + `DESPESAS`/`RECEITAS`). Itens duplicados são ignorados automaticamente.
* **Apoio na classificação:** O sistema compara o histórico original do OFX com os lançamentos já existentes na planilha (similaridade textual + sobreposição de palavras-chave relevantes + compatibilidade entre despesa e receita) para sugerir `CODIGO`, `SUB CODIGO`, `TIPO` e `EVENTO` usado anteriormente, mantendo o controle final manual na revisão.

---

## 3. Fluxo de Uso Diário

1. **Upload dos arquivos:** Na barra lateral, envie a planilha atual do diário (`.xlsx`) e o extrato do Banco do Brasil (`.ofx`), depois clique em **Carregar e Analisar Lançamentos**.
2. **Filtragem automática:** O sistema lê o contexto da planilha (última linha, saldo acumulado, listas de códigos/subcódigos/tipos e histórico), interpreta o OFX e descarta duplicidades.
3. **Revisão registro a registro:** Para cada lançamento novo, a tela exibe:
   * Histórico original do banco no OFX e tipo da transação no OFX;
   * Sugestão de classificação baseada no histórico (quando encontrada similaridade);
   * Campos editáveis de **Data**, **Código**, **Sub Código**, **Evento** (iniciando com o histórico original do banco), **Tipo**, **Despesas** e **Receitas** (com o campo oposto em branco) e prévia do **Saldo** após o lançamento.
4. **Ação individual:**
   * **Salvar Registro e Ir para o Próximo:** Valida que apenas Despesas ou Receitas esteja preenchido e adiciona o registro à fila de novos lançamentos.
   * **Pular este Registro:** Ignora o item atual e avança para o próximo.
5. **Exportação incremental:** Ao concluir todos os registros, exibe a tabela resumo com cálculo de saldo e disponibiliza o download do `.xlsx` com as novas linhas inseridas após a última linha existente.

---

## 4. Arquitetura e Organização do Projeto

As bibliotecas são instaladas **exclusivamente** dentro de `.venv` na raiz do projeto, mantendo o Python global intacto:

```text
conciliador_bb/
├── .venv/                  # Ambiente virtual isolado (não versionado)
├── data/
│   ├── entrada/            # Pasta opcional para armazenar .xlsx e .ofx recebidos
│   └── saida/              # Pasta opcional para armazenar planilhas geradas
├── src/
│   ├── __init__.py         # Inicialização do pacote Python
│   ├── ofx_parser.py       # Decodificação e extração de lançamentos do OFX do BB
│   ├── excel_handler.py    # Leitura do .xlsx, deduplicação, sugestões e gravação incremental
│   └── app.py              # Interface Streamlit, estado da sessão e fluxo de revisão
├── .gitignore              # Ignora .venv, caches e arquivos financeiros sensíveis
├── requirements.txt        # Dependências do projeto
└── rodar.bat               # Script auxiliar para criar/usar .venv e iniciar o app no Windows
```

---

## 5. Setup Isolado e Execução

Para garantir que nenhuma dependência seja instalada no Python global do sistema, utilize sempre o ambiente virtual `.venv` criado dentro da pasta do projeto.

### 5.1. Primeira configuração (Windows — PowerShell)
Abra o terminal na pasta raiz do projeto e execute:

```powershell
# 1. Cria o ambiente virtual isolado na pasta do projeto
python -m venv .venv

# 2. Ativa o ambiente virtual
.\.venv\Scripts\Activate.ps1

# 3. Atualiza o pip e instala as dependências exclusivamente dentro de .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

### 5.2. Primeira configuração (Linux / macOS)
```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install -r requirements.txt
```

### 5.3. Verificação do isolamento
Para confirmar que as bibliotecas estão instaladas apenas dentro do `.venv`:

```powershell
.\.venv\Scripts\python.exe -m pip list
```

### 5.4. Execução diária da aplicação
* **Via atalho no Windows:** Dê duplo clique em `rodar.bat` na raiz do projeto (o script cria o `.venv` caso não exista e inicia o servidor local automaticamente).
* **Via terminal (com `.venv` ativo ou direto pelo executável do ambiente):**
  ```powershell
  .\.venv\Scripts\python.exe -m streamlit run src\app.py
  ```
* **Acesso no navegador:** Abra `http://localhost:8501`.
* **Encerramento:** Feche a aba do navegador e pressione `Ctrl + C` na janela do terminal.

---

## 6. Log de Decisões e Evolução

* **Decisão 1 — Fonte e formato:** Extratos `.ofx` apenas do Banco do Brasil; planilha local `.xlsx` (`Plan1`).
* **Decisão 2 — Histórico e edição:** O histórico original do banco entra na coluna `EVENTO` (`Col D`) para ser editado durante a revisão; a comparação de duplicidade considera histórico normalizado e valor.
* **Decisão 3 — Colunas F e G:** Coluna `F` fixa em `"BB"`; coluna `G` (`TIPO`) preenchida/editada manualmente na revisão (com apoio de sugestões e opções já utilizadas).
* **Decisão 4 — Classificação:** Apoio automático por sugestão baseada no histórico da planilha, com preenchimento/confirmação manual registro a registro e botão de salvar individual.
* **Decisão 5 — Inserção e isolamento:** Novos registros entram após a última linha preenchida da planilha com fórmula de saldo na coluna `J`; arquitetura modular em `src/` com ambiente virtual `.venv` local e script `rodar.bat`.
* **Evolução futura (a registrar conforme novas etapas):**
  * **Navegação por `Enter` e campos de revisão:** Tecla `Enter` passa o foco para o próximo campo em vez de submeter; troca de `st.form` por `st.container(border=True)` para remover o aviso *"Press Enter to submit form"*; adição de `placeholder` dentro dos campos e remoção dos `selectbox` de códigos, subcódigos e tipos existentes.
  * **Aba de destino no Excel:** Alteração da leitura e gravação incremental de `Plan1` para a aba `DIARIO FINANCEIRO` (com busca tolerante e aviso caso a aba não exista).
  * **Correção de valores monetários no Excel:** Ajuste em `parse_currency` e na escrita das colunas `DESPESAS` (`H`), `RECEITAS` (`I`) e `SALDO` (`J`) para tratar separadores decimais/milhar corretamente e gravar números em `float` com formato `#,##0.00`.