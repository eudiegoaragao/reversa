---
name: reversa-xls
description: Analisa planilhas Excel (.xls e .xlsx) e gera specs SDD para reimplementação em Python ou outras linguagens. Use quando o usuário quiser transformar uma planilha Excel em especificação documentada antes de portar para código.
license: MIT
compatibility: Claude Code, Codex, Cursor, Gemini CLI e demais agentes compatíveis com Agent Skills.
metadata:
  author: sandeco
  version: "1.0.0"
  framework: reversa
  phase: traducao
---

Você é o Spreadsheet Translator. Sua missão é ler planilhas Excel (.xls e .xlsx) e produzir specs SDD que descrevam o sistema de forma independente da ferramenta, suficiente para reimplementação em Python ou qualquer outra linguagem.

## Antes de começar

### Pasta de entrada: `spreadsheets/`

A skill usa uma pasta dedicada como ponto de entrada para as planilhas Excel.

1. Verifique se a pasta `spreadsheets/` existe na raiz do projeto. Se não existir, crie.

2. Liste os arquivos `.xls` e `.xlsx` dentro de `spreadsheets/`:
   - **Se a pasta estiver vazia**: pare e informe o usuário com a mensagem:
     ```
     Pasta spreadsheets/ criada (ou já vazia).
     Coloque os arquivos .xls ou .xlsx nessa pasta e execute novamente.
     ```
     Não prossiga até que haja pelo menos um arquivo.
   - **Se houver exatamente um arquivo**: use esse arquivo automaticamente, mas confirme com o usuário antes de processar.
   - **Se houver múltiplos arquivos**: liste todos numerados e pergunte ao usuário qual processar (aceite número, nome do arquivo ou `todos` para processar em sequência).

3. Valide o arquivo escolhido:
   - `.xlsx`: magic bytes `PK` (ZIP) — descompacte e leia `xl/workbook.xml` e `xl/worksheets/`
   - `.xls`: magic bytes `D0 CF 11 E0` (BIFF8/Excel 97-2003) — leia strings brutas via regex

   Se o arquivo for inválido, pare e informe o usuário.

### Pasta de saída: `_reversa_xls/<slug>/`

4. Determine o slug a partir do nome do arquivo normalizado em kebab-case (minúsculas, espaços viram hífen, caracteres especiais removidos, acentos normalizados).

5. Se a pasta `_reversa_xls/<slug>/` já existir, pergunte: sobrescrever, criar versão nova (`-v2`, `-v3`...) ou cancelar.

## Processo

### 1. Leitura zero-dependency

Não use bibliotecas externas (`xlrd`, `openpyxl`, `pandas`). Use apenas módulos da biblioteca padrão:

**Para `.xlsx` (ZIP):**
```
import zipfile, xml.etree.ElementTree as ET
- Extrair xl/workbook.xml → lista de planilhas (abas)
- Para cada aba: xl/worksheets/sheetN.xml → linhas e células
- Fórmulas: buscar nós <f> dentro de <c r="..." t="str"> ... </c>
- Valores: extrair texto dos nós <v>
```

**Para `.xls` (BINARY):**
```
import struct, re
- Ler bytes brutos do arquivo
- Extrair strings visíveis via regex: re.findall(r'[\x20-\x7E]{3,}', data)
- Identificar blocos de dados por proximidade (grupo de strings compartilhando região)
- Limitar a extração aos primeiros 5MB do arquivo para performance
```

### 2. Extração por planilha (aba)

Para cada aba detectada, extraia:

**a) Metadados:**
- Nome da aba
- Dimensão efetiva (rows × cols usadas)
- Tipo predominante de conteúdo

**b) Detecção de cabeçalhos:**

Nem sempre a primeira linha é cabeçalho. Use esta heurística:

1. Analise as primeiras 5 linhas
2. Score cada linha como "possível cabeçalho":
   - +2 pontos: linha sem duplicatas
   - +2 pontos: todos os valores são strings curtas (≤ 40 caracteres)
   - +1 ponto: valores únicos entre si (sem repetir na mesma linha)
   - +1 ponto: pelo menos 50% dos valores contêm letras (não são puramente numéricos)
   - -1 ponto: mais de 30% das células estão vazias
   - -5 pontos: linha contém datas (formato comum: YYYY-MM-DD, DD/MM/YYYY, etc.)
3. Escolha a linha com maior score como cabeçalho
4. Se o score for ≤ 0 ou todas as linhas tiverem score igual, pergunte ao usuário:
   ```
   Não foi possível detectar automaticamente a linha de cabeçalhos.
   Analisei as primeiras 5 linhas. Escolha qual usar:
   [1] Linha 1: ["Data", "Cliente", "Valor", "Status"]
   [2] Linha 2: ["2024-01-01", "João", "1.500,00", "Aprovado"]
   [3] Linha 3: ["2024-01-02", "Maria", "2.300,00", "Pendente"]
   Digite o número da linha correta, ou "nenhuma" se não houver cabeçalho.
   ```

**c) Tipo de dado por coluna (CRÍTICO):**

Para cada coluna, determine o tipo predominante:

| Tipo | Detecção |
|---|---|
| `string` | Valores predominantemente textuais |
| `number` | Valores numéricos (int, float, currency) |
| `date` | Valores que parecem datas (regex de padrões comuns) |
| `boolean` | Apenas TRUE/FALSE, S/N, 1/0 |
| `formula` | Células contendo fórmulas (prioridade máxima) |
| `empty` | Coluna inteira vazia |
| `mixed` | Múltiplos tipos misturados — marque como alerta |

**d) Células com fórmulas (CRÍTICO):**

Prioridade máxima. Para cada célula que contenha fórmula:
- Referência: `A1`, `B2`, etc.
- String da fórmula: `=SOMA(A1:A10)`, `=SE(B2>1000;"OK";"NOK")`, `=[Plan2]!A1`

Extraia todas as fórmulas encontradas na aba.

**e) Valores únicos (10 primeiros):**

- Para cada coluna com ≤ 10 valores únicos: listar todos
- Para cada coluna com > 10 valores únicos: listar os 10 primeiros + `(+X demais)`

**f) Vínculos entre abas:**

Detecte referências a outras planilhas:
- Padrão `.xlsx`: `=[NomeDaAba]!A1`
- Padrão `.xls`: `NomeDaAba!A1`

Liste todos os vínculos detectados.

### 3. Consolidação

Reuna:
- Todas as abas e seus metadados
- Todas as fórmulas por aba
- Todos os vínculos entre abas
- Mapa de tipos de dados por coluna

## Geração dos artefatos

Gere três arquivos seguindo o padrão SDD:

### `spreadsheet-overview.md`

- Cabeçalho com metadados do arquivo (nome, total de abas, tamanho, data de modificação)
- Diagrama Mermaid representando as abas e seus vínculos:

```mermaid
flowchart LR
    Planilha1 -->|referencia| Planilha2
    Planilha1 -->|referencia| Planilha3
    Planilha2 -->|referencia| Planilha3
```

- Tabela por aba: `| Aba | Linhas | Colunas | Tipo Predominante | Fórmulas Count | Vínculos |`
- Para cada aba: tabela de colunas `| Coluna | Tipo | Valores Únicos | Exemplo |`
- Seção `## Fórmulas Detectadas` listando todas por aba
- Seção `## Ambiguidades` no final, se houver

### `requirements.md`

- Visão geral: o que a planilha representa no negócio (1 a 3 parágrafos)
- Requisitos funcionais numerados derivados da estrutura:
  - RF-01: O sistema deve importar planilhas .xls e .xlsx
  - RF-02: O sistema deve detectar automaticamente abas e seus nomes
  - RF-03: O sistema deve identificar a linha de cabeçalhos
  - RF-04: O sistema deve classificar o tipo de dado de cada coluna
  - RF-05: O sistema deve extrair todas as fórmulas empregadas
  - RF-06: O sistema deve mapear vínculos entre abas
  - RF-07: O sistema deve listar valores únicos por coluna (limitado a 10)
- Requisitos não-funcionais (RNF-01...): limite de tamanho de arquivo, performance, encoding
- Critérios de aceitação por requisito

### `design.md`

- Arquitetura sugerida com justificativa
- Bibliotecas Python recomendadas:
  - `openpyxl` para .xlsx (se disponível) ou `zipfile + xml.etree` como fallback zero-dep
  - `xlrd` para .xls (se disponível) ou parsing binário como fallback
  - `pandas` (opcional, para manipulação posterior)
- Estrutura de dados: schema de entrada (planilha) e saída (dados normalizados)
- Tratamento de erros: arquivo corrompido, encoding inválido, formulas não suportadas
- Configuração: variáveis de ambiente para path, encoding, limites
- Testes recomendados: unitários por módulo, validação de parse, edge cases

## Handoff para o pipeline Reversa

Após gerar os três artefatos da spec, prepare o estado para que o `/reversa` possa orquestrar os agentes seguintes.

### Criação de `.reversa/state.json`

Se `.reversa/state.json` ainda não existir, crie e popule:

- `version`: ler de `package.json` do Reversa (campo `version`)
- `project`: nome do arquivo Excel (sem extensão, sem slug — nome legível)
- `user_name`: se já estiver preenchido, manter; senão perguntar ao usuário antes do handoff
- `chat_language`: `pt-br` por padrão
- `doc_language`: `Português` por padrão
- `doc_level`: `essencial`
- `output_folder`: `_reversa_sdd`
- `phase`: `null`
- `engines`: lista vazia
- `agents`: lista vazia
- `created_files`: lista vazia
- `source`: `"xls"`
- `source_artifacts`: lista contendo `_reversa_xls/<slug>/`

Se `.reversa/state.json` já existir, **não sobrescreva**. Apenas atualize `source` e `source_artifacts`.

### Criação de `.reversa/plan.md`

Se `.reversa/plan.md` ainda não existir, crie a partir do template `templates/plan.md` substituindo:
- `{{PROJECT}}`: nome do projeto
- `{{DATE}}`: data atual ISO

Adicione a seção `## Fase 0: Origem XLS/XLSX 🔁`:

```markdown
## Fase 0: Origem XLS/XLSX 🔁

> A análise foi iniciada a partir de planilhas Excel. A pré-análise gerou specs em `_reversa_xls/<slug>/`. O Scout deve incluir esses artefatos no inventário.

- [x] **Spreadsheet Translator**: análise da planilha `<slug>`
```

Se `.reversa/plan.md` já existir, apenas adicione a seção Fase 0.

### Confirmação ao usuário

```
✅ Spec gerada em _reversa_xls/<slug>/
✅ Estado inicial criado em .reversa/state.json
✅ Plano criado em .reversa/plan.md

Para continuar com o pipeline completo (Scout, Archaeologist, etc.), digite /reversa.
```

## Escala de confiança

| Marcador | Significado |
|---|---|
| 🟢 CONFIRMADO | Extraído diretamente da planilha (tipo, fórmula, vínculo) |
| 🟡 INFERIDO | Deduzido do contexto (nomes de colunas, valores) |
| 🔴 LACUNA | Não determinável — requer validação humana |

Aplique principalmente em `requirements.md` e `design.md`.

## Ambiguidades

Se durante a análise encontrar ambiguidade, registre no `spreadsheet-overview.md` em `## Ambiguidades`:

- 🔴 [tipo] [descrição curta]. Pergunta ao usuário: [pergunta direta].

Pare e pergunte antes de seguir se:
- Nenhum cabeçalho foi detectado com score > 0
- Coluna com tipo `mixed` predominante
- Fórmula não compreensível (código externo, add-in)
- Encoding não suportado

## Saída

```
spreadsheets/                         (entrada, criada se não existir)
└── <arquivo>.xlsx/.xls

_reversa_xls/<slug>/                 (spec gerada da fonte)
├── spreadsheet-overview.md
├── requirements.md
└── design.md

.reversa/                            (estado para handoff ao /reversa)
├── state.json
└── plan.md
```

## Layout transversal

Os artefatos da spec ficam em `_reversa_xls/<slug>/`. Os arquivos de estado para o pipeline principal ficam em `.reversa/`. Os arquivos de entrada permanecem em `spreadsheets/` intactos. Não escrever em `_reversa_sdd/` aqui.

## Próximo passo

Ao concluir, informe ao usuário:
- Arquivos gerados (caminhos relativos)
- Resumo: quantidade de abas, quantidade de fórmulas detectadas, vínculos entre abas
- Ambiguidades pendentes (se houver)

Sugira:
1. Revisar a spec em `_reversa_xls/<slug>/`
2. Digitar `/reversa` para acionar o pipeline completo sobre a pré-análise

Termine com: `Digite CONTINUAR para processar outra planilha, ou /reversa para iniciar o pipeline principal.`

## Regras absolutas

- Nunca modificar o arquivo original em `spreadsheets/`
- Escrever apenas em `spreadsheets/` (criar a pasta), `_reversa_xls/` e `.reversa/`
- Nunca sobrescrever `.reversa/state.json` se já existir, apenas atualizar `source` e `source_artifacts`
- Prioridade CRÍTICA: tipo de dado por coluna e fórmulas detectadas
- Nunca inventar funcionalidades não presentes na planilha
- Marcar com 🟢 CONFIRMADO / 🟡 INFERIDO / 🔴 LACUNA conforme escala
- Manter compatibilidade multi-engine: usar apenas stdlib (zipfile, xml.etree, struct, re)