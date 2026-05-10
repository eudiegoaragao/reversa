# XLS vs XLSX: Comparativo Técnico

## Visão Geral

| Aspecto | .xls (BIFF) | .xlsx (Office Open XML) |
|---------|-------------|-------------------------|
| **Formato** | Binário proprietário | ZIP + XML (padrão ISO 29500) |
| **Magic bytes** | `D0 CF 11 E0` | `50 4B` (PK) |
| **Extensão antiga** | Excel 97-2003 (.xls) | Excel 2007+ (.xlsx) |
| **Tamanho máximo** | 65.536 linhas × 256 colunas | 1.048.576 linhas × 16.384 colunas |
| **Suporte a fórmulas** | Básico | Completo com Named Ranges |

## .xls — BIFF (Binary Interchange File Format)

### Estrutura interna

O formato .xls é um arquivo binário com estrutura OLE2 Compound Document.

**Blocos principais:**
- BOF (Beginning of File) — identificação do stream
- BUNDESHSARE — índice de todos os registros
- ROW, BLANK, MULBLANK — dados de células
- FORMULA — fórmulas (em binário)
- EOF — fim do stream

### Como ler sem bibliotecas

```
1. Ler os primeiros 8 bytes → verificar D0 CF 11 E0 A1 B1 1A E1
2. Extrair strings visíveis via regex: [\\x20-\\x7E]{3,}
3. Strings aparecem em sequências próximas ao conteúdo real
4. Fórmulas aparecem como blocos de bytes específicos (tipo 0x0006)
5. Limitar leitura aos primeiros 5MB para performance
```

**Limitações:**
- Datas armazenadas como números serial (dias desde 1900-01-01)
- Codificação pode variar (latin1, UTF-16LE)
- Fórmulas não são facilmente extraíveis em texto puro

### Regex para extração de strings

```python
import re

def extract_strings_xls(filepath, max_bytes=5*1024*1024):
    with open(filepath, 'rb') as f:
        data = f.read(max_bytes)
    # Strings ASCII visíveis (3+ chars)
    strings = re.findall(rb'[\x20-\x7E]{3,}', data)
    return [s.decode('latin-1') for s in strings]
```

## .xlsx — Office Open XML (ZIP + XML)

### Estrutura interna

```
workbook.xlsx (ZIP)
├── [Content_Types].xml
├── xl/
│   ├── workbook.xml          ← lista de planilhas (abas)
│   ├── styles.xml            ← estilos (fontes, cores, formatos)
│   ├── sharedStrings.xml     ← strings compartilhadas
│   └── worksheets/
│       ├── sheet1.xml         ← dados da aba 1
│       ├── sheet2.xml         ← dados da aba 2
│       └── ...
└── _rels/
    └── workbook.xml.rels     ← relacionamentos
```

### Como ler sem bibliotecas

```python
import zipfile, xml.etree.ElementTree as ET, re

NS = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

def read_xlsx(filepath):
    with zipfile.ZipFile(filepath) as zf:
        # 1. Lista de abas
        wb = ET.fromstring(zf.read('xl/workbook.xml'))
        sheets = [(s.get('name'), s.get('sheetId')) for s in wb.findall('.//main:sheet', NS)]
        
        # 2. Strings compartilhadas (tabela de strings)
        try:
            ss_xml = zf.read('xl/sharedStrings.xml')
            ss_root = ET.fromstring(ss_xml)
            shared_strings = [si.find('.//main:t', NS).text or '' for si in ss_root.findall('main:si', NS)]
        except KeyError:
            shared_strings = []
        
        # 3. Dados por aba
        for sheet_name in sheets:
            sheet_xml = zf.read(f'xl/worksheets/sheet{sheet_name[1]}.xml')
            # processar células...
```

### Extraindo fórmulas

No XML de cada worksheet, células com fórmulas têm a tag `<f>`:

```xml
<c r="A1" s="1">
  <f>SUM(B1:B10)</f>
  <v>1500</v>
</c>
<c r="B1" s="2">
  <f>IF(C1&gt;100,"OK","NOK")</f>
  <v>OK</v>
</c>
```

**Regex para fórmulas:**
```python
formula_pattern = re.compile(r'<f>([^<]+)</f>')
```

### Vínculos entre abas

```xml
<c r="A1"><f>Planilha2!A1</f></c>
<c r="B1"><f>[Planilha3.xlsx]Sheet1!$B$2</f></c>
```

## Detecção de tipo de dado

### Por regexp (XLSX)

```python
# Em xml.etree: verificar atributo 't' da célula <c>
# t="s"  → shared string (string)
# t="n"  → number (numérico)
# t="b"  → boolean
# t="e"  → error
# t="inlineStr" → string inline
# omitido → default (number ou string conforme conteúdo)
```

### Por valor (XLS)

```python
# Dates: números entre 1 e 2958460 (dias desde 1900)
# Booleans: 0 ou 1 em células específicas
# Números: sequência de dígitos, opcionalmente com . ou ,
# Textos: strings extraídas por regex
```

## Checklist de Validação

| Teste | .xls | .xlsx |
|-------|------|-------|
| Magic bytes corretos | ✅ | ✅ |
| Pode ser aberto como ZIP | ❌ | ✅ |
| Strings extraíveis por regex | ✅ | ✅ |
| Fórmulas em texto legível | ❌ (binário) | ✅ (XML) |
| Múltiplas abas detectáveis | Parcial | ✅ (workbook.xml) |
| Encoding determinável | ⚠️ (tentativa) | ✅ (UTF-8 XML) |

## Notas de Performance

| Técnica | .xls | .xlsx |
|---------|------|-------|
| Ler arquivo completo | Arriscado (pode ter 100MB+) | OK (ZIP stream) |
| Limitar bytes | Recomendado (5MB) | Não necessário |
| Streaming | Difícil | `zipfile.ZipFile` é iterável |
| Memória para planilha grande | ⚠️ warning | ✅ progressivo |

## Referências

- [MS-XLSX]: Excel (.xlsx) Extensions to the Office Open File Format
- [MS-XLS]: Excel Binary File Format (.xls) Structure
- ECMA-376 — Office Open XML File Formats (ISO 29500)
- OLE2 Compound Document Format (MS-CFB)