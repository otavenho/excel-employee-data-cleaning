# Employee Data Cleaning in Excel

> Projeto educacional bilíngue sobre limpeza, padronização e enriquecimento de uma pequena base de funcionários no Microsoft Excel.  
> Bilingual educational project about cleaning, standardizing, and enriching a small employee dataset in Microsoft Excel.

[Português (Brasil)](#português-brasil) · [English](#english)

![Resultado final da limpeza de dados](assets/09-final-clean-dataset.png)

---

## Português (Brasil)

### Visão geral

A base original tinha registros duplicados, matrículas com formatos diferentes e informações combinadas em uma única coluna. O processo transforma 12 linhas brutas em 6 registros únicos e estruturados, prontos para filtros, relatórios e outras análises.

**Resultado:**

| Indicador | Antes | Depois |
| --- | ---: | ---: |
| Linhas de dados | 12 | 6 |
| Registros únicos | 6 | 6 |
| Colunas úteis | 3 | 6 |
| E-mails padronizados | 0 | 6 |

### Arquivo do projeto

Baixe a planilha final: [`employee-data-cleaning.xlsx`](data/employee-data-cleaning.xlsx)

### Passo a passo e por que cada etapa importa

#### 1. Auditar a base bruta

![Base original com duplicidades](assets/01-raw-duplicated-data.png)

A inspeção inicial revelou pares de linhas com o mesmo nome e cargo. A coluna `Matrícula` alternava entre valores como `ID-8432` e `8432`, por isso ela não poderia ser usada sozinha para detectar duplicidades.

**Por que fazer:** entender a origem do problema evita excluir registros válidos e ajuda a escolher critérios de deduplicação confiáveis.

#### 2. Remover duplicidades com uma chave composta

![Seleção das colunas para remover duplicidades](assets/02-remove-duplicates.png)

No recurso **Dados > Remover Duplicatas**, foram comparadas as colunas `Nome Completo` e `Cargo`. Essa combinação identifica o mesmo funcionário mesmo quando a matrícula aparece com formatação diferente.

**Por que fazer:** duplicidades distorcem contagens, relatórios e decisões. Usar mais de uma coluna reduz o risco de tratar homônimos como a mesma pessoa.

#### 3. Conferir o resultado da deduplicação

![Base após remover duplicidades](assets/03-deduplicated-data.png)

Depois da remoção, a base passou de 12 para 6 linhas de dados — uma linha por funcionário — e manteve a versão padronizada da matrícula com o prefixo `ID-`.

**Por que fazer:** toda transformação precisa de uma verificação de quantidade e conteúdo para confirmar que apenas os registros redundantes foram removidos.

#### 4. Criar um nome curto com Preenchimento Relâmpago

![Extração do nome curto](assets/04-extract-short-name-flash-fill.png)

Foram digitados exemplos na coluna `Primeiro Nome` e o **Preenchimento Relâmpago** reconheceu o padrão: manter o primeiro nome e, quando aplicável, o segundo nome, deixando o sobrenome de fora.

**Por que fazer:** um nome curto é mais legível em comunicações e interfaces. O método é rápido para bases pequenas e padrões simples.

> **Atenção:** nomes compostos, partículas e sobrenomes múltiplos podem exigir revisão manual. Para processos recorrentes ou bases grandes, prefira Power Query ou fórmulas testadas.

#### 5. Separar a lotação do cargo

![Extração da lotação](assets/05-extract-location-flash-fill.png)

As siglas entre parênteses — `SPO`, `RIO`, `BHZ` e `SSA` — foram extraídas para a coluna `Lotação` usando exemplos e Preenchimento Relâmpago.

**Por que fazer:** valores atômicos, cada um em sua própria coluna, facilitam filtros por local, tabelas dinâmicas, segmentações e validações.

#### 6. Limpar o texto do cargo

![Remoção da lotação do cargo](assets/06-clean-job-title-flash-fill.png)

O cargo foi separado da sigla de localização. Assim, `Analista Financeiro (SPO)` passou a ser `Analista Financeiro`, enquanto `SPO` ficou em sua própria coluna.

**Por que fazer:** misturar duas informações em uma célula dificulta agrupamentos e pode criar categorias duplicadas para o mesmo cargo.

#### 7. Revisar a estrutura padronizada

![Dados estruturados após as separações](assets/07-structured-clean-data.png)

Neste ponto, cada coluna passou a representar um único atributo: matrícula, nome completo, cargo, nome curto e lotação.

**Por que fazer:** essa revisão intermediária detecta padrões incorretos antes que novas colunas dependam deles.

#### 8. Gerar o e-mail corporativo

![Fórmula para gerar o e-mail corporativo](assets/08-build-corporate-email-formula.png)

A fórmula usada na planilha converte o nome completo para minúsculas, troca espaços por pontos e acrescenta o domínio corporativo:

```excel
=CONCATENAR(ARRUMAR(SUBSTITUIR(MINÚSCULA(B2);" ";"."));"@empresa.com.br")
```

**Por que fazer:** regras determinísticas criam identificadores consistentes, reduzem digitação manual e permitem preencher toda a coluna de forma reproduzível.

> **Nota de produção:** a fórmula documenta exatamente o exercício. Em um cenário real, é recomendável aplicar `ARRUMAR` antes de substituir os espaços, tratar acentos e verificar colisões entre pessoas com nomes iguais. O endereço com `joão` também depende de suporte a caracteres internacionais pelo sistema de e-mail.

#### 9. Preencher e validar o resultado final

![Base final limpa](assets/09-final-clean-dataset.png)

A fórmula foi estendida para os registros e o resultado final contém 6 linhas únicas, cargos limpos, lotações separadas, nomes curtos e e-mails corporativos.

**Por que fazer:** a validação final confirma completude, consistência do padrão e ausência de erros antes de disponibilizar a base.

### Estrutura do repositório

```text
.
├── README.md
├── assets/
│   ├── 01-raw-duplicated-data.png
│   ├── 02-remove-duplicates.png
│   └── ...
└── data/
    └── employee-data-cleaning.xlsx
```

### Ferramentas e técnicas

- Microsoft Excel
- Remover Duplicatas
- Preenchimento Relâmpago
- Funções `CONCATENAR`, `ARRUMAR`, `SUBSTITUIR` e `MINÚSCULA`
- Validação visual e conferência de registros

---

## English

### Overview

The original dataset contained duplicate records, inconsistent employee ID formats, and multiple attributes combined in a single column. The workflow transforms 12 raw rows into 6 unique, structured records ready for filtering, reporting, and analysis.

**Outcome:**

| Metric | Before | After |
| --- | ---: | ---: |
| Data rows | 12 | 6 |
| Unique records | 6 | 6 |
| Useful columns | 3 | 6 |
| Standardized email addresses | 0 | 6 |

### Project file

Download the final workbook: [`employee-data-cleaning.xlsx`](data/employee-data-cleaning.xlsx)

### Step-by-step process and why each step matters

#### 1. Audit the raw dataset

![Raw dataset with duplicate records](assets/01-raw-duplicated-data.png)

The first inspection revealed pairs of rows with the same full name and job title. The `Matrícula` (Employee ID) column alternated between values such as `ID-8432` and `8432`, so it could not reliably identify duplicates by itself.

**Why it matters:** understanding the defect before changing the data prevents valid records from being deleted and helps define reliable matching criteria.

#### 2. Remove duplicates with a composite key

![Column selection for duplicate removal](assets/02-remove-duplicates.png)

Excel's **Data > Remove Duplicates** feature compared `Nome Completo` (Full Name) and `Cargo` (Job Title). This combination identifies the same employee even when the ID uses a different format.

**Why it matters:** duplicate records inflate counts and distort reports. Using more than one field also reduces the risk of merging different people who happen to share a name.

#### 3. Verify the deduplication result

![Dataset after duplicate removal](assets/03-deduplicated-data.png)

The dataset was reduced from 12 to 6 data rows — one per employee — while retaining the standardized employee ID version with the `ID-` prefix.

**Why it matters:** checking both row counts and content confirms that only redundant records were removed.

#### 4. Create a short name with Flash Fill

![Short-name extraction with Flash Fill](assets/04-extract-short-name-flash-fill.png)

Examples were entered in the `Primeiro Nome` (First Name) column, and **Flash Fill** inferred the pattern: keep the first name and, where applicable, a second given name while excluding the surname.

**Why it matters:** a short display name is easier to use in messages and interfaces. Flash Fill is efficient for small datasets with simple patterns.

> **Caution:** compound names, name particles, and multi-part surnames may require manual review. For recurring workflows or large datasets, prefer Power Query or tested formulas.

#### 5. Extract the employee location

![Location extraction with Flash Fill](assets/05-extract-location-flash-fill.png)

The codes inside parentheses — `SPO`, `RIO`, `BHZ`, and `SSA` — were extracted into the `Lotação` (Location) column using examples and Flash Fill.

**Why it matters:** atomic values stored in separate columns make filters, pivot tables, slicers, and validation rules easier to build.

#### 6. Clean the job-title text

![Removing the location suffix from the job title](assets/06-clean-job-title-flash-fill.png)

The job title was separated from the location code. For example, `Analista Financeiro (SPO)` became `Analista Financeiro`, while `SPO` remained in its own field.

**Why it matters:** combining two attributes in one cell makes grouping harder and can create duplicate job categories.

#### 7. Review the standardized structure

![Structured data after splitting the fields](assets/07-structured-clean-data.png)

Each column now represented one attribute: employee ID, full name, job title, short name, and location.

**Why it matters:** an intermediate review catches incorrect inferred patterns before downstream columns depend on them.

#### 8. Generate the corporate email address

![Formula used to generate corporate email addresses](assets/08-build-corporate-email-formula.png)

The workbook formula converts the full name to lowercase, replaces spaces with dots, and appends the corporate domain:

```excel
=CONCATENATE(TRIM(SUBSTITUTE(LOWER(B2)," ",".")),"@empresa.com.br")
```

**Why it matters:** a deterministic rule creates consistent identifiers, reduces manual typing, and can be filled down reproducibly.

> **Production note:** the formula above documents the exercise exactly. In a real environment, trim the name before replacing spaces, normalize accented characters, and check for collisions between people with identical names. The address containing `joão` also requires international email support from the mail system.

#### 9. Fill down and validate the final dataset

![Final clean dataset](assets/09-final-clean-dataset.png)

The email rule was extended to the records. The final dataset contains 6 unique rows, clean job titles, separate locations, short names, and standardized corporate email addresses.

**Why it matters:** final validation confirms completeness, pattern consistency, and the absence of obvious errors before the dataset is shared.

### Repository structure

```text
.
├── README.md
├── assets/
│   ├── 01-raw-duplicated-data.png
│   ├── 02-remove-duplicates.png
│   └── ...
└── data/
    └── employee-data-cleaning.xlsx
```

### Tools and techniques

- Microsoft Excel
- Remove Duplicates
- Flash Fill
- `CONCATENATE`, `TRIM`, `SUBSTITUTE`, and `LOWER` functions
- Visual validation and record-count checks
