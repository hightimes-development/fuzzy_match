# Fuzzy Name Matching — PHP

Aplicação web em **PHP de arquivo único** que compara nomes entre duas planilhas Excel
usando o algoritmo de similaridade **Ratcliff/Obershelp** — equivalente byte-a-byte ao
`difflib.SequenceMatcher.ratio()` do Python — e gera um arquivo Excel com os resultados.

Útil, por exemplo, para reconciliar listas de pessoas/empresas onde os nomes não batem
exatamente (acentos, abreviações, ordem dos sobrenomes, erros de digitação).

---

## Como funciona

A aplicação trabalha com duas planilhas:

- **Referência** — a base ampla onde os nomes serão procurados.
- **Comparação** — os nomes que você quer encontrar (a "consulta").

Para cada nome da planilha de Comparação, o script percorre a Referência e retorna todas
as linhas cuja similaridade fica **acima do threshold** (padrão 80%).

### Pipeline de similaridade

1. **Normalização** — cada texto é passado para minúsculas, tem acentos removidos
   (Unicode NFKD + remoção de marcas combinantes), caracteres não-alfanuméricos viram
   espaço e espaços são colapsados.
2. **Pré-filtro Jaccard** — antes do cálculo caro, cada par é filtrado por similaridade
   de Jaccard sobre tokens (≥ 2 caracteres). Só pares com Jaccard ≥ `0.30` seguem adiante.
   Isso acelera bastante o processamento em planilhas grandes.
3. **Ratcliff/Obershelp** — similaridade detalhada calculada sobre as strings
   normalizadas. Quando a Referência tem várias colunas de comparação (ex.: nome
   principal **e** nome alternativo), fica-se com a **maior** similaridade entre elas.
4. **Match** — linhas com similaridade ≥ threshold entram no resultado.

---

## Requisitos

- **PHP ≥ 7.4**
- Extensões PHP: `intl` (classe `Normalizer`), `mbstring`, `zip`, `xml`, `gd`
- [Composer](https://getcomposer.org/) com as dependências:
  - [`phpoffice/phpspreadsheet`](https://github.com/PHPOffice/PhpSpreadsheet) `^1.30`
  - [`openspout/openspout`](https://github.com/openspout/openspout) `^3.7`

---

## Instalação

No diretório do projeto, instale as dependências:

```bash
composer install
```

> Se a pasta `vendor/` não existir, a própria aplicação exibe uma tela com instruções
> de instalação ao ser aberta no navegador.

---

## Uso

1. Sirva o diretório com qualquer servidor PHP. Para teste local, o servidor embutido
   já basta:

   ```bash
   php -S localhost:8000
   ```

2. Abra <http://localhost:8000/fuzzy_match.php> no navegador.

3. Siga as três etapas da interface:

   | Etapa | O que fazer |
   |-------|-------------|
   | **1. Upload** | Envie as duas planilhas `.xlsx` (Referência e Comparação). |
   | **2. Configurar colunas** | Escolha a aba, as colunas usadas na comparação, as colunas a transportar para a saída (com reordenação por *drag & drop*) e o threshold. |
   | **3. Resultado** | Veja o resumo na tela e baixe o `resultado_match.xlsx`. |

### Configuração das colunas

- **Comparação (fuzzy match)** — na Referência você pode marcar **uma ou mais** colunas;
  na Comparação, **exatamente uma** (o nome buscado). As colunas com nomes contendo
  `name`/`nome`/`fullname`/`alternativ` já vêm pré-marcadas.
- **Colunas a transportar** — marque quais colunas de cada planilha aparecem no Excel de
  saída e arraste para definir a ordem. As colunas usadas na comparação são incluídas
  automaticamente caso você esqueça.
- **Threshold** — mínimo de similaridade para considerar match (padrão **80%**). Quanto
  maior, mais conservador.

---

## Saída

O arquivo `resultado_match.xlsx` contém duas abas:

### Aba `Resultados`

Uma linha por par correspondido (ou uma linha "sem match" para cada nome buscado que não
encontrou correspondência), com:

- Colunas escolhidas da Referência (prefixo de origem `REF`)
- Colunas escolhidas da Comparação (prefixo de origem `CMP`)
- **Similaridade (%)**
- **Match** (`Sim` / `Não`, com destaque colorido)

Ordenada por linha da consulta e, dentro de cada uma, por similaridade decrescente.
Inclui cabeçalho estilizado, congelamento de painel e auto-filtro.

### Aba `Resumo`

Métricas agregadas:

- Número de linhas da planilha consultada
- Nomes buscados **com** e **sem** match
- Total de registros correspondidos (acima do threshold)
- IDs únicos da Referência encontrados (usa a primeira coluna de saída como proxy de ID)
- Distribuição de matches por faixa: **100%**, **90–99%**, **80–89%**

---

## Estrutura do projeto

```
fuzzy_match/
├── fuzzy_match.php     # Aplicação completa: roteamento, lógica e views
├── composer.json       # Dependências
├── composer.lock
├── vendor/             # Bibliotecas instaladas pelo Composer
└── README.md
```

Todo o sistema vive em [`fuzzy_match.php`](fuzzy_match.php) — não há framework. O fluxo é
controlado por estado em sessão (`$_SESSION`), e os arquivos enviados ficam em um
diretório temporário, removido ao recomeçar (`?action=reset`).

---

## Notas técnicas

- **Limites de execução** são elevados no topo do script (`memory_limit = 2048M`,
  `max_execution_time = 0`, uploads até 64 MB) para suportar planilhas grandes. Ajuste
  conforme o ambiente.
- A implementação de Ratcliff/Obershelp foi **validada byte-a-byte contra a versão
  Python** em 60 casos, então os escores batem com os de uma pipeline equivalente em
  `difflib`.
- O pré-filtro Jaccard (`0.30`) e o threshold (`0.80`) são constantes definidas no início
  de [`fuzzy_match.php`](fuzzy_match.php) (`JACCARD_PREFILT`, `THRESHOLD`).
- Apenas arquivos `.xlsx` são aceitos no upload.
