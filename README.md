# CAJADO

**Catálogo de Jogos Analógicos e Digitais Orientado a Requisitos Não Funcionais**

Site estático, em português, para consulta de requisitos de qualidade na adaptação de jogos analógicos para o digital. A página inicial apresenta o catálogo de referência; a aba Processo de Pesquisa reúne o artigo e os registros das etapas de construção.

## Abrir e publicar

- Extraia o ZIP e abra `index.html` ou `docs/index.html` no navegador. Não há dependências externas para consultar o site.
- Para testar com servidor local, execute `python -m http.server 8000` na raiz e acesse `http://localhost:8000/docs/`.
- Para GitHub Pages, configure a publicação a partir da pasta `/docs` da branch escolhida. O arquivo `.nojekyll` já está incluído.

## Funcionalidades

- 118 requisitos de `referencias/Catalogo.xlsx`, com todos os dez campos originais; filtros combináveis, busca sem distinção de acentos, seleção de mecânicas por tags, cards e lista, detalhes e evidências expansíveis.
- Favoritos armazenados no navegador quando o armazenamento local estiver disponível; links individuais por identificador (`#RQ-001`, por exemplo).
- Processo de Pesquisa com acordeões, 22 conjuntos de registros com cards expansíveis ou visualização tabular, e arquivos originais para download.
- Layout responsivo e controles nativos de teclado. A paleta combina verde, madeira/dourado e acentos por característica de qualidade.

## Atualizar os dados

Os arquivos XLSX e o PDF originais foram preservados. Para regenerar as páginas após modificar as fontes, mantenha a estrutura de pastas e execute:

```bash
python -m pip install openpyxl
python build.py
```

O script lê os quatro arquivos de etapas na raiz e o catálogo e artigo em `referencias/`, copiando os originais para `docs/originais/`. O CSS, JS e símbolo ficam em `docs/assets/`.

O catálogo é preliminar, conforme o artigo de referência. A interface não implica validação científica adicional ou obrigatoriedade das recomendações.
