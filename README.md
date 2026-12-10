# CAJADO — Catálogo de Jogos Analógicos e Digitais Orientado a Requisitos Não Funcionais

O **CAJADO** é um catálogo de requisitos de qualidade voltado à adaptação de jogos analógicos para o meio digital. Sua construção é resultado de uma pesquisa acadêmica que busca identificar desafios relacionados à digitalização de jogos de tabuleiro, considerando suas mecânicas e as características de qualidade estabelecidas pela ISO/IEC 25010:2023.

Este repositório disponibiliza uma versão digital preliminar do catálogo, além dos registros produzidos durante as etapas da metodologia adotada na pesquisa.

## Objetivo

O catálogo tem como objetivo auxiliar desenvolvedores, pesquisadores e demais interessados no processo de adaptação de jogos analógicos para o meio digital, oferecendo um conjunto de requisitos de qualidade que podem ser considerados durante o desenvolvimento dessas aplicações.

## Sobre o catálogo

O catálogo reúne **118 requisitos de qualidade**, organizados de acordo com as seguintes características:

- Adequação funcional;
- Capacidade de interação;
- Eficiência de desempenho;
- Segurança;
- Flexibilidade.

Cada requisito é composto por dez campos:

| Campo | Descrição |
|---|---|
| Identificador | Código único do requisito. |
| Nome | Título que sintetiza sua finalidade. |
| Descrição | Especificação generalizada do requisito. |
| Característica de qualidade | Característica correspondente da ISO/IEC 25010:2023. |
| Subcaracterística de qualidade | Subcaracterística associada ao requisito. |
| Mecânicas associadas | Mecânicas que fundamentaram sua elaboração. |
| Justificativa | Explicação da necessidade do requisito. |
| Aplicabilidade | Condições em que o requisito deve ser considerado. |
| Critério de verificação | Forma de verificar o atendimento ao requisito. |
| Evidências documentais | Jogos, páginas e trechos dos manuais que fundamentaram o requisito. |

## Processo de pesquisa

Além do catálogo, a plataforma disponibiliza uma seção dedicada ao processo de pesquisa, permitindo consultar os registros das etapas que contribuíram para sua construção, incluindo:

- Levantamento e seleção dos jogos;
- Análise documental dos manuais;
- Identificação de mecanismos e mecânicas;
- Associação das mecânicas às características de qualidade;
- Padronização das categorias de mecânicas;
- Aplicação do método GQO (*Goal, Question, Operationalization*);
- Elaboração do catálogo de requisitos.

Os materiais utilizados e produzidos ao longo da pesquisa estão disponíveis para consulta e download, favorecendo a transparência e a rastreabilidade dos resultados.

## Funcionalidades da plataforma

- Consulta aos 118 requisitos de qualidade;
- Busca textual sem distinção de acentos;
- Filtros combináveis por características de qualidade e mecânicas;
- Visualização dos requisitos em cartões ou listas;
- Consulta às justificativas e evidências documentais;
- Marcação de requisitos como favoritos, com armazenamento local;
- Compartilhamento de requisitos por meio de identificadores individuais;
- Consulta aos registros das etapas da pesquisa;
- Download dos documentos e planilhas originais;
- Interface responsiva para diferentes dispositivos.

## Tecnologias utilizadas

A plataforma foi desenvolvida como um site estático, sem necessidade de banco de dados ou servidor de aplicação, utilizando:

- **HTML:** estruturação das páginas;
- **CSS:** estilização e responsividade;
- **JavaScript:** busca, filtros e demais funcionalidades interativas;
- **Python:** geração das páginas a partir dos documentos originais;
- **OpenPyXL:** leitura e processamento das planilhas.

O desenvolvimento da interface digital contou com o auxílio da ferramenta OpenCode e do GPT, utilizado por meio do ChatGPT Plus.

## Execução local

Para consultar a plataforma localmente, basta baixar o repositório, extrair os arquivos e abrir o arquivo `index.html` ou `docs/index.html` no navegador.

Também é possível executar um servidor local utilizando o Python:

```bash
python -m http.server 8000
```

Em seguida, acesse:

```text
http://localhost:8000/docs/
```

Não é necessária a instalação de dependências adicionais para consultar o catálogo.

## Publicação no GitHub Pages

Para publicar a plataforma utilizando o GitHub Pages:

1. Acesse as configurações do repositório.
2. Selecione a seção **Pages**.
3. Escolha a branch utilizada para publicação.
4. Selecione a pasta `/docs`.
5. Salve as configurações.

O arquivo `.nojekyll` já está incluído no projeto.

## Atualização do catálogo

Os arquivos originais da pesquisa, incluindo as planilhas e o artigo, foram preservados no repositório.

Para atualizar os dados apresentados na plataforma, modifique os documentos de origem, preserve a estrutura de diretórios e execute os seguintes comandos:

```bash
python -m pip install openpyxl
python build.py
```

O script é responsável por processar os arquivos, regenerar as páginas e disponibilizar os documentos originais para download.

## Organização dos arquivos

| Arquivo ou diretório | Finalidade |
|---|---|
| `index.html` | Página de acesso à plataforma. |
| `docs/` | Arquivos da plataforma digital. |
| `docs/assets/` | Arquivos de estilização, scripts e identidade visual. |
| `docs/originais/` | Documentos originais disponíveis para download. |
| `referencias/` | Catálogo de requisitos e artigo de referência. |
| `build.py` | Script responsável pela geração das páginas. |

## Limitações e considerações

O CAJADO apresenta um catálogo preliminar, elaborado a partir do conjunto de jogos e manuais analisados na pesquisa. Dessa forma, não pretende contemplar todos os requisitos de qualidade envolvidos na adaptação de jogos analógicos para o meio digital.

A ampliação do conjunto de manuais analisados em trabalhos futuros poderá contribuir para a identificação de novas mecânicas, associações e requisitos de qualidade, bem como para o refinamento daqueles já apresentados.

A versão digital disponibilizada neste repositório tem como finalidade oferecer uma visualização inicial do catálogo. Portanto, não constitui uma implementação definitiva, nem representa uma etapa adicional de validação científica.

Os requisitos apresentados possuem caráter orientativo, cabendo aos desenvolvedores avaliar sua aplicabilidade de acordo com as particularidades de cada jogo e seu contexto de desenvolvimento.

---

**CAJADO — Catálogo de Jogos Analógicos e Digitais Orientado a Requisitos Não Funcionais**

Projeto de natureza acadêmica voltado à Engenharia de Software e à adaptação digital de jogos analógicos.