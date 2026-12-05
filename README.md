# Tabela Ocupacional – Cargo × Grupo × Salário

Site simples (sem instalação, sem servidor) para consultar o salário por **grupo ocupacional**, **carga horária**, **escolaridade**, **classe** e **referência**, de 2018 a 2026.

## Arquivos

| Arquivo | Para que serve |
|---|---|
| `index.html` | O site (página, visual e lógica de busca) |
| `data.js` | Os dados das planilhas já convertidos: tabelas salariais, Educação (Professores) e lista de cargos |
| `atualizar_dados.py` | Gera um novo `data.js` quando a planilha mudar |

## Como publicar no GitHub (GitHub Pages)

1. Entre em [github.com](https://github.com) e crie uma conta, se ainda não tiver.
2. Clique em **New repository** (botão verde ou o **+** no topo).
3. Dê um nome (por exemplo `tabela-ocupacional`), deixe como **Public** e clique em **Create repository**.
4. Na página do repositório, clique em **uploading an existing file**.
5. Arraste `index.html` e `data.js` (e, se quiser, `atualizar_dados.py` e este `README.md`) e clique em **Commit changes**.
6. Vá em **Settings → Pages**.
7. Em **Build and deployment**, escolha **Deploy from a branch**, selecione a branch **main** e a pasta **/ (root)**, e clique em **Save**.
8. Aguarde 1 a 2 minutos. O endereço do site aparece no topo da mesma página:
   `https://SEU-USUARIO.github.io/tabela-ocupacional/`

> Atenção: repositório **Public** deixa a tabela visível para qualquer pessoa que tiver o link.
> Se os dados forem de uso interno, use um repositório privado (o GitHub Pages em repositório privado depende do plano da sua conta).

## Como testar no seu computador

Basta dar dois cliques em `index.html`. Mantenha o `data.js` na mesma pasta.

## Como atualizar quando a tabela mudar

1. Instale o Python e o openpyxl (uma vez só): `pip install openpyxl`
2. Coloque as planilhas novas na mesma pasta do `atualizar_dados.py`: a **TABELA_OCUPACIONAL.xlsx** e a planilha da **Educação** (Professores).
3. Rode: `python atualizar_dados.py TABELA_OCUPACIONAL.xlsx FOLHA_GRUPO_OCUPACIONAL_EDUCACAO.xlsx`
   (a segunda planilha é opcional no comando: se for omitida, o script procura na pasta um `.xlsx` com "EDUCA" no nome).
4. No GitHub, abra o repositório, clique em **Add file → Upload files**, envie o novo `data.js` e confirme com **Commit changes**.

A planilha precisa ter as duas abas: a tabela salarial e a **TABELA CARGO-GRUPO OCUPACIONAL** (colunas ID, CARGO, GRUPO OCUPACIONAL e HORAS). O ID do cargo é o mesmo da coluna CH da tabela salarial. Mantenha o mesmo formato de colunas (ano, grupo, horas, níveis, 78 colunas de salário de A a H10 e o ID no final).

## Como usar o site

- A tela principal mostra **cargo, grupo ocupacional, carga horária e salário** (base do grupo). Busque pelo nome do cargo e filtre por grupo, carga horária, ano e classe/referência.
- **Classe / referência** define qual salário aparece na lista (A, B0 a B10, … H10).
- Clique em um cargo para ver a **variação por escolaridade** (adicionais sobre a base), a matriz completa de classes × referências, a **evolução ano a ano** e os demais cargos da mesma tabela.

## Educação (Professores)

- A planilha da Educação traz o grupo **PROFESSORES** (20, 30 e 40 h), com níveis Magistério (base), Superior, Especialização, Mestrado e Doutorado. Aparece na página como grupo **Educação**, cargo **Professor Municipal**.
- A tabela tem só as classes **A a H**, sem referências 0 a 10. Se você escolher uma classe como C5 no filtro, para os professores vale a classe C.
- Em 2024 a planilha tem duas versões dos valores; o `data.js` usa a última (reajustada).
- As linhas da planilha com grupo "-" (Grupos I a III em formato reduzido e um bloco "Médio Técnico") não são usadas.

## Pontos de atenção nos dados

O símbolo ⚠ aparece onde, na planilha original, um valor está **acima do valor seguinte** (fora da sequência crescente). Isso sugere erro de digitação na origem. O site mostra o valor exatamente como está na planilha, sem corrigir. Foram encontradas 22 linhas assim (por exemplo, Grupo I Fundamental, referência B9, em 2018–2026).
