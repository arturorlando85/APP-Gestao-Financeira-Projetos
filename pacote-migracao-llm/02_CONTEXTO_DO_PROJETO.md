# Contexto do projeto: Gestão Financeira de Projetos (Safe Harbor Financeiro)

Documento de passagem para quem vai continuar o desenvolvimento, pessoa ou LLM. Ele descreve o estado do projeto em dezembro de 2026 (último commit: `835b4d1`). Leia inteiro antes de mexer no código.

## 1. O que é

Um app web de **um único arquivo HTML** para controlar a parte financeira dos projetos de uma POD (Safe Harbor GPOD e novas PODs). Ele lê e grava **direto em planilhas Excel** de uma pasta sincronizada pelo OneDrive/SharePoint. Não há servidor, banco de dados nem login: tudo roda no navegador de quem usa, e nenhum dado financeiro sai da máquina.

Quem usa:

| Papel | O que faz no app |
|---|---|
| Operations / Business Manager | Prepara a pasta e o Config, cria clientes e mantém regras |
| Delivery Manager | Cria projetos e contratos dos seus clientes |
| Delivery Leader | Mantém time, alocações e horas dos projetos |
| Todos | Consultam o dashboard em modo leitura |

Hoje o controle de acesso por papel está **desligado** (`peopleOn = () => false`): todos têm acesso completo, e a única barreira é a trava de edição (uma pessoa edita por vez).

## 2. Arquitetura e arquivos

```
src/
  template.html   Interface: HTML, CSS e JS das telas (~2.600 linhas)
  core.js         Motor da planilha: leitura e gravação de XLSX, fórmulas, cálculos, Config e DRP (~910 linhas)
build.py          Build oficial (Python): monta dist/ a partir de src/
tools/
  build.ps1                   Build equivalente em PowerShell (máquinas sem Python/Node); também gera o HTML do pacote
  gerar_planilhas_modelo.ps1  Gera Database.xlsx e Config.xlsx vazios para uma POD nova
dist/
  index.html                  App com JSZip via CDN
  SafeHarbor_Financeiro.html  App autossuficiente (JSZip embutido), para usar local
pacote-nova-pod/Financeiro/   Pacote para uma POD nova: app renomeado "Gestão Financeira", planilhas vazias, guia PDF, LEIA-ME
docs/guia-nova-pod/guia.html  Fonte do guia do time (impresso em PDF com o Chrome headless)
design-system/air/            Design system AI/R (tokens, componentes de referência)
tests/*.py                    Testes de ponta a ponta com Playwright (precisam de planilhas reais em tests/fixtures/, que não são versionadas)
```

**Build:** `src/template.html` tem o marcador `/*__CORE__*/`, que o build troca pelo conteúdo de `src/core.js`. Edite só `src/` e rode o build:

- com Python e Node: `npm install` e depois `python3 build.py`;
- só com PowerShell: `powershell -ExecutionPolicy Bypass -File tools\build.ps1`. Ele extrai o JSZip do `dist/SafeHarbor_Financeiro.html` anterior e gera os três HTML (os dois do `dist/` e o do pacote).

O `README.md` do repositório está em parte desatualizado (por exemplo, a fórmula de impostos e o Ajuste de horas): quando divergir, vale este documento.

`core.js` expõe `window.SHCore` (usado em `template.html` como `C`). Dependência única: **JSZip 3.10.1**.

**Navegadores:** só **Chrome ou Edge para computador**, porque o app usa a *File System Access API* (`showDirectoryPicker`) para ler e gravar na pasta. Não funciona em Safari, Firefox ou celular.

## 3. Fontes de dados (pasta Financeiro)

| Arquivo | Papel | O app… |
|---|---|---|
| `Database*.xlsx` | Os dados | lê e grava |
| `Config*.xlsx` | As regras | lê e grava (aba Projetos) |
| `DRP*.xlsx` | Da gestão: perfis, custos, ratecards e impostos por ano | só lê |
| `_safeharbor.lock` | Trava de edição | cria e atualiza |
| `_backups_safeharbor/` | Cópia do Database e do Config na 1ª gravação de cada sessão | cria; apaga os com mais de 3 dias |

### Database.xlsx

- **`1. Config`**: espelho técnico das regras do Config, para as fórmulas das abas `BL_` funcionarem no Excel. Inclui uma tabela **"Ano (impostos)"** com os impostos por ano (PIS, COFINS, INSS, ISSQN, fora). O app atualiza essa aba; ninguém edita à mão.
- **`2. Propostas`** (tabela `tbl_Propostas`): um contrato por linha. Colunas: PowerHouse, Proposta, Cliente, Projeto, Ano Fiscal, Chance de Conversão, iStudio, Pre Sales Lead, Start Date, End Date, COLT OPT, Valor Assinado, Valor Usado, Delta, Funding, Projeto - Config.
- **`BL_<Cliente>`** (uma por cliente, criada a partir de `BL_Template`): billing, uma alocação por linha (profissional × mês). Colunas: Nome da Proposta, Cliente, Projeto, iStudio, Papel, Senioridade, Vaga Intranet, Profissional, Custo Profissional, R$/H, Mês de Execução, Horas Provisionadas, Horas Executadas, Valor Bruto, Valor Liquido, Resultado Bruto, MB Profissional, Status da Receita, Obs, PIS, COFINS, INSS, ISSQN, Custo Total Profissional. As colunas de valor são **fórmulas** que o app escreve (`exportXlsx`).

### Config.xlsx

Abas: Leia-me, Impostos (PIS, COFINS, INSS, ISSQN, OPEX), Perfis (só usada sem DRP), Dias Uteis (mês, dias úteis, horas úteis), Revenue State, Status da Proposta, PowerHouse e **Projetos** (Status, Chave `Cliente|Projeto`, Tributação, **Tipo de Projeto**, **Margem DRP**, mantida pelo app).

### DRP (somente leitura)

- **Custo Referência**: Innovation Studio, Perfil, Senioridade e, por ano (2026 em diante), custo com overhead (*PC para Ratecard (com overhead)*), custo sem overhead e **Ratecard 40%**. Colunas lidas pelo nome.
- **Parametro**: tabela ANO | IMPOSTOS | alíquota, com ISSQN, PIS/COFINS e INSS (por dentro) e, a partir de 2027, CBS e IBS (por fora).
- Com mais de um DRP na pasta, o app usa o de versão mais recente (`Vaaaammdd` no nome). Toda vez que abre, mostra a versão em uso e lembra de mantê-la atualizada.

## 4. Modelo em memória

- `S`: estado global da interface (`template.html`). Campos principais: `m` (modelo carregado), `view`, `projId`, `f` (filtros do dashboard), `adj` (Ajuste de horas: `month`, `client`, `proj`, `q`, `only`, `draft`), `src` (pasta conectada), `lock`, `save`, `drp`, `drpInfo`, `changes`.
- `S.m` (de `C.load`): `clients` (com `sheet`), `projects` (`client`, `name`, `trib`, `tipo`, `margemDrp`), `proposals` (`fields` = colunas da aba 2. Propostas), `allocations` (`sheet`, `project`, `fields` = colunas da BL_, `mult`, `brutoFixed`), `taxes` (alíquota única do Config), `taxYears` (impostos por ano), `workdays`, `lists`, `config`.
- `derive()`: linhas calculadas (`rows` com `a`, `c`, `p`, `k` = resultado de `calcAlloc`), por projeto, anos e meses. Fica em cache até `S.ver` mudar; `touch(desc)` incrementa a versão, registra a alteração e agenda a gravação.
- `render()` redesenha a tela inteira a partir de `S`. Ações de clique usam `data-act="nome"` e ficam no objeto `A`; campos usam `data-*` e são tratados nos listeners de `input`/`change`/`keydown` no fim do arquivo.

## 5. Regras de negócio

### Cálculo de uma alocação (`calcAlloc`, em core.js)

```
bruto      = horas executadas × R$/h × fator          (ou o valor bruto fixo digitado na planilha)
base       = bruto ÷ (1 + por fora)                    (por fora = CBS + IBS do ano; zero até 2026)
impostos   = base × (PIS + COFINS + INSS + ISSQN) + (bruto − base)      — zero se o projeto for Isento
líquido    = bruto − impostos
custo      = horas executadas × custo/h
resultado  = líquido − custo
MB         = resultado ÷ líquido
```

- **Impostos por ano:** cada mês usa as alíquotas do **seu ano** (`taxesFor`). Fonte, em ordem: DRP (aba Parametro) → tabela por ano gravada no Database → alíquota única do Config. A partir de 2027 o ratecard do DRP já embute CBS/IBS (× 1,085), por isso eles saem "por fora". `taxFactor` = (1 − por dentro) ÷ (1 + por fora).
- **Tributação:** vem do campo **Funding** do contrato (Sim = Isento). Projeto sem contrato é Tributado. Contratos do mesmo projeto com Funding diferente geram o aviso "conflito" (a planilha usa o primeiro).
- **Faixas de margem:** abaixo de 20% vermelho, de 20% a 28,9% amarelo, 29% ou mais verde (`MB_RED`, `MB_GREEN`).
- **Horas provisionadas** não mudam o faturamento: o bruto segue as executadas.

### Ratecard e custo sugeridos (`rateFor`)

O formulário de alocação filtra **iStudio → Papel → Senioridade** e busca no DRP o ratecard (R$/h) e o custo/h com overhead do **ano do mês de execução**. Se o DRP não cobre o ano, usa o mais próximo e avisa. Sem DRP, usa a aba Perfis do Config, com o OPEX da aba Impostos sobre o custo. Os valores sugeridos podem ser alterados à mão.

### Projeto

- **Tipo de projeto** (Config, aba Projetos): Escopo Fechado, Time & Material ou Staff Augmentation. **Margem DRP**: a margem prevista na proposta, digitada ao criar ou editar o projeto.
- **Indicadores da página do projeto**, em três grupos de tom de cinza:
  - **Contrato**: Valor assinado (soma dos contratos) e Consumido (bruto de todo o período), com o saldo.
  - **Ano do filtro**: Líquido e Margem do ano.
  - **Projeção**: Margem projetada e Margem DRP.
- **Margem projetada** (`projSummary`): só contratos com status **CONFIRMADO ou FECHADO**. O valor assinado deles é faturado inteiro no fim do contrato; o saldo não consumido não tem custo e vira resultado (com os impostos do ano de término do contrato, se tributado). Em **Time & Material e Staff Augmentation** a projetada fica em 0 (`projetaSaldo`).
- **Financeiro mensal**: uma linha por mês, subtotal por ano, total do projeto, saldo não consumido e total projetado. O subtítulo diz de onde vêm os impostos.

### Ajuste de horas

- Mês por vez, agrupado cliente › projeto › profissional. Filtros: Mês, Cliente, **Projeto** (depende do cliente), Buscar, Mostrar (todos, executado ≠ provisionado, só os alterados).
- **Provisionado e Executado são editáveis.** Dias de ausência descontam do provisionado (horas por dia = horas úteis ÷ dias úteis do mês, da aba Dias Uteis); preencher dias escolhe "Férias" como motivo.
- As alterações ficam **pendentes** (`S.adj.draft`) até **Aplicar**. Ao aplicar, as horas vão para a planilha e a coluna **Obs** recebe o registro, por exemplo `Férias 160→120h (5 dias): Provisionado 160→168h [02/12]`.
- **Replicar para todos**: põe as mesmas horas provisionadas, executadas ou as duas em todos os profissionais da lista. **Só aparece, e só funciona, com um cliente e um projeto escolhidos**, para nunca alterar vários projetos de uma vez (`adjReplicate` recusa sem os dois).

### Dashboard

- 4 visões prontas (Visão executiva, Rentabilidade, Time e horas, Contratos), 13 tipos de widget, filtros por ano, período (ano, acumulado, trimestre, mês) e dimensão. Clicar numa barra filtra o restante.
- O layout é personalizável e fica no `localStorage` (`sh-dash-v1`); pode ser exportado e importado em `.json`. `sanitizeDash` migra o layout padrão antigo da Visão executiva para o atual, e nunca mexe num layout que a pessoa já mudou.
- **Pontos de atenção**: margem negativa ou abaixo de 20%, contrato estourado ou com 90% consumido, contrato que termina em até 60 dias, alocação depois do fim do contrato, receita sem contrato e lançamentos sem horas executadas em meses fechados.
- Sem lançamentos no período anterior, um único aviso acima dos indicadores diz isso (não se repete em cada card).

## 6. Uso em equipe

- **Trava de edição** (`_safeharbor.lock`): batida a cada 60 s; a trava expira em 3 min se o app fechar; 10 min sem atividade liberam a edição. Outra pessoa pode pedir para editar. Depende da sincronização do OneDrive (alguns segundos).
- **Gravação automática** (3,5 s depois da última alteração), ou manual com **Salvar agora**. Backup na 1ª gravação da sessão.
- **Proteção contra sobrescrita**: se o arquivo mudou por fora (Excel, OneDrive), o app pergunta se recarrega ou sobrescreve, e consegue recuperar itens que seriam perdidos (`lostItems`, `mergeLost`).

## 7. Design e textos (Design System AI/R)

- **Monocromático**: preto, branco e rampa de cinzas. Títulos leves (Inter Tight / Neue Haas), números e rótulos em **Roboto Mono**, formas retas com o **canto superior direito cortado** (`clip-path`), único ícone a seta ↗, rótulo "Internal".
- **Cor só para dado e status**: `--pos` (verde), `--att` (âmbar), `--neg` (vermelho), `--data` (azul dos gráficos). Ações destrutivas (Excluir, Remover) em **vermelho** (`.btn.danger`) e sempre com confirmação.
- Temas **claro e escuro**. Os cards de indicador são cinza-claro nos dois temas, com texto preto e as cores de status do tema claro.
- Tamanho mínimo de rótulos, chips, botões e cabeçalhos: **12 px**. Texto sobre cinza com peso 400.
- Tabelas longas usam `.tbl-wrap.tall` (rolagem própria, cabeçalho fixo). A ação de cada linha da tabela do time é **Editar** + menu **⋯** (`details.rowmenu`).
- **Textos em português**, em sentença, sem "(s)": use `plur(n, 'contrato', 'contratos')`. Botões dizem o que fazem ("Aplicar 3 ajustes"). Explicações de números ficam no "i" (`info(texto)`).
- O CSS fica no `<style>` do template, em camadas: base, componentes AI/R, sinais em cor, hover, dashboard e revisão de UX. Cada componente é definido **uma vez**; não crie regra que sobrescreva outra mais acima sem necessidade.

## 8. Mapa do código

### core.js (`window.SHCore`)

| Função | Faz |
|---|---|
| `load(buf)` | Lê o Database: clientes, projetos, propostas, alocações, impostos, dias úteis, listas |
| `refreshTrib(m)` | Recalcula a tributação de cada projeto pelo Funding dos contratos |
| `taxesFor`, `taxFactor`, `calcAlloc` | Impostos do ano do mês e cálculo de uma alocação |
| `exportXlsx(m)` | Grava o Database preservando o arquivo original: células, fórmulas, tabelas e a tabela de impostos por ano |
| `loadConfig`, `exportConfig` | Lê e grava o Config (inclui Tipo de Projeto e Margem DRP) |
| `loadDRP(buf)` | Lê Custo Referência e Parametro do DRP |

### template.html (por seção, na ordem do arquivo)

| Seção | Funções principais |
|---|---|
| Utilidades e estado | `esc`, `plur`, `brl`, `pct`, `mbBand`, `mbChip`, `S` |
| Permissões | `lvl`, `canView`, `canProject`, `canTeam`, `canAdmin` |
| Dados derivados | `derive`, `touch`, `statusOf`, `projSummary`, `TEAM_SORT` |
| Telas | `render`, `welcome`, `viewProjects`, `viewProject`, `viewHoras` (+ `adjRows`, `adjVisible`, `adjReplicate`, `adjInput`, `adjApply`), `viewExport`, `viewPerfis` |
| Formulários | `modalHtml`, `propFields`, `rateFor`, `istSelect`, `papelField`, `senField`, `autoRate` |
| Ações | objeto `A` (uma chave por `data-act`), `cloneAlloc`, `makeSheet` |
| Pasta e gravação | `FS_OK`, `loadDrp`, `applyDrp`, `drpReminder`, `scheduleSave`, `saveLabel` |
| Proteção e backups | `fpKeys`, `lostItems`, `mergeLost`, `BACKUP_DAYS` |
| Trava | `LOCK_FILE`, `setLockState`, `lockBanner` |
| Dashboard | `METRICS`, `DIMS`, `facts`, `agg`, `dashCtx`, `WT`, `CATALOG`, `defaultBoards`, `sanitizeDash`, widgets `wKpi`…`wQuarter`, `viewDash`, `dashModal` |
| Eventos | listeners de `click`, `input`, `change`, `keydown` no fim do arquivo |

## 9. Pegadinhas conhecidas (já aconteceram)

1. **Comentário `//` no meio de uma linha** comenta o resto do código da linha e quebra o app inteiro ("S is not defined"). O código é denso, com vários comandos por linha: para comentar no meio, use `/* … */`.
2. **Não declare de novo um nome que já existe** (`const fmtDate` duplicado quebrou o app). Antes de criar uma função, procure o nome no arquivo. Funções de gráfico usam variáveis locais `pl`, `pr`, `pt`, `pb`: por isso o helper de plural se chama `plur`.
3. **O build é obrigatório**: o app que as pessoas abrem é o de `dist/` e o do pacote, não o `src/`.
4. **Fórmulas das abas BL_** são escritas pelo app em `exportXlsx`. Mudar uma regra de cálculo exige mudar **as duas pontas**: `calcAlloc` (o que o app mostra) e a fórmula da planilha (o que o Excel mostra).
5. **PowerShell 5.1**: scripts com acento precisam de UTF-8 **com BOM**; em `@(a, b, c * 8)` a vírgula vem antes do `*` (use parênteses); arrays de um elemento se desmancham (use `@(...)`).
6. **Fim de linha**: o Git do Windows converte para CRLF na cópia de trabalho. Substituições de várias linhas precisam respeitar isso.
7. **Repositório público**: nunca versione planilhas reais, o DRP, backups ou capturas com dados reais. O `.gitignore` bloqueia `*.xlsx` (com exceção das duas planilhas vazias do pacote) e `*.png`.

## 10. Como testar

- **Automatizado**: `tests/*.py` com Playwright (Python). Precisam de cópias das planilhas em `tests/fixtures/` (não versionadas). Veja `tests/fixtures/README.md`.
- **Manual mínimo** depois de qualquer mudança, no Chrome, com dados fictícios:
  1. Abrir o app, conectar uma pasta com Database e Config vazios (os do pacote servem) e clicar em **Editar**.
  2. Criar cliente e projeto, um contrato e duas alocações em meses diferentes.
  3. Conferir a página do projeto (indicadores, Financeiro mensal, Time), o Ajuste de horas e o dashboard, nos temas claro e escuro.
  4. Abrir o Console do navegador (F12) e confirmar que não há erros.
  5. Abrir o Database gravado no Excel e conferir que as fórmulas das abas BL_ batem com o app.

## 11. Histórico de decisões

| Quando | Decisão |
|---|---|
| nov/2026 | Pacote para POD nova: app no padrão AI/R, Database e Config vazios, guia do time em PDF, tudo dentro da pasta Financeiro e **sem compactar** |
| nov/2026 | Perfis, custos e ratecards passam a vir do **DRP** da gestão (aba Custo Referência); o app confere o DRP sempre que abre |
| nov/2026 | Financeiro mensal com subtotal por ano e total do projeto; "i" explicando cada indicador; tabela do time ordenável |
| nov/2026 | Margem projetada: o saldo é faturado inteiro no fim e entra 100% como resultado; só contratos Confirmado/Fechado |
| nov/2026 | Tipo de projeto e Margem DRP gravados no Config; T&M e Staff Augmentation com projetada 0 |
| nov/2026 | Impostos por ano lidos do DRP, com CBS/IBS por fora a partir de 2027, seguindo a conta do próprio DRP |
| nov/2026 | Revisão de UX em 13 itens (contraste, foco, tabela do time, grupos de indicadores, textos, botões, CSS consolidado) |
| dez/2026 | Horas provisionadas editáveis no Ajuste de horas; "Replicar para todos" limitado a um cliente e um projeto |

Pendências conhecidas, não pedidas ainda: custo de hora extra (premium), base de custo mista, contratos duplicados, lançamentos órfãos, mais validações nos formulários, trava mais robusta e separação de dados por cliente.
