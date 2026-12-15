# Contexto do projeto: Gestão Financeira de Projetos (Safe Harbor Financeiro)

Documento de passagem para quem vai continuar o desenvolvimento, pessoa ou LLM. Ele descreve o estado do projeto em dezembro de 2026 (último commit: ver `codigo/VERSAO.txt`). Leia inteiro antes de mexer no código.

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
  template.html   Interface: HTML, CSS e JS das telas (~3.300 linhas)
  core.js         Motor da planilha: leitura e gravação de XLSX, fórmulas, cálculos, Config, DRP e DRP de venda (~990 linhas)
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
| `_safeharbor_diario/` | Diário de alterações: um JSON por gravação, com quem, computador, quando e o antes/depois de cada item | cria; apaga os com mais de 90 dias |
| `_safeharbor_config/` | Cadastro compartilhado | cria e atualiza |
| *(navegador)* IndexedDB `safeharbor-fs` | Pendências, cópia do último arquivo, fila e cópia do Histórico (veja a seção 6) | cria; apaga o que tem mais de 30 dias |

### Database.xlsx

- **`1. Config`**: espelho técnico das regras do Config, para as fórmulas das abas `BL_` funcionarem no Excel. Inclui uma tabela **"Ano (impostos)"** com os impostos por ano (PIS, COFINS, INSS, ISSQN, fora). O app atualiza essa aba; ninguém edita à mão.
- **`2. Propostas`** (tabela `tbl_Propostas`): um contrato por linha. Colunas: PowerHouse, Proposta, Cliente, Projeto, Ano Fiscal, Chance de Conversão, iStudio, Pre Sales Lead, Start Date, End Date, COLT OPT, Valor Assinado, Valor Usado, Delta, Funding, Projeto - Config.
- **`BL_<Cliente>`** (uma por cliente, criada a partir de `BL_Template`): billing, uma alocação por linha (profissional × mês). Colunas: Nome da Proposta, Cliente, Projeto, iStudio, Papel, Senioridade, Vaga Intranet, Profissional, Custo Profissional, R$/H, Mês de Execução, Horas Provisionadas, Horas Executadas, Valor Bruto, Valor Liquido, Resultado Bruto, MB Profissional, Status da Receita, Obs, PIS, COFINS, INSS, ISSQN, Custo Total Profissional. As colunas de valor são **fórmulas** que o app escreve (`exportXlsx`).

### Config.xlsx

Abas: Leia-me, Impostos (PIS, COFINS, INSS, ISSQN, OPEX), Perfis (só usada sem DRP), Dias Uteis (mês, dias úteis, horas úteis), Revenue State, Status da Proposta, PowerHouse, **Editores** (opcional: nomes de quem usa o app, lidos para a lista de nomes) e **Projetos** (Status, Chave `Cliente|Projeto`, Tributação, **Tipo de Projeto**, **Margem DRP**, mantida pelo app).

### DRP (somente leitura)

- **Custo Referência**: Innovation Studio, Perfil, Senioridade e, por ano (2026 em diante), custo com overhead (*PC para Ratecard (com overhead)*), custo sem overhead e **Ratecard 40%**. Colunas lidas pelo nome.
- **Parametro**: tabela ANO | IMPOSTOS | alíquota, com ISSQN, PIS/COFINS e INSS (por dentro) e, a partir de 2027, CBS e IBS (por fora).
### DRP de venda (importado no Novo projeto, não fica na pasta)

- É o DRP que a pré-venda preenche para precificar um projeto (mesmo modelo de arquivo). loadDrpVenda (core.js) lê a aba **Abertura** (cliente, tipo de solicitação, modelo de medição, gestão, mês de início e de fim, filial), as abas **DRP <ano>** (cabeçalho com PERFIL e SENIORIDADE; uma posição por linha com horas > 0) e o **P&L** (receita bruta, líquida, custo, lucro, meses). As colunas são achadas pelo texto do cabeçalho. Abas Controle e Resumo SF são ignoradas.
- drpBuild (template.html) monta a prévia: R$/h = receita da linha ÷ horas da linha e custo/h = custo total da linha ÷ horas da linha, para a soma das alocações bater com o DRP. **Escopo Fechado**: distribuirHoras preenche os meses do ano em ordem com as horas úteis da aba Dias Uteis da Config × quantidade, e a sobra vai para o último mês (aviso). Fora do Escopo Fechado, as horas da aba são por mês e se repetem em cada mês. Posição sem nome vira "A contratar – Perfil Senioridade (posição N)". Managed Squad, AMS e MSA viram Escopo Fechado, com o modelo na Obs.
- O nome do projeto não existe no DRP: é digitado na prévia. Nada é gravado até **Criar projeto**, que cria cliente (se novo, com aba BL_), projeto, contrato e alocações e chama 	ouch.
 (`Vaaaammdd` no nome). Toda vez que abre, mostra a versão em uso e lembra de mantê-la atualizada.

## 4. Modelo em memória

- `S`: estado global da interface (`template.html`). Campos principais: `m` (modelo carregado), `view`, `projId`, `f` (filtros do dashboard), `adj` (Ajuste de horas: `month`, `client`, `proj`, `q`, `only`, `draft`), `src` (pasta conectada), `lock`, `save`, `drp`, `drpInfo`, `changes`, `base` (itens do arquivo na última leitura ou gravação, base da mescla), `merge` (mescla com conflitos à espera de escolha), `hist` e `hq` (tela Histórico), `copies` e `excelOpen` (cópias de conflito e Excel aberto).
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

Ao editar uma alocação que tem meses seguintes (mesmo profissional, mesma aba BL_ e mesmo projeto, `rateFwdRows`), o formulário oferece a caixa **"Aplicar este valor hora (R$/h) aos meses seguintes"** (`rateForward`). Marcada, o R$/h salvo vai também para essas alocações, e a descrição da alteração diz quantas mudaram.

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

### Trava de edição (`_safeharbor.lock`)

- Batida a cada 60 s; a trava expira em 3 min se o app fechar; 10 min sem atividade liberam a edição. Outra pessoa pode pedir para editar.
- **Confirmação ao pegar a trava** (`acquireLock`): o app grava a trava e relê o arquivo em `LOCK_CONFIRM` = 1,5 s, 3,5 s, 5 s e 10 s (cerca de 20 s no total, com uma tela de espera). Se outra sessão aparecer na trava nesse meio-tempo, desiste e fica em modo leitura. Isso cobre a demora de sincronização do OneDrive.
- A trava guarda nome, `device` (nome do computador, opcional, digitado pela pessoa) e `deviceId` (aleatório, no `localStorage` `sh-device`). `lockBanner` mostra o computador, o caso "você mesmo(a) em outro computador ou navegador" e um aviso quando o arquivo foi gravado há menos de 5 min por outra sessão.
- `releaseLock` grava as alterações pendentes antes de liberar; se a gravação não for concluída (por exemplo, conflito à espera de escolha), **não libera**.
- **Nome** (`openNameModal`, modal `lockName`): escolhido numa lista (`knownNames`: aba **Editores** do Config, nomes do diário e quem está na trava) ou "Outro nome…". Grafia diferente de um nome da lista é corrigida para o da lista; mesmo primeiro nome de outra pessoa pede confirmação. Fica no `localStorage`; **não é login**.

### Gravação com mescla item a item

- **Gravação automática** (3,5 s depois da última alteração), ou manual com **Salvar agora**. Backup na 1ª gravação da sessão em `_backups_safeharbor/`.
- **Itens** (`itemsOf(m)`): o modelo vira um mapa de itens com chave estável: cliente `c|cliente`, projeto `j|cliente|projeto`, contrato `p|cliente|projeto|proposta`, alocação `a|cliente|projeto|profissional|mês`, cada uma com `#n` para repetidos. Só entram campos preenchidos e não calculados (colunas de fórmula ficam de fora). Projeto vazio (sem alocação, contrato, tipo nem margem) não entra.
- **Mescla de 3 vias** (`mergeWithFile`): base = `S.base` (o arquivo como foi lido ou gravado por último), minha = `S.m`, do arquivo = o Database e o Config relidos. Item que só eu mudei é aplicado; item que só o arquivo mudou é mantido; o mesmo item mudado dos dois lados, de forma diferente, é **conflito**.
- `saveNow`: se o arquivo mudou desde a leitura, mescla antes de gravar. Sem conflito, grava direto e avisa quantas alterações de fora foram mantidas. Com conflito, guarda em `S.merge`, abre o modal **Mesclar com a versão atual do arquivo** (campo a campo, "Minha versão" ou "Versão do arquivo", e os botões "Ficar com todas…") e **não grava** até a escolha. `finishMerge` aplica a escolha, mantém projetos vazios desta sessão, remapeia `S.projId` e os ids do rascunho do Ajuste de horas e atualiza `S.base`.
- `applyItems(T, lista)` aplica itens num modelo na ordem cliente → projeto → contrato → alocação; cria a aba BL_ de cliente novo com `makeSheet`; só exclui um projeto se nada mais o usa.
- `checkExternal` (verificação periódica): sem alterações pendentes, recarrega o arquivo; com pendentes, mescla em memória e, se houver conflito, mostra a faixa "Você e outra versão do arquivo mudaram o mesmo item" com **Resolver**.
- Depois de cada gravação, `verifyAfterSave` relê o arquivo em 60 s e 300 s, para pegar uma versão antiga trazida de volta pela sincronização.

### Diário e proteção

- **Diário** (`writeDiary`): a cada gravação, um JSON em `_safeharbor_diario/` com nome `aaaammdd_hhmmss_<nome>_<sessão>_<ms>.json` (com sufixo `-2`, `-3` se já existir), contendo quem, computador, quando, `saveId` (marca desta gravação), `base` (marca do arquivo de onde ela partiu) e as operações (`k` = chave do item, `op` add/upd/del, `antes`, `depois`). Registros antigos (v1) tinham `dbModified` no lugar das marcas e são ignorados pela conferência. `pruneDiary` apaga os com mais de 90 dias. A tela **Histórico** (`viewHist`, menu lateral) lista as gravações com busca (`S.hq.q`) e esconde as que não tiveram alteração.
- **Marca da gravação** (`saveId`): `saveNow` gera a marca, grava **primeiro o diário** e depois o Database com a marca na propriedade personalizada `SafeHarborGravacao` de `docProps/custom.xml` (`writeSaveId`/`readSaveId` no core.js; o Excel preserva essa propriedade). `C.load` devolve `m.saveId`. Se o Database não chegar a ser gravado, o registro do diário é apagado (`removeDiary`) e a marca volta.
- **Versão antiga gravada por cima** (`diaryCheck`, só informativo): parte da marca que está no arquivo e segue a corrente `base → saveId` do diário. As gravações que descendem dessa marca deveriam estar no arquivo; se algum item delas não tem o valor `depois`, abre o modal **O arquivo pode ser de uma versão anterior**, com botão único **Entendi** (os itens vão para `sh-diary-ack`). O app não restaura nada. Gravações de outras sessões só contam depois de `DRIFT_MIN` (15 min), tempo para o Database delas sincronizar. Sem marca no arquivo, ou sem o registro dela no diário (ainda sincronizando), não confere. Não usa o horário dos computadores para ordenar.
- **Cópias de conflito do OneDrive** (`conflictCopies`: nomes que começam com `<nome>-` ou `<nome> (`): faixa com **Comparar e incorporar** (comparação de 2 vias com o arquivo principal, "Trazer marcados") e **Arquivar a cópia** (move para `_backups_safeharbor/`). Cópias do Config só são mostradas.
- **Excel aberto** (`excelOpenIn`): o arquivo `~$<nome>` na pasta indica o Excel aberto **neste computador**; o app mostra um aviso.
- **Sumiço total**: o modal "A planilha foi sobrescrita e perdeu alterações do app" (`lostItems`, `checkStoredSave`, Recuperar) foi **removido** em dez/2026, porque dava alarme falso quando o Database de outra pessoa chegava pela sincronização. O modal antigo `conflict` (Recarregar/Sobrescrever) não é mais aberto por nenhum caminho.
- O Obs do Ajuste de horas ganhou o nome de quem aplicou: `[02/12 · Maria Souza]`.

### Cache local, fila e cópia do arquivo (IndexedDB do navegador)

- Banco `safeharbor-fs`, store `kv` (helper `idb`: `get`, `set`, `del`, `keys`). O app **não vê o envio do OneDrive ao SharePoint**: "gravado" é sempre "gravado no arquivo da pasta local". Ler o estado do SharePoint só seria possível pela Graph (plano de migração para Lists).
- **Pendências** (`journal`, chamado por `touch`, por `finishMerge` e depois de gravar): chave `pend:<pasta>/<Database>:<SESSION>` com `changes` (descrições) e `ops` = `opsOf(S.base, itemsOf(S.m))`. Apagada quando não há mais alterações.
- **Recuperação** (`pendCheck` ao abrir a pasta, modal `pend`, `pendRecover`): pega pendências de sessões que não estão vivas. Cada aba marca `sh-alive:<SESSION>` no `localStorage` a cada 15 s; acima de 90 s sem marcar, a sessão conta como fechada. Para recuperar, exige a trava, monta `S.base` com os valores `antes` das operações, aplica os `depois` em `S.m`, força `S.src.lastModified = -1` e chama `saveNow`, que mescla com o arquivo (conflito vai para o modal de mescla). `pendDiscard` apaga com confirmação. Pendências com mais de 30 dias são apagadas.
- **Cópia do arquivo** (`saveSnap`, chave `snap:last`): bytes do Database e do Config depois de abrir e de cada gravação. `openSnap` abre em `S.cacheMode` (sem `S.src`): `lvl()` devolve `visit`, sem trava, sem DRP (impostos pela tabela por ano do Database). `leaveCache` volta à tela inicial.
- **Fila** (`qlog`, chave `fila:<pasta>/<Database>`, 30 dias, até 300 eventos, gravações em série por `qChain`): `ok`, `erro`, `espera` (mescla) e `aviso` (conferência em que o arquivo mudou, pendência descartada). `verifyAfterSave(rótulo)` registra a conferência de 1 e 5 minutos. `queueSection()` desenha a fila no topo do Histórico.
- **Histórico** (`loadHist`, chave `hist:<pasta>/<Database>`): junta o diário da pasta (`HIST_DAYS` = 30 dias) com a cópia do navegador, por nome de arquivo do diário, e regrava a cópia. Em `S.cacheMode` mostra só a cópia. A pasta continua guardando o diário por `DIARY_DAYS` = 90 dias (usado pelos avisos).
- **Indicador** (`srcChip`, no cabeçalho): "Fonte: arquivo · hh:mm" (`S.src.readAt`), "Fonte: arquivo + cache do navegador" (há `S.changes`; clique abre o Histórico) ou "Fonte: cópia do navegador · só leitura".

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
| `loadDrpVenda(buf)`, `distribuirHoras(total, meses)` | Lê o DRP de venda (Abertura, DRP <ano>, P&L); distribui horas pela capacidade de cada mês, sobra no último |

### template.html (por seção, na ordem do arquivo)

| Seção | Funções principais |
|---|---|
| Utilidades e estado | `esc`, `plur`, `brl`, `pct`, `mbBand`, `mbChip`, `S` |
| Permissões | `lvl`, `canView`, `canProject`, `canTeam`, `canAdmin` |
| Dados derivados | `derive`, `touch`, `statusOf`, `projSummary`, `TEAM_SORT` |
| Telas | `render`, `welcome`, `viewProjects`, `viewProject`, `viewHoras` (+ `adjRows`, `adjVisible`, `adjReplicate`, `adjInput`, `adjApply`), `viewExport`, `viewPerfis`, `viewHist` |
| Formulários | `modalHtml` (inclui os modais `merge`, `drift`, `copy` e `lockName`), `propFields`, `rateFor`, `rateFwdRows`, `istSelect`, `papelField`, `senField`, `autoRate` |
| Ações | objeto `A` (uma chave por `data-act`), `cloneAlloc`, `makeSheet` |
| Importar DRP de venda | `horasUteis`, `drpBuild`, `drpTotHtml`, `drpPickFile`, `drpImportFile`; modal `drpimp` em `modalHtml` e `submitModal` |
| Pasta e gravação | `FS_OK`, `findPair`, `openFromFolder`, `loadDrp`, `applyDrp`, `drpReminder`, `scheduleSave`, `saveNow`, `checkExternal`, `verifyAfterSave`, `saveLabel` |
| Mescla por item | `stable`, `itemsOf`, `applyItems`, `mergeWithFile`, `finishMerge`, `itemLabel`, `itemDiff`, `opText` |
| Cache local e fila | `SNAP_KEY`, `HIST_DAYS`, `journal`, `journalSoon`, `pendList`, `pendCheck`, `pendRecover`, `pendDiscard`, `saveSnap`, `openSnap`, `qlog`, `loadQlog`, `srcChip`, `queueSection` |
| Diário e Histórico | `DIARY_DIR`, `DIARY_DAYS`, `deviceId`, `deviceName`, `opsOf`, `writeDiary`, `readDiary`, `pruneDiary`, `removeDiary`, `diaryCheck`, `DRIFT_MIN`, `loadHist`; no core.js `readSaveId`, `writeSaveId` |
| Cópias e Excel aberto | `conflictCopies`, `excelOpenIn`, `scanFolder`, `copiesBanner`, `copyOpen`, `copyArchive` |
| Backups | `BACKUP_DAYS`, `pruneBackups` |
| Trava e nome | `LOCK_FILE`, `LOCK_CONFIRM`, `acquireLock`, `releaseLock`, `setLockState`, `lockBanner`, `knownNames`, `openNameModal` |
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
8. **Campo ou entidade nova precisa entrar na mescla.** A gravação só leva para o arquivo o que `itemsOf` enxerga e `applyItems` sabe aplicar. Colunas novas das abas BL_ e da aba 2. Propostas entram sozinhas; um atributo novo de projeto ou cliente (como foram `tipo` e `margemDrp`) precisa ser incluído nas duas funções, senão some na primeira gravação com mescla e não aparece no diário.
9. **Mudar a chave de um item** (por exemplo, renomear cliente, projeto ou profissional) é, para a mescla e o diário, excluir um item e incluir outro. Isso é esperado; não tente "consertar" comparando nomes.
10. **Código que roda ao carregar a página não pode usar uma `const` declarada mais abaixo** (erro de "temporal dead zone"). Ex.: `markAlive` usa `SESSION`, declarada depois; por isso roda num `setTimeout(…, 0)`. Funções declaradas com `function` podem ser chamadas antes; constantes não.
11. **Chaves do cache local usam o nome da pasta e do Database** (`pend:`, `fila:`, `hist:`). Renomear a pasta Financeiro ou o arquivo faz o app começar um cache novo; o antigo fica no navegador até expirar (30 dias).
12. **Dois DRPs com o mesmo modelo de arquivo.** O da pasta (o mais recente) dá a tabela de perfis e os impostos; o de venda é de um projeto, entra só pelo botão Importar e não deve ser salvo na pasta. A importação lê os valores calculados que o Excel guarda no arquivo: um DRP salvo por uma ferramenta que não recalcula vem sem esses valores.
13. **A Abertura do DRP e o P&L contam meses de jeitos diferentes** (fim "01/03" vale março inteiro na Abertura e quase nada no P&L). A importação usa a Abertura, avisa a diferença e confere a receita pelas abas por ano, não pelo P&L.
14. **O OneDrive não sincroniza na ordem em que o app grava.** O Database de uma pessoa pode chegar às outras máquinas antes do diário dela (ou o contrário). Qualquer conferência entre diário e Database tem que esperar as duas pontas (por isso a marca `saveId`/`base`); comparar por data do arquivo deu alarme falso de "versão anterior" e o botão Restaurar desfazia edições legítimas.

## 10. Como testar

- **Automatizado**: `tests/*.py` com Playwright (Python). Precisam de cópias das planilhas em `tests/fixtures/` (não versionadas). Veja `tests/fixtures/README.md`.
- **Manual mínimo** depois de qualquer mudança, no Chrome, com dados fictícios:
  1. Abrir o app, conectar uma pasta com Database e Config vazios (os do pacote servem) e clicar em **Editar**.
  2. Criar cliente e projeto, um contrato e duas alocações em meses diferentes.
  3. Conferir a página do projeto (indicadores, Financeiro mensal, Time), o Ajuste de horas e o dashboard, nos temas claro e escuro.
  4. Abrir o Console do navegador (F12) e confirmar que não há erros.
  5. Abrir o Database gravado no Excel e conferir que as fórmulas das abas BL_ batem com o app.
  6. Se a mudança mexe em gravação, trava ou num campo novo: abrir o app em duas janelas (ou dois perfis do Chrome) na mesma pasta, alterar itens diferentes e depois o mesmo item nas duas, e conferir a mescla, o modal de conflito e a tela Histórico.

## 11. Histórico de decisões

| Quando | Decisão |
|---|---|
| nov/2026 | Pacote para POD nova: app no padrão AI/R, Database e Config vazios, guia do time em PDF, tudo dentro da pasta Financeiro |
| nov/2026 | Perfis, custos e ratecards passam a vir do **DRP** da gestão (aba Custo Referência); o app confere o DRP sempre que abre |
| nov/2026 | Financeiro mensal com subtotal por ano e total do projeto; "i" explicando cada indicador; tabela do time ordenável |
| nov/2026 | Margem projetada: o saldo é faturado inteiro no fim e entra 100% como resultado; só contratos Confirmado/Fechado |
| nov/2026 | Tipo de projeto e Margem DRP gravados no Config; T&M e Staff Augmentation com projetada 0 |
| nov/2026 | Impostos por ano lidos do DRP, com CBS/IBS por fora a partir de 2027, seguindo a conta do próprio DRP |
| nov/2026 | Revisão de UX em 13 itens (contraste, foco, tabela do time, grupos de indicadores, textos, botões, CSS consolidado) |
| dez/2026 | Horas provisionadas editáveis no Ajuste de horas; "Replicar para todos" limitado a um cliente e um projeto |
| dez/2026 | Pacote da nova POD também em `.zip` versionado (`pacote-nova-pod/Pacote_Nova_POD_Gestao_Financeira.zip`), regerado junto com a pasta Financeiro |
| dez/2026 | Gravação com mescla item a item (3 vias) no lugar de "recarregar ou sobrescrever"; escolha só quando o mesmo item mudou dos dois lados |
| dez/2026 | Diário de alterações (`_safeharbor_diario/`, 90 dias), tela Histórico e detecção de versão antiga gravada por cima, de cópias de conflito do OneDrive e do Excel aberto |
| dez/2026 | Trava confirmada em até 20 s, com computador; nome escolhido de uma lista (aba Editores do Config); "Aplicar R$/h aos meses seguintes" na alocação |
| dez/2026 | Guia do time v1.7, com as regras de gravação, o Histórico e os avisos de proteção |
| dez/2026 | Cache local das alterações (recuperação ao reabrir), indicador da fonte dos dados, fila de gravação no Histórico, Histórico de 30 dias guardado no navegador e cópia só leitura do último arquivo. Status real do SharePoint e fila entre máquinas ficaram de fora: o navegador não vê a sincronização do OneDrive. Guia v1.8 |
| dez/2026 | Importação do DRP de venda no Novo projeto: prévia editável, horas do Escopo Fechado pelas horas úteis da Config com sobra no último mês, conferência com receita e custo do DRP (Guia v1.9) |
| dez/2026 | Marca da gravação no Database e no diário (diário gravado antes); aviso de versão anterior só informativo, sem Restaurar; aviso "A planilha foi sobrescrita" removido; guia v1.10 |

Pendências conhecidas, não pedidas ainda: custo de hora extra (premium), base de custo mista, contratos duplicados, lançamentos órfãos, mais validações nos formulários e separação de dados por cliente. Não testado em campo: a mescla e a trava com dois computadores reais no OneDrive (os testes usaram uma pasta simulada).
