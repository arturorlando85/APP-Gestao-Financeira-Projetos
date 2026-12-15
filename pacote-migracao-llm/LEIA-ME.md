# Pacote de migração para a LLM da empresa

Este pacote leva o projeto **Gestão Financeira de Projetos** para outra LLM continuar o desenvolvimento. Ele tem o código, o contexto completo (arquitetura, regras, decisões e pegadinhas) e os prompts para começar.

## O que tem aqui

| Arquivo ou pasta | Para quê |
|---|---|
| `01_PROMPT_INICIAL.md` | O texto para colar como primeira mensagem (ou nas instruções fixas do agente) |
| `02_CONTEXTO_DO_PROJETO.md` | Tudo o que a LLM precisa saber do projeto. **Anexe sempre** |
| `03_PROMPTS_DE_TAREFA.md` | Modelos de prompt para funcionalidade nova, correção, revisão e guia |
| `codigo/src/template.html` | Interface do app. **Anexe sempre** |
| `codigo/src/core.js` | Motor das planilhas. **Anexe sempre** |
| `codigo/build.py`, `codigo/package.json` | Build oficial (Python + Node) |
| `codigo/tools/build.ps1` | Build em PowerShell, para máquinas sem Python/Node |
| `codigo/tools/gerar_planilhas_modelo.ps1` | Gera o Database e o Config vazios |
| `planilhas-modelo/` | Database.xlsx e Config.xlsx **vazios** (sem dados reais), para testar |
| `design-system/` | Tokens e regras do Design System AI/R |
| `referencia/` | Guia do time (PDF e fonte HTML, sem as capturas de tela) e o app pronto, para a LLM ver o resultado final |

## Passo a passo

1. Abra uma conversa nova na LLM da empresa. Se ela permitir agente, projeto ou instruções fixas, crie um para este app.
2. Anexe `02_CONTEXTO_DO_PROJETO.md`, `codigo/src/template.html` e `codigo/src/core.js`. Anexe os outros quando a tarefa pedir (build, planilhas, guia).
3. Cole o texto de `01_PROMPT_INICIAL.md` (entre as linhas `=====`).
4. Confira a primeira resposta: o resumo deve bater com o contexto (por exemplo: impostos por ano do DRP, margem projetada só com Confirmado/Fechado, Replicar para todos só com cliente e projeto, gravação com mescla item a item, cache local das alterações no navegador, importação do DRP de venda no Novo projeto com horas pelas horas úteis). Se a LLM disser que um arquivo foi truncado, veja a seção abaixo.
5. A partir daí, use os modelos de `03_PROMPTS_DE_TAREFA.md`.
6. Aplique as mudanças em `src/`, rode o build e teste no Chrome antes de distribuir.

## Se a LLM não aceitar arquivos grandes

`template.html` tem cerca de 360 KB (por volta de 95 mil tokens) e `core.js` cerca de 75 KB. Se a ferramenta cortar o arquivo:
- prefira o modo "projeto", "base de conhecimento" ou "agente com arquivos", que costuma aceitar arquivos maiores;
- ou anexe só o contexto e o `core.js` e cole do `template.html` apenas a seção da tarefa. O mapa do código (seção 8 do contexto) diz em que função cada parte está.

## Cuidados

- **Não envie dados reais** para a LLM: nada de Database, Config ou DRP de verdade, nem capturas com valores de clientes. Confirme na política da empresa o que pode ser enviado à ferramenta.
- O que vale é o código em `src/` do repositório. Antes de cada migração ou rodada grande, gere o pacote de novo para levar a versão mais recente:

```powershell
powershell -ExecutionPolicy Bypass -File tools\gerar_pacote_llm.ps1
```
