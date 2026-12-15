# Modelos de prompt para as tarefas do dia a dia

Use depois do prompt inicial, na mesma conversa. Troque o que está entre `< >`.

## Nova funcionalidade

```
Tarefa: <o que você quer, do ponto de vista de quem usa o app>.
Onde: <tela ou parte do app: Dashboard, Projetos, página do projeto, Ajuste de horas, Gerar planilha>.
Quem usa: <Delivery Leader, Delivery Manager, Ops/Business Manager>.
Regra de negócio: <se houver: cálculo, permissão, filtro>.
Antes de escrever código: confirme o que entendeu em 3 a 5 linhas, diga quais funções vai alterar e se a mudança altera algum número que as pessoas já veem ou o que é gravado na planilha. Espere meu ok.
```

## Correção de problema

```
Problema: <o que acontece>.
Como reproduzir: <passo a passo, com dados fictícios>.
Esperado: <o que deveria acontecer>.
Erro no Console (F12), se houver: <cole a mensagem>.
Encontre a causa no código antes de propor a correção: diga a função e a linha, por que acontece e o que mais pode ser afetado. Depois entregue a correção no formato combinado.
```

## Revisão antes de publicar

```
Revise as mudanças que fizemos nesta conversa procurando:
1. nomes declarados duas vezes e comentários // no meio de uma linha com código;
2. cálculo diferente entre o app (calcAlloc) e a fórmula da planilha (exportXlsx);
3. textos fora do padrão (plural com "(s)", rótulos sem sentido para quem usa);
4. quebra do visual AI/R nos temas claro e escuro;
5. casos-limite: projeto sem contrato, projeto isento, mês sem alocação, planilha vazia, sem DRP na pasta.
6. gravação: campo ou entidade nova que não entra em itemsOf/applyItems (some na mescla, no diário e no cache local de pendências).
7. importação do DRP de venda: soma das alocações diferente da receita e do custo do DRP, horas do Escopo Fechado fora da regra das horas úteis (sobra no último mês), ou coluna achada por letra em vez do texto do cabeçalho.
Liste só problemas reais, do mais grave ao menos grave, com o trecho e a correção.
```

## Atualizar o guia do time

```
Atualize o guia do time (docs/guia-nova-pod/guia.html) com a mudança <descreva>.
Mantenha o estilo do guia: título de página como frase, texto curto, tabelas e cards do AI/R.
Diga em que página entra e entregue o trecho no formato combinado. O PDF é gerado depois com o Chrome:
chrome --headless=new --no-pdf-header-footer --print-to-pdf=<saída.pdf> guia.html
```

## Quando a conversa ficar longa

```
Resuma o que fizemos nesta conversa para eu continuar numa conversa nova: mudanças aplicadas (arquivo e função), decisões tomadas, o que ficou pendente e o que preciso testar. Escreva em formato que eu possa colar como complemento do 02_CONTEXTO_DO_PROJETO.md.
```
