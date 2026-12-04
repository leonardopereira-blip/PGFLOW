# Instrucoes para o Claude

Siga integralmente as regras de `AGENTS.md` (as mesmas usadas pelo ChatGPT/Codex) e `REENTRADAS.md` quando o pedido envolver reentradas.

@AGENTS.md

## Resumo para o Claude

- Envie as alteracoes implementadas direto para `main`; o workflow `atualizar-testes.yml` atualiza o ambiente de testes.
- Nao ha workflow de publicacao em producao neste repositorio: nunca crie versao nem altere implantacoes de producao sem pedido explicito, e nunca execute `publicar.cmd`.
- Depois do push, acompanhe o workflow do commit (`gh run list` / `gh run watch`) e informe o resultado; sem acesso ao resultado, diga que a atualizacao nao foi confirmada.
