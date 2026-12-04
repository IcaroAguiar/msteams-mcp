# Agent Guidelines for Teams MCP

| Regra | O que a aplica |
|---|---|
| O código em `src/` segue as regras de erro do ESLint. O prefixo `_` isenta variáveis e parâmetros da checagem de uso | `eslint.config.js` via `npm run lint` |
| Ciclos e imports de produção que violam as fronteiras entre camadas ficam restritos à linha de base | `quality/check-imports.mjs` via `npm run lint` |
| Arquivos de produção têm até 500 linhas. Arquivos acima do limite podem manter ou reduzir o tamanho registrado | `quality/check-file-size.mjs` via `npm run lint` |
| A confirmação do login exige um token válido. O fluxo visível aguarda o login manual quando o Teams abre com tokens expirados | `quality/check-login.mjs` via `npm run lint` |
| Os comentários no código analisado são diretivas reconhecidas ou constam, por texto e arquivo, da lista de permitidos. A lista contém só exceções em uso | `quality/check-comments.mjs` e `quality/comment-allowlist.json` via `npm run lint` |
| O projeto passa na checagem de tipos | `tsconfig.json` via `npm run typecheck` |
| A suíte local passa antes do envio de commits | Hook instalado no caminho de `git rev-parse --git-path hooks/pre-push`, acionado por `git push` com `npm run typecheck`, `npm run lint` e `npm test` |
| O gate de PR roda lint, checagem de tipos e testes afetados em até 300 segundos de execução | `.github/workflows/ci.yml` |
| A CI completa valida lint, tipos, testes e build na matriz de Node.js | `.github/workflows/full-ci.yml`, sob demanda |
| Os fluxos selecionados e executáveis passam por um cliente MCP conectado por stdio ao servidor compilado | `npm run build && .agents/skills/verify-msteams-mcp/bin/verify.mjs` |

Ao alterar comportamento, prove o fluxo afetado com o [`verify`](.agents/skills/verify-msteams-mcp/SKILL.md) e faça os testes cobrirem o resultado observável pela interface pública. Registre os fluxos que ficaram sem prova.

## Project conventions

- Keep tools composable. Use search operators to cover query variants. Keep the tool's purpose, parameters, pitfalls, and related tools in its definition in `src/tools/`.
- Call Teams endpoints through the shared `httpRequest()` client so calls get the common retry, timeout, and rate-limit handling.
- Remove completed items from `ROADMAP.md`.
- Keep CLI data on stdout and diagnostics on stderr so scripts can consume the output and MCP stdio can carry protocol messages.

## References and pitfalls

- When changing a Teams API call or parsing its responses, read [the API reference](docs/API-REFERENCE.md). Full-text search only finds replies that match the query. Use `teams_get_thread` to read the conversation in context.
- When changing session storage, browser ownership, or login recovery, read [the session data reference](docs/SESSION-DATA-REFERENCE.md) and update the affected documentation alongside the change. Check the documented recovery against the auth tool contracts and tests.
- When Teams adds a redirect host, add it to `TEAMS_HOSTS` in `src/constants.ts`. A signed-in page on an unrecognized host can leave manual login waiting until it times out.
- When testing Teams tools manually, read [the manual test script](docs/MANUAL-TEST-SCRIPT.md). An Assignments resubmission records a new submission date visible to the teacher.
