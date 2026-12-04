# Mapa de verificação do msteams-mcp

Use os `Triggers` de cada arquivo para escolher os IDs que correspondem ao diff. Sempre comece pelo Launch da [skill](../SKILL.md). O mapa cobre a entrada MCP por stdio. A CLI `msteams` e o transporte HTTP têm entradas próprias fora deste mapa.

| ID | Fluxo |
| --- | --- |
| [`catalogo`](catalogo.md) | Descobrir ferramentas e recursos e ler o esquema de busca. |
| [`busca`](busca.md) | Buscar mensagens com `teams_search` e ler o contrato da resposta. |
| [`sessao`](sessao.md) | Consultar o estado da sessão e ler o perfil da conta. |
| [`favoritos`](favoritos.md) | Ler a lista de conversas favoritas pelo recurso MCP. |
| [`envio`](envio.md) | Confirmar que o servidor bloqueia o envio em modo somente leitura. |

O Doctor roda antes de qualquer fluxo. Quando uma prova falha, consulte o caminho da evidência e a saída do Doctor após a falha. Se selecionar apenas um ID, use o resultado para relatar apenas aquele fluxo.
