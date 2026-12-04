---
name: verify-msteams-mcp
description: Verifica mudanças no msteams-mcp com um cliente MCP conectado ao servidor compilado por stdio. Use após alterar ferramentas, recursos, sessão ou permissões expostos pelo MCP.
---

# Verificar o msteams-mcp

## Launch

Na raiz da worktree, use Node.js 20 ou superior e instale as dependências com `npm ci`. Rode a verificação completa com um comando.

```sh
npm run build && .agents/skills/verify-msteams-mcp/bin/verify.mjs
```

O cliente do SDK inicia `node dist/index.js` como processo filho e conversa com ele por stdio. O servidor está pronto quando responde a `initialize` como `teams-mcp`, na versão do `package.json`, com suporte a ferramentas e recursos. O processo dura uma execução e dispensa porta, servidor persistente, navegador e banco de dados. A consulta de favoritos usa os serviços do Teams.

Se existir uma sessão local, o processo usa o diretório definido em `TEAMS_CONFIG_DIR` ou o padrão do produto. Sem snapshot de sessão, usa um diretório vazio e temporário desta execução. O servidor mantém o lock da sessão durante cada chamada. Rode uma verificação por vez e deixe que qualquer operação em andamento na mesma sessão termine antes de começar.

## Doctor

A primeira chamada após `initialize` é `teams_status`. O helper confere a identidade do servidor, a versão, as capacidades e os campos obrigatórios de status. A linha `Doctor` informa se a sessão disponibiliza credenciais de busca, mensagens e favoritos. Ela indica o estado local das credenciais. A chamada de favoritos confirma o acesso ao Teams.

Se faltarem credenciais, siga com os fluxos disponíveis e registre `unverified: login ausente` onde couber. Se houver erro de transporte ou do servidor, leia a etapa indicada na evidência. Depois de uma falha no Drive, o helper faz uma nova consulta de status para distinguir uma quebra no fluxo de um servidor que parou de responder.

## Drive

Veja os [triggers do mapa](features/README.md) e passe ao helper apenas os IDs que correspondem ao diff. Por exemplo, para mudanças em autorização e registro de ferramentas, rode:

```sh
npm run build && .agents/skills/verify-msteams-mcp/bin/verify.mjs catalogo envio
```

A execução usa `TEAMS_READ_ONLY=1`. Para leituras autenticadas, use os recursos indicados no mapa. O servidor pode renovar a sessão automaticamente quando uma chamada de ferramenta recebe erro de autenticação. Por isso o helper usa `resources/read` para perfil e favoritos e, em `tools/call`, chama `teams_status`, a sondagem de bloqueio e uma busca, esta só quando o Doctor informa sessão válida. A sondagem de envio passa um objeto vazio, sem conteúdo nem destinatário.

## Evidence

Abra o `resultado.txt` no caminho exibido na última linha. O arquivo fica em `debug-output/verify-msteams-mcp-*/` e registra as chamadas, as condições verificadas, os caminhos indisponíveis e o resultado. Para favoritos, a evidência inclui a contagem da lista completa retornada pelo Teams. Para a tentativa de envio, exige `isError` e `ACCESS_DENIED` do servidor. As respostas brutas ficam em memória. O helper omite os logs do processo, os dados pessoais e as credenciais.

O código de saída é `0` quando os fluxos executáveis passam, `1` quando uma prova falha e `2` para argumentos ou pré-requisitos locais inválidos. Leia também os marcadores `unverified` e `verified-unreachable` para saber quais fluxos ficaram sem prova. O envio com persistência fica sem prova automática, como explica o fluxo [`envio`](features/envio.md).

## Cleanup

O transporte do SDK fecha o processo MCP ao fim da execução, inclusive em falhas. O helper remove o diretório temporário de sessão, se criado, e mantém o `resultado.txt` para inspeção. A execução normal preserva o snapshot e o perfil do navegador da sessão existente. A exceção é a [`busca`](features/busca.md): se o Teams recusar um token ainda válido, o servidor renova a sessão em segundo plano, regrava o snapshot e pode usar o perfil do navegador sem abrir janela.

## Helpers

- [`bin/verify.mjs`](bin/verify.mjs) é o cliente executável. Depois de compilar, rode `.agents/skills/verify-msteams-mcp/bin/verify.mjs [catalogo] [busca] [sessao] [favoritos] [envio]`. Sem IDs, percorre o mapa inteiro.
