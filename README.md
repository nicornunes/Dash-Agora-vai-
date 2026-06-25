# Perplexity MCP Server

This repository is configured to use the [Perplexity](https://www.perplexity.ai/)
MCP server (`server-perplexity-ask`) with Claude Code, defined in
[`.mcp.json`](./.mcp.json).

## Setup

1. Get a Perplexity API key from the
   [Perplexity API settings](https://www.perplexity.ai/settings/api).

2. Set the key in your environment before launching Claude Code:

   ```bash
   export PERPLEXITY_API_KEY="your-api-key-here"
   ```

3. The server runs on demand via `npx` (Node.js required) — no manual
   install is needed. The first invocation downloads `server-perplexity-ask`
   automatically.

## Usage

Once configured, approve the `perplexity-ask` MCP server when Claude Code
prompts you (project-scoped servers require approval on first use). You can
then ask Claude to search the web via Perplexity, e.g. "use Perplexity to
look up the latest …".

## Tools provided

- `perplexity_ask` — converses with the Perplexity Sonar API for live,
  web-grounded answers.
