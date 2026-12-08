Twin connects Teams to the Copilot agent on your computer. The Twin service manages the Azure bot setup and message bridge.

{{ui}}

## Follow a message

- **Teams:** you or a teammate mentions the bot.
- **Azure Bot Service:** managed by us as part of the Twin service; forwards Teams messages to the relay.
- **Twin relay + portal:** the relay connects to your host. The portal is the browser UI for setup and management.
- **Your computer:** Twin runs Copilot and sends the reply back to Teams.

## The same Copilot, connected to Teams

- Copilot provides the model connection and toolset. Twin reuses the Copilot setup on your machine: **plugins, skills, MCP servers and other supported settings**.
- Global settings and the selected working folder's settings are discovered by default; Twin overrides and chat-level controls still apply.
- Local tools run on your computer. Copilot's model and connected services may run remotely.

Keep the host online. See [Context and control](/portal/guides/context-and-control) for session setup and [Security & privacy](/portal/guides/security-and-privacy) before sharing your bot.
