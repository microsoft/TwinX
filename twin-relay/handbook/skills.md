A skill is a reusable Copilot workflow, written in a SKILL.md file. For example, a skill might hold your team's release-notes checklist so Twin follows the same steps each time.

These Copilot skills are different from the Skills/Guild webhook card in a Twin conversation.

## Where skills come from

Twin uses the skills available to its current Copilot session:

- Machine-global Copilot setup and the starting folder, when enableConfigDiscovery is on in Console > System Prompt > main agent(Default Twin) > Session config.
- Extra directories listed in Session config > skillDirectories. Each directory contains SKILL.md workflows.
- A channel's shared skills folder.

Install or update skills with your current Copilot configuration and install workflow.

## Add a skill directory

1. In the Console, go to System Prompt > main agent(Default Twin) > Session config.
2. Add the directory to skillDirectories. Changes save automatically.
3. Restart the affected worker when it's safe.

After a new global install, you might need to select Restart Copilot when Twin is idle.

## Check what's loaded

An installed skill isn't necessarily loaded in the current session. To check, open the conversation in the Console and go to Advanced diagnostics (SDK) > Skills.

## Use a skill

Name the skill, the source and the output:

> Use the release-notes skill to draft this week's notes from <changelog link>.

A skill doesn't bypass data permissions. It can use only sources Twin is allowed to read.

For services such as Teams and documents, see [Connected tools](/portal/guides/extend-your-twin).
