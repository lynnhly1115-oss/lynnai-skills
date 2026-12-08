# LynnAI Skills Directory

LynnAI's reusable Codex and Hermes Skills are now maintained in individual public repositories. This repository remains as a directory and transition page; use the standalone repositories below for installation and updates.

## Skills

| Skill | What it does | Repository |
| --- | --- | --- |
| AI 真人剧本资产统计 | Builds a deduplicated character, scene, and actor-used prop inventory with image placeholders. | [ai-live-action-asset-breakdown](https://github.com/lynnhly1115-oss/ai-live-action-asset-breakdown) |
| 短剧顺场表 | Creates a reviewed Excel schedule table in script order. | [duanju-schedule-table](https://github.com/lynnhly1115-oss/duanju-schedule-table) |
| 影视美术拆解 | Produces four checked, separate workbooks for film, television, and short-drama art requirements. | [screen-art-department-breakdown](https://github.com/lynnhly1115-oss/screen-art-department-breakdown) |

## Install

Install the individual Skills from Hermes:

```bash
hermes skills install lynnhly1115-oss/ai-live-action-asset-breakdown --yes
hermes skills install lynnhly1115-oss/duanju-schedule-table --yes
hermes skills install lynnhly1115-oss/screen-art-department-breakdown --yes
```

For Codex or another agent, install the standalone repository that contains the Skill you need. Each repository has its own `SKILL.md`, helper scripts, references, tests, and license.

## Other Projects

- [LynnFramenFlow](https://github.com/lynnhly1115-oss/LynnFramenFlow): a lightweight Windows desktop interface for portable ComfyUI.
- [Windows installer workspace](windows-installer/README.md): reserved for the LynnAI Windows installation project.

## Repository Structure

```text
lynnai-skills/
├── README.md                 # This directory and migration guide
├── AGENTS.md                 # Guidance for this directory repository
├── HERMES.md                 # Standalone Skill installation commands
├── CONTRIBUTING.md           # Contribution routing
├── windows-installer/        # Windows installation project workspace
└── skill-name/README.md      # Migration pointer to each standalone Skill
```

The original Skill source folders have moved to their standalone repositories. Their remaining folder pages point to the current source.
