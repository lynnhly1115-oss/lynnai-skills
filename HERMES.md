# Install LynnAI Skills in Hermes

Each Skill is an independent public repository. Install only the ones you need:

```bash
hermes skills install lynnhly1115-oss/ai-live-action-asset-breakdown --yes
hermes skills install lynnhly1115-oss/duanju-schedule-table --yes
hermes skills install lynnhly1115-oss/screen-art-department-breakdown --yes
```

Restart Hermes Desktop after installation. Then invoke a Skill by name, for example:

```text
Use $screen-art-department-breakdown to review this complete film script and prepare the art requirement workbooks.
```

Each repository contains its complete `SKILL.md`, scripts, references, tests, and dependency files. Missing Python packages are installed into the user's LynnAI cache when first needed; Hermes' own Python environment and system Python are not modified.

For supported input formats and review requirements, read that Skill's `SKILL.md` in its standalone repository.
