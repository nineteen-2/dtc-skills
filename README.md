# Digital Test Center skills

Agent skills for [Digital Test Center](https://www.digitaltestcenter.com) customers. A skill teaches an AI assistant (Claude, or any agent that reads the [Agent Skills](https://agentskills.io) format) to carry out a Digital Test Center task the way our team does it.

| Skill | What it does |
| --- | --- |
| [dtc-catalog-import](skills/dtc-catalog-import/SKILL.md) | Checks and fixes an Excel file of models and articles before it is imported into the back office. |

## Install

**Claude Code**

```
/plugin marketplace add nineteen-2/dtc-skills
/plugin install dtc-skills@dtc-skills
```

**Claude apps (claude.ai, desktop)**: download the skill folder as a zip, then add it in *Settings → Capabilities → Skills*.

**Other agents**: copy the skill folder where your agent loads its skills.

The scripts need Python 3.10+ and `openpyxl` (`pip install openpyxl`).

## Use

Share your file with the assistant and ask it to prepare it for a Digital Test Center import. It explains what would go wrong, asks you what it cannot decide, and gives you corrected files. Your original file is never changed, and nothing is sent to Digital Test Center.

## Your data

The skills run where your assistant runs. Do not commit customer files to this repository: only invented example files belong here.

## Contribute

Issues and pull requests are welcome. Each skill keeps its rules in its `reference/` folder, its scripts in `scripts/` and invented examples in `examples/`.

## License

[MIT](LICENSE) © (nineteen)²
