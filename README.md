# Monthly Trauma Center Case Presentations

**English** | [简体中文](README.zh-CN.md)

Creates editable Chinese PowerPoint case presentations for the thoracic surgery trauma workflow. The repository includes a blank presentation template.

## Install

Run the command and select your agent when prompted. The skill’s workflow dependencies are listed below.

```bash
npx skills add https://github.com/Linastro/linastro-ppt-master-trama.skill --skill linastro-ppt-master-trama
```

## Use the skill

Use with ppt-master. Supply a case draft or case notes and correctly matched imaging. The workflow covers consultations, treatment milestones, and AIS/ISS documentation using the available evidence.

```text
$linastro-ppt-master-trama Prepare an editable monthly trauma case presentation using these notes and images.
```

See [SKILL.md](SKILL.md) for the full workflow.
