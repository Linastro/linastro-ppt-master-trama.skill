# 创伤中心月度病例汇报

[English](README.md) | **简体中文**

按胸外科模板制作可编辑的中文创伤中心病例汇报 PPT，仓库附空白模板。

## 安装

运行命令后，按提示选择要安装到的智能体。技能所需的配套工具见下方说明。

```bash
npx skills add https://github.com/Linastro/linastro-ppt-master-trama.skill --skill linastro-ppt-master-trama
```

## 使用技能

配合 ppt-master 使用。提供已贴图的病例稿，或提供病例记录与能明确匹配的影像。按已有证据组织会诊、诊疗经过和 AIS/ISS 评分。

```text
$linastro-ppt-master-trama 根据这份病例记录和影像，制作本月创伤中心病例汇报。
```

完整流程见 [SKILL.md](SKILL.md)。
