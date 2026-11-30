# 备份清单 · 技能源码 V1.0.5（2026-11-30）

本目录保存技能源码快照与校验信息。

## 快照文件
```
skill-src-V1.0.5-20261130.tar.xz
```

- 说明：仅含文本源码（SKILL.md、VERSION、CHANGELOG.md、references/、scripts/），不含 assets/ 二进制模板。
- 用途：任何机器上解包即可恢复源码：`tar -xJf skill-src-V1.0.5-20261130.tar.xz`

## SHA256
```
ad0eae12463d0f02c260f5cfd5652351bf0b85722ab78ff5a9fb5518f1757c59  skill-src-V1.0.5-20261130.tar.xz
```

## 文件清单
```
  -rw-rw-rw- user/user     10545 2026-11-30 19:11 SKILL.md
  -rw-rw-rw- user/user        52 2026-11-30 19:11 VERSION
  -rw-rw-rw- user/user      1664 2026-11-30 19:11 CHANGELOG.md
  -rw-rw-rw- user/user     26936 2026-11-30 19:11 references/需求分析与章节规划规则.md
  -rw-rw-rw- user/user      7596 2026-11-30 19:11 references/版式锁定与复跑校验.md
  -rw-rw-rw- user/user     12692 2026-11-30 19:11 references/平台执行说明.md
  -rw-rw-rw- user/user     24940 2026-11-30 19:11 references/方案制作与交付规则.md
  -rw-rw-rw- user/user      3887 2026-11-30 19:11 scripts/check_env.py
  -rw-rw-rw- user/user      6027 2026-11-30 19:11 scripts/render_pages.py
  -rw-rw-rw- user/user     11469 2026-11-30 19:11 scripts/fix_pptx_fonts.py
  -rw-rw-rw- user/user      3307 2026-11-30 19:11 scripts/dump_template.py
  -rw-rw-rw- user/user     15151 2026-11-30 19:11 scripts/check_ppmt_layout.py
  -rw-rw-rw- user/user      5590 2026-11-30 19:11 scripts/make_supplement_xlsx.py
```

## 二进制资产
- `templates/人形机器人方案_PPT模板_V1.0.0.pptx`（10276745 字节）：与仓库内现有文件一致，未变更。
- `assets/项目现场调研_Excel模板_V1.0.2.xlsx`（9334 字节）：GitHub Contents API 不支持二进制上传，暂存于技能包 zip 与本机备份，待具备写权限的 git 通道后补推。
