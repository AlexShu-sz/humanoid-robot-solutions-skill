# 技能备份清单 · V1.0.7（2026-11-30）

- 版本：`1.0.7`，commit `20261130`，platform `doubao`
- 本地技能包：`D:\方案自动化\豆包工作\优必选_人形机器人方案_技能包_V1.0.7_豆包.zip`
  - 大小 10,342,152 字节，SHA256 `945D97CD4867FF453BF79DEB0B5F871CE55727216DB6CF341404C5540DBF957C`
  - 内含整包：SKILL.md、CHANGELOG、references 4 份、scripts 13 个、assets 2 个
- 二进制（模板 pptx、调研表 xlsx、技能包 zip）不进仓库：GitHub 连接器只能写文本文件，二进制只随本地 zip 分发。

## 本次同步的文本文件

- `skill/VERSION`
- `skill/CHANGELOG.md`（新增 1.0.7 条目）
- `skill/SKILL.md`（第 4/5 步加入几何体检，新增「版本发布与备份」章节）
- `skill/scripts/check_fit_font.py`（新增，4785 字节）

## 全量文本校验值（SKILL.md 之外的源文件）

| 文件 | 字节 | SHA256 |
| --- | --- | --- |
| CHANGELOG.md | 4351 | 607CA754…1FA7C1 |
| SKILL.md | 14132 | 94F80077…517F18B |
| VERSION | 52 | F673673B…34C528D9 |
| references/平台执行说明.md | 12692 | FD759A73…3E34FA4E |
| references/方案制作与交付规则.md | 24940 | A6DA61A7…B95F39F |
| references/版式锁定与复跑校验.md | 7596 | 64315DD9…B4A73DA2 |
| references/需求分析与章节规划规则.md | 26936 | B375DB16…225081A75 |
| scripts/check_env.py | 3887 | 4ADB05CA…DD20C5 |
| scripts/check_fit_font.py | 4785 | BBBFFC9C…58FBEDFA7 |
| scripts/check_ppmt_layout.py | 15151 | 6CAEA846…344B23AC0 |
| scripts/contact_sheet.py | 3564 | E6003C3F…46EF6EED |
| scripts/dump_template.py | 3307 | E6AB5C23…09AB7FF3 |
| scripts/fix_pptx_fonts.py | 11469 | 9612307F…56FE133F6 |
| scripts/make_supplement_xlsx.py | 5590 | 578D8BB4…E7A89189 |
| scripts/pages_json.py | 5729 | 21FFC2E8…D89E2998 |
| scripts/refs_cache.py | 3914 | D88F3969…DD4513 |
| scripts/render_pages.py | 7498 | 03287668…23F1E5E |
| scripts/swap_pictures.py | 2363 | 17369E43…9C68DB |
| scripts/unify_table_font.py | 4224 | F9EF6A9B…4435D51 |

## 发布流程（摘 self SKILL.md）

1. 升 VERSION + 补 CHANGELOG（问题现象、改了什么、实测数据）。
2. 重打 `优必选_人形机器人方案_技能包_V<版本>_豆包.zip`，旧包保留作回滚点。
3. 推 GitHub 文本备份（VERSION / CHANGELOG / SKILL / 本次改动脚本），二进制注明只在本地。
