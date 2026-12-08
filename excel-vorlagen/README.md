# Excel 模板

## Beendete_Projekte_Vorlage.xlsx

新工作表 **“Beendete Projekte”** 的样板（放在 Mitarbeiter-Teambericht 后面），统计已结束项目的最终盈亏。

- `Mitarbeiter-Teambericht`：示例摘录，新增 **Status** 列（下拉选择 laufend / beendet / abgeschlossen）。蓝色数字为示例值。
- `Beendete Projekte`：每个已结束项目一行，全部链接到 Teambericht（绿色），最后有汇总：
  Summe · davon abgeschlossen (endgültig) · davon beendet (vorläufig) · davon Überschüsse · davon Defizite。

### Status

| Status | 含义 |
|---|---|
| laufend | 项目期未结束，不放进这张表 |
| beendet | 项目期已结束，但 IST 之后仍有 PLAN 支出，最终 IST 还没填完 → 结果是暂定的 |
| abgeschlossen | 最终 IST 已手动填好，之后的 PLAN 支出都是 0 → 结果是最终的 |

### 计算

- IST-Ausgaben gesamt = Verfügb. Mittel − IST Mittel
- offene PLAN-Ausgaben = IST Mittel − PLAN Projektende
- Ergebnis = Gesamtbudget − IST-Ausgaben − offene PLAN-Ausgaben（= Teambericht 中的 PLAN Projektende）

“Hinweis” 列会自动提示矛盾，例如标为 abgeschlossen 但 PLAN 支出不为 0。
