# Word 公式「新罗马（Times New Roman）+ 小四（12pt）」底层原理与兜底方案

## 1. 为什么直接改 Word 公式字体常常“改不动”？

Microsoft Word 的原生公式引擎（OMML）要求全局数学字体必须是带 OpenType `MATH` 表的数学字体（Windows 自带仅 `Cambria Math`）。`Times New Roman` 不是 OpenType Math 字体，因此：
- 在 Word 界面直接全选公式改成 `Times New Roman`，经常不会生效，或被 Word 自动弹回 `Cambria Math`；
- 只有把对应字符 run 设为 **普通文本**（OOXML 中的 `<m:nor/>`）并指定 `<w:rFonts w:ascii="Times New Roman" .../>` 与 `<w:sz w:val="24"/>`（12pt = 24 半磅），Word 才会真正用 **Times New Roman 小四** 渲染。

---

## 2. `eq2word.py` 的默认智能策略（`--font-mode tnr-smart`）

为了让公式**既符合高校论文「新罗马、小四」视觉要求，又不破坏数学排版间距和特殊符号**，`eq2word.py` 在修补 `.docx` 时采用分层处理：

1. **文档默认样式（`word/styles.xml`）**：
   - 将 `docDefaults`、`Normal`、`BodyText`、`FirstParagraph` 统一改为 `Times New Roman`（西文）+ `宋体`（中文），字号 `24`（小四 / 12pt），并移除会强制覆盖字体的 `*Theme` 属性。
2. **变量、数字、希腊字母、函数名（`<m:r>`）**：
   - 自动注入 `<m:nor/>` + `Times New Roman` + `12pt (24)`；
   - **完整保留数学正斜体与粗体语义**：标量变量与小写希腊字母自动 `<w:i/>`（新罗马斜体）、数字与 `\sin`/`\mathrm{d}` 保持正体、`\mathbf`/`\boldsymbol` 保持粗体/粗斜体。
3. **运算符、伸缩括号、积分/求和号与黑板粗体（`=`, `+`, `(`, `∑`, `∫`, `ℝ`, `ℒ`）**：
   - 保持原生 OMML 数学属性（不加 `<m:nor/>`），同时统一设为 `12pt (24)`。
   - 这样既不会把 `a + b` 挤成 `a+b`，也不会把 `ℝ`、`ℒ` 变成豆腐块，且大括号/分式/矩阵仍然完全可编辑！

> 如需切换其他策略：
> - `--font-mode all-normal`：对除花体/黑板粗体外的所有字符强转新罗马普通文本；
> - `--font-mode cambria`：保留 Word 原生 Cambria Math，仅统一字号为小四（12pt）。

---

## 3. 兜底工具：把整篇已有 Word 论文的公式一键设为新罗马小四（VBA 宏）

如果同学已经把大量公式贴进论文，想对整篇文档统一刷一遍字号与字体，可在 Word 中按 `Alt + F11` → `插入` → `模块`，粘贴以下宏并按 `F5` 运行：

```vba
Sub FormatAllOMMLEquations_TNR_12pt()
    Dim eq As OMath
    Application.ScreenUpdating = False
    For Each eq In ActiveDocument.OMaths
        eq.Range.Font.Name = "Times New Roman"
        eq.Range.Font.NameFarEast = "宋体"
        eq.Range.Font.Size = 12   ' 小四 = 12pt
    Next eq
    Application.ScreenUpdating = True
    MsgBox "已完成：共处理 " & ActiveDocument.OMaths.Count & " 个公式（Times New Roman, 小四 12pt）。", vbInformation
End Sub
```

---

## 4. MathType 用户：如何把预设设为「新罗马 + 小四」

如果同学使用 `--format mathtype` 并在 Word 中用 `Alt + \` 转换，可在 MathType 窗口里一次性设好默认样式：
1. **字体**：菜单栏 `Style`（样式）→ `Define`（定义）→ 将 Primary font 设为 `Times New Roman`，勾选 `Italic variables`（变量斜体）。
2. **字号**：菜单栏 `Size`（尺寸）→ `Define`（定义）→ `Full`（标准）设为 **`12 pt`**（小四），其余保持默认比例（Subscript 58%、Sub-subscript 42%、Symbol 150%）。
3. **保存预设**：`Preferences` → `Equation Preferences` → `Save to File...`，之后所有 `Alt + \` 转换的公式都会自动套用新罗马小四。
