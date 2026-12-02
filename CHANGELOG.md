# Changelog

## 0.1.1-alpha.2 — 2026-12-02

### 中文

- 支持 DSH Web 0.2.3-alpha.3。选好文件和月份即可开始核对，默认选第一张可见的普通工作表。
- 底表版本一致时复用文件读取。工作表改名后可重新选择，实时监听中断时继续检查文件版本。
- 这是预览版。GitHub 标签提供单独安装入口。

### English

- Support DSH Web 0.2.3-alpha.3. Start checking after selecting the files and month. The first visible supported worksheet is the default.
- Reuse workbook reads while the source version stays current. Re-select renamed worksheets, and keep checking source versions if live change notices are interrupted.
- This preview is available from its GitHub tag.

## 0.1.0

### 中文

- 在 DSH 工作区核对 PPTX 汇报和 XLSX 底表，查看数字所在页、单元格和计算依据。
- 本地保存人工确认的关系，在次期按标题、指标、期间和单位重新定位。
- 标记待确认、数值差异、公式待核实、未覆盖对象和已过期结果。

### English

- Reconcile PowerPoint and Excel figures in a DSH workspace with slide, cell and calculation evidence.
- Keep confirmed links locally and relocate them using their labels, reporting period and units.
- Flag unconfirmed links, discrepancies, unresolved formulas, omitted objects and stale results.
