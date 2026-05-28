# Plan: StatCodesResponse → Excel via Excel Interop

## Context

- **Input**: [`StatCodesResponse`](../DamiaClient/Entities/StatCodes/StatCodesResponse.cs:10) — `Dictionary<string, List<StatCodesEntry>>`
- **Output**: Excel workbook (`.xlsx`) built via `Microsoft.Office.Interop.Excel`
- **Reference file**: [`Сведения о кодах и формах.xlsx`](../DamiaConverter/Сведения%20о%20кодах%20и%20формах.xlsx)
- **Target project**: `DamiaConverter` (.NET Framework 4.7.2, already references Excel Interop)

---

## Excel Layout (reverse-engineered from reference file)

Each `StatCodesEntry` produces a **block** of rows on a single sheet. Blocks are stacked vertically one after another.

### Block structure (11 columns: A–K)

| Row offset | Columns | Content |
|---|---|---|
| +0 | A:K merged | `entry.Name` (company name) |
| +1 | A:K merged | `ОКПО {entry.Okpo}` |
| +2 | A:K merged | `Дата формирования - {DateTime.Today:dd.MM.yyyy}` |
| +3 | A–K | Header: ОКПО/ТОСП \| ОГРН \| Дата регистрации \| ИНН \| ОКАТО факт \| ОКАТО рег \| ОКТМО факт \| ОКТМО рег \| ОКОГУ \| ОКФС \| ОКОПФ |
| +4 | A–K | Data: `Okpo/TospId` \| `Ogrn` \| `DateReg` \| `Inn` \| `OkatoFact` \| `OkatoReg` \| `OktmoFact` \| `OktmoReg` \| `Okogu` \| `Okfs` \| `Okopf` |
| +5 | A–G | Forms header: Индекс формы \| Наименование формы \| Периодичность \| Срок сдачи \| Отчетный период \| Комментарий \| ОКУД |
| +6…+N | A–G | One row per `StatForm` in `entry.Forms` |

**Classifier cell format**: `{code} - {name}` (e.g. `27401373000 - Московский`)  
**ОКПО/ТОСП cell**: if `TospId` is not null/empty, use `TospId`; otherwise use `Okpo`

---

## Architecture

### New file: `DamiaConverter/StatCodesExcelConverter.cs`

```
namespace DamiaConverter
{
    public static class StatCodesExcelConverter
    {
        // Main entry point
        public static void Convert(StatCodesResponse response, string outputPath);

        // Private helpers
        private static void WriteEntryBlock(Worksheet ws, StatCodesEntry entry, ref int row);
        private static void WriteMergedRow(Worksheet ws, int row, int colCount, string value, bool bold);
        private static void WriteHeaderRow(Worksheet ws, int row, string[] headers);
        private static void WriteDataRow(Worksheet ws, int row, string[] values);
        private static string FormatClassifier(ClassifierEntry c);
        private static string FormatOkpoOrTosp(StatCodesEntry entry);
    }
}
```

### Project changes

1. **`DamiaConverter/DamiaConverter.csproj`**:
   - Add `<Compile Include="StatCodesExcelConverter.cs" />`
   - Add `<ProjectReference>` to `DamiaClient/DamiaClient.csproj`

---

## Implementation Details

### `Convert` method flow

```
1. Create Excel Application (invisible)
2. Add Workbook → get Sheet1
3. currentRow = 1
4. For each key in response:
     For each StatCodesEntry in response[key]:
         WriteEntryBlock(ws, entry, ref currentRow)
5. AutoFit columns A:K
6. Save workbook to outputPath
7. Quit Excel Application
8. Release COM objects (Marshal.ReleaseComObject)
```

### `WriteEntryBlock` flow

```
row+0: MergedRow(A:K) = entry.Name, bold=true
row+1: MergedRow(A:K) = "ОКПО " + entry.Okpo, bold=false
row+2: MergedRow(A:K) = "Дата формирования - " + DateTime.Today.ToString("dd.MM.yyyy"), bold=false
row+3: HeaderRow(A:K) = ["ОКПО / Идентификационный номер ТОСП", "ОГРН / ОГРНИП", "Дата регистрации", "ИНН",
                          "ОКАТО фактический", "ОКАТО регистрации", "ОКТМО фактический", "ОКТМО регистрации",
                          "ОКОГУ", "ОКФС", "ОКОПФ"], bold=true
row+4: DataRow(A:K) = [FormatOkpoOrTosp(entry), entry.Ogrn, entry.DateReg, entry.Inn,
                        FormatClassifier(entry.OkatoFact), FormatClassifier(entry.OkatoReg),
                        FormatClassifier(entry.OktmoFact), FormatClassifier(entry.OktmoReg),
                        FormatClassifier(entry.Okogu), FormatClassifier(entry.Okfs),
                        FormatClassifier(entry.Okopf)]
row+5: HeaderRow(A:G) = ["Индекс формы", "Наименование формы", "Периодичность формы",
                          "Срок сдачи формы", "Отчетный период", "Комментарий", "ОКУД"], bold=true
row+6..N: for each form in entry.Forms:
              DataRow(A:G) = [form.Index, form.Name, form.FormPeriod, form.EndTime,
                               form.ReportedPeriod, form.Comment, form.Okud]
currentRow = row + 6 + entry.Forms.Count
```

### `FormatClassifier`

```csharp
private static string FormatClassifier(ClassifierEntry c)
{
    if (c == null) return string.Empty;
    if (string.IsNullOrEmpty(c.Name)) return c.Code ?? string.Empty;
    return $"{c.Code} - {c.Name}";
}
```

### `FormatOkpoOrTosp`

```csharp
private static string FormatOkpoOrTosp(StatCodesEntry entry)
{
    return !string.IsNullOrEmpty(entry.TospId) ? entry.TospId : entry.Okpo;
}
```

### COM cleanup pattern

```csharp
finally
{
    if (ws != null) Marshal.ReleaseComObject(ws);
    if (wb != null) { wb.Close(false); Marshal.ReleaseComObject(wb); }
    if (app != null) { app.Quit(); Marshal.ReleaseComObject(app); }
}
```

---

## Files to Create / Modify

| File | Action |
|---|---|
| [`DamiaConverter/StatCodesExcelConverter.cs`](../DamiaConverter/StatCodesExcelConverter.cs) | **Create** |
| [`DamiaConverter/DamiaConverter.csproj`](../DamiaConverter/DamiaConverter.csproj) | **Modify** — add Compile + ProjectReference |
