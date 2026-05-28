using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using DamiaClient.Entities.StatCodes;
using Microsoft.Office.Interop.Excel;

namespace DamiaConverter
{
    /// <summary>
    /// Конвертирует <see cref="StatCodesResponse"/> в файл Excel
    /// с помощью Microsoft.Office.Interop.Excel.
    /// </summary>
    public static class StatCodesExcelConverter
    {
        // Количество колонок в блоке кодов (A–K)
        private const int CodesColumnCount = 11;

        // Количество колонок в блоке форм (A–G)
        private const int FormsColumnCount = 7;

        private static readonly string[] CodesHeaders = new[]
        {
            "ОКПО / Идентификационный номер ТОСП",
            "ОГРН / ОГРНИП",
            "Дата регистрации",
            "ИНН",
            "ОКАТО фактический",
            "ОКАТО регистрации",
            "ОКТМО фактический",
            "ОКТМО регистрации",
            "ОКОГУ",
            "ОКФС",
            "ОКОПФ"
        };

        private static readonly string[] FormsHeaders = new[]
        {
            "Индекс формы",
            "Наименование формы",
            "Периодичность формы",
            "Срок сдачи формы",
            "Отчетный период",
            "Комментарий",
            "ОКУД"
        };

        /// <summary>
        /// Создаёт файл Excel из <paramref name="response"/> и сохраняет его по пути <paramref name="outputPath"/>.
        /// </summary>
        /// <param name="response">Ответ сервиса статкодов Росстата.</param>
        /// <param name="outputPath">Полный путь к создаваемому файлу .xlsx.</param>
        public static void Convert(StatCodesResponse response, string outputPath)
        {
            if (response == null) throw new ArgumentNullException(nameof(response));
            if (string.IsNullOrWhiteSpace(outputPath)) throw new ArgumentException("outputPath must not be empty.", nameof(outputPath));

            Application app = null;
            Workbook wb = null;
            Worksheet ws = null;

            try
            {
                app = new Application { Visible = false, DisplayAlerts = false };
                wb = app.Workbooks.Add();
                ws = (Worksheet)wb.Sheets[1];
                ws.Name = "Sheet1";

                int currentRow = 1;

                foreach (KeyValuePair<string, List<StatCodesEntry>> pair in response)
                {
                    foreach (StatCodesEntry entry in pair.Value)
                    {
                        WriteEntryBlock(ws, entry, ref currentRow);
                    }
                }

                // Автоподбор ширины колонок A–K
                Range usedRange = ws.Range[ws.Cells[1, 1], ws.Cells[currentRow - 1, CodesColumnCount]];
                usedRange.Columns.AutoFit();

                wb.SaveAs(
                    outputPath,
                    XlFileFormat.xlOpenXMLWorkbook,
                    Type.Missing, Type.Missing, false, false,
                    XlSaveAsAccessMode.xlNoChange,
                    Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            }
            finally
            {
                if (ws != null) Marshal.ReleaseComObject(ws);
                if (wb != null)
                {
                    wb.Close(false);
                    Marshal.ReleaseComObject(wb);
                }
                if (app != null)
                {
                    app.Quit();
                    Marshal.ReleaseComObject(app);
                }
            }
        }

        // ─── Блок одной записи ───────────────────────────────────────────────

        private static void WriteEntryBlock(Worksheet ws, StatCodesEntry entry, ref int row)
        {
            string today = DateTime.Today.ToString("dd.MM.yyyy");

            // Строка 1: название организации (merged A:K, жирный)
            WriteMergedRow(ws, row++, CodesColumnCount, entry.Name ?? string.Empty, bold: true);

            // Строка 2: ОКПО (merged A:K)
            WriteMergedRow(ws, row++, CodesColumnCount, "ОКПО " + (entry.Okpo ?? string.Empty), bold: false);

            // Строка 3: дата формирования (merged A:K)
            WriteMergedRow(ws, row++, CodesColumnCount, "Дата формирования - " + today, bold: false);

            // Строка 4: заголовки кодов (A:K, жирный)
            WriteRow(ws, row++, CodesHeaders, bold: true);

            // Строка 5: значения кодов (A:K)
            string[] codesData = new[]
            {
                FormatOkpoOrTosp(entry),
                entry.Ogrn ?? string.Empty,
                entry.DateReg ?? string.Empty,
                entry.Inn ?? string.Empty,
                FormatClassifier(entry.OkatoFact),
                FormatClassifier(entry.OkatoReg),
                FormatClassifier(entry.OktmoFact),
                FormatClassifier(entry.OktmoReg),
                FormatClassifier(entry.Okogu),
                FormatClassifier(entry.Okfs),
                FormatClassifier(entry.Okopf)
            };
            WriteRow(ws, row++, codesData, bold: false);

            // Строка 6: заголовки форм (A:G, жирный)
            WriteRow(ws, row++, FormsHeaders, bold: true);

            // Строки 7+: данные форм (A:G)
            if (entry.Forms != null)
            {
                foreach (StatForm form in entry.Forms)
                {
                    string[] formData = new[]
                    {
                        form.Index ?? string.Empty,
                        form.Name ?? string.Empty,
                        form.FormPeriod ?? string.Empty,
                        form.EndTime ?? string.Empty,
                        form.ReportedPeriod ?? string.Empty,
                        form.Comment ?? string.Empty,
                        form.Okud ?? string.Empty
                    };
                    WriteRow(ws, row++, formData, bold: false);
                }
            }
        }

        // ─── Вспомогательные методы ──────────────────────────────────────────

        /// <summary>
        /// Записывает строку с объединёнными ячейками от колонки 1 до <paramref name="colCount"/>.
        /// </summary>
        private static void WriteMergedRow(Worksheet ws, int row, int colCount, string value, bool bold)
        {
            Range startCell = (Range)ws.Cells[row, 1];
            Range endCell = (Range)ws.Cells[row, colCount];
            Range mergeRange = ws.Range[startCell, endCell];

            mergeRange.Merge();
            mergeRange.Value2 = value;
            mergeRange.Font.Bold = bold;
            mergeRange.WrapText = false;

            Marshal.ReleaseComObject(startCell);
            Marshal.ReleaseComObject(endCell);
            Marshal.ReleaseComObject(mergeRange);
        }

        /// <summary>
        /// Записывает строку значений начиная с колонки 1.
        /// </summary>
        private static void WriteRow(Worksheet ws, int row, string[] values, bool bold)
        {
            for (int col = 0; col < values.Length; col++)
            {
                Range cell = (Range)ws.Cells[row, col + 1];
                cell.Value2 = values[col];
                cell.Font.Bold = bold;
                cell.WrapText = true;
                Marshal.ReleaseComObject(cell);
            }
        }

        /// <summary>
        /// Форматирует запись классификатора как «{code} - {name}».
        /// </summary>
        private static string FormatClassifier(ClassifierEntry c)
        {
            if (c == null) return string.Empty;
            if (string.IsNullOrEmpty(c.Name)) return c.Code ?? string.Empty;
            return c.Code + " - " + c.Name;
        }

        /// <summary>
        /// Возвращает идентификатор ТОСП, если он задан; иначе — ОКПО.
        /// </summary>
        private static string FormatOkpoOrTosp(StatCodesEntry entry)
        {
            return !string.IsNullOrEmpty(entry.TospId) ? entry.TospId : (entry.Okpo ?? string.Empty);
        }
    }
}
