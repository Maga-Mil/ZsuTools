using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Windows.Forms;
using System.Xml.Linq;
using Xceed.Words.NET;
using ZsuTools.Tables;
using ZsuTools.UI;
using Application = Microsoft.Office.Interop.Excel.Application;
using Workbook = Microsoft.Office.Interop.Excel.Workbook;
using Worksheet = Microsoft.Office.Interop.Excel.Worksheet;
using XDoc = Xceed.Document.NET;
using XDraw = Xceed.Drawing;

namespace ZsuTools.Workflows
{
    /// <summary>
    /// Процеси створення грошових рапортів на основі ЄЖООС файлу.
    /// </summary>
    public class MoneyReportWorkflow
    {
        public MoneyReportWorkflow(Application excelApp)
        {
            this.excelApp = excelApp;
        }

        /// <summary>
        /// Генерує рапорт на премію у Word документі (DocX) на основі таблиці ООС у ЄЖООС книзі.
        /// </summary>
        public void CreatePremReport(Workbook workbook)
        {
            if (!TryGetEjoosSheets(workbook, PremCaption, out var sheets))
            {
                return;
            }

            var oosTable = new OOSTable(sheets.Oos);

            if (!UserDialogs.TryChooseFolder("Оберіть папку для збереження рапорту на премію",
                    out var selectedFolder))
            {
                return;
            }

            var reportPath = Path.Combine(selectedFolder, "рапорт_на_премію.docx");
            WritePremDocument(oosTable, reportPath);

            Process.Start(new ProcessStartInfo(reportPath) { UseShellExecute = true });
        }

        /// <summary>
        /// Генерує у новому документі Word таблиці рапорту на додаткову винагороду (100k / 30k / 10k)
        /// на основі аркушів «ШПО» і «Табель» ЄЖООС книги.
        /// </summary>
        public void CreateAddRewardReport(Workbook workbook)
        {
            try
            {
                if (!TryGetEjoosSheets(workbook, AddRewardCaption, out var sheets))
                {
                    return;
                }

                var positions = PositionsTable.ReadPositionsTable(sheets.Positions);

                if (!TryReadTabel(sheets.Tabel, out var tabelTable))
                {
                    return;
                }

                var tabelPositions = MatchPositions(tabelTable, positions);
                var reportDate = ReadReportDate(sheets.Tabel);

                if (!UserDialogs.TryChooseFolder("Оберіть папку для збереження рапорту на ГЗ",
                        out var selectedFolder))
                {
                    return;
                }

                var reportPath = Path.Combine(selectedFolder, "рапорт_на_ГЗ.docx");
                WriteAddRewardDocument(tabelPositions, reportDate, reportPath);

                Process.Start(new ProcessStartInfo(reportPath) { UseShellExecute = true });
            }
            finally
            {
                excelApp.StatusBar = false;
            }
        }

        private const string PremCaption = "Рапорт на премію";
        private const string AddRewardCaption = "Рапорт на ГЗ";

        // Розрив рядка всередині абзацу комірки (DocX перетворює "\n" на <w:br/>)
        private const string LineBreak = "\n";
        private static readonly string[] UpdateStates = { "-", "\\", "|", "/" };

        private readonly Application excelApp;
        private int updateStateIndex;

        /// <summary>
        /// Спільна для всіх рапортів перевірка: книга відкрита і є ЄЖООС, тобто містить аркуші
        /// «1. ШПО», «2. ООС» і «6. Табель». Якщо ні — показує повідомлення і повертає false.
        /// </summary>
        private static bool TryGetEjoosSheets(Workbook workbook, string caption, out EjoosSheets sheets)
        {
            sheets = new EjoosSheets();
            if (workbook != null)
            {
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (PositionsTable.IsPositionsTable(ws))
                        sheets.Positions = ws;
                    else if (OOSTable.IsOOSTable(ws))
                        sheets.Oos = ws;
                    else if (Tabel.IsTabel(ws))
                        sheets.Tabel = ws;
                }
            }

            if (sheets.Positions != null && sheets.Oos != null && sheets.Tabel != null)
            {
                return true;
            }

            UserDialogs.ShowMessage(
                "Завантажте таблицю ЄЖООС, для якої треба створити рапорт " +
                $"(з аркушами «{PositionsTable.SheetName}», «{OOSTable.SheetName}», «{Tabel.SheetName}»). " +
                "Наразі створення рапорта неможливе.",
                caption, MessageBoxIcon.Error);
            return false;
        }

        /// <summary>
        /// Аркуші ЄЖООС книги.
        /// </summary>
        private class EjoosSheets
        {
            public Worksheet Positions { get; set; }
            public Worksheet Oos { get; set; }
            public Worksheet Tabel { get; set; }
        }

        /// <summary>
        /// Робить автонумерацію в збереженому .docx «лише номер»: «1» замість «1.», без табуляції після номера,
        /// без відступів, по центру. Word і далі сам перенумеровує рядки при ручній правці таблиці.
        /// DocX (Xceed) 5.2 не має API для формату нумерації (шаблон «%1.» вшитий у бібліотеку), тому правимо
        /// word/numbering.xml напряму. Змінюється перший рівень усіх списків документа — у наших рапортах
        /// списки є лише в колонці «№ п/п».
        /// Використовується System.IO.Packaging, а не OpenXml SDK: SDK відмовляється відкривати файли Xceed
        /// через content type «websettings+xml» у нижньому регістрі (Word такі файли відкриває нормально).
        /// </summary>
        private static void UseNumberOnlyListFormat(string docxPath)
        {
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

            using (var package = Package.Open(docxPath, FileMode.Open, FileAccess.ReadWrite))
            {
                var numberingPart = package.GetParts().FirstOrDefault(part =>
                    part.ContentType.EndsWith("numbering+xml", StringComparison.OrdinalIgnoreCase));
                if (numberingPart == null)
                {
                    return;
                }

                XDocument numbering;
                using (var stream = numberingPart.GetStream(FileMode.Open, FileAccess.Read))
                {
                    numbering = XDocument.Load(stream);
                }

                var firstLevels = numbering.Root.Elements(w + "abstractNum").Elements(w + "lvl")
                    .Where(level => (string)level.Attribute(w + "ilvl") == "0");

                foreach (var level in firstLevels)
                {
                    var levelText = level.Element(w + "lvlText");
                    if (levelText == null)
                    {
                        continue;
                    }

                    // «1» замість «1.»; w:suff за схемою стоїть безпосередньо перед w:lvlText
                    levelText.SetAttributeValue(w + "val", "%1");
                    level.Elements(w + "suff").Remove();
                    levelText.AddBeforeSelf(new XElement(w + "suff", new XAttribute(w + "val", "nothing")));

                    level.Element(w + "lvlJc")?.SetAttributeValue(w + "val", "center");

                    var indentation = level.Element(w + "pPr")?.Element(w + "ind");
                    indentation?.SetAttributeValue(w + "left", "0");
                    indentation?.SetAttributeValue(w + "hanging", "0");
                }

                using (var stream = numberingPart.GetStream(FileMode.Create, FileAccess.Write))
                {
                    numbering.Save(stream);
                }
            }
        }

        #region Рапорт на премію

        private static void WritePremDocument(OOSTable oosTable, string reportPath)
        {
            using (var document = DocX.Create(reportPath))
            {
                var defaultFont = new XDoc.Font("Times New Roman");
                document.SetDefaultFont(defaultFont, 14);
                document.InsertParagraph("рапорт на премію");

                //Create table
                var table = document.AddTable(oosTable.Items.Count + 1, 7);

                // Create autonumbered list for first column
                var numList = document.AddList(null, 0, XDoc.ListItemType.Numbered, 1);
                for (var i = 0; i < oosTable.Items.Count; i++)
                {
                    document.AddListItem(numList, "");
                }

                //Add header
                table.Rows[0].Cells[0].Paragraphs[0].Append("№ п/п").FontSize(10);
                table.Rows[0].Cells[1].Paragraphs[0].Append("Військове звання").FontSize(10);
                table.Rows[0].Cells[2].Paragraphs[0].Append("Прізвище, ім’я,\nпо батькові").FontSize(10);
                table.Rows[0].Cells[3].Paragraphs[0].Append("Індекс посади").FontSize(10);
                table.Rows[0].Cells[4].Paragraphs[0].Append("РНОКПП").FontSize(10);
                table.Rows[0].Cells[5].Paragraphs[0].Append("Розмір премії").FontSize(10);
                table.Rows[0].Cells[6].Paragraphs[0].Append("Стягнення\n(ким, коли і за що накладено)")
                    .FontSize(10);

                //Add data
                for (var i = 0; i < oosTable.Items.Count; i++)
                {
                    var item = oosTable.Items[i];
                    var numberCell = table.Rows[i + 1].Cells[0];
                    numberCell.RemoveParagraphAt(0);
                    var listItem = numList.Items[i];
                    listItem.FontSize(10);
                    listItem.Append("").FontSize(10);
                    listItem.Alignment = XDoc.Alignment.center;
                    numberCell.InsertParagraph(listItem);
                    table.Rows[i + 1].Cells[1].Paragraphs[0].Append(item.Rank.RankName).FontSize(10);
                    table.Rows[i + 1].Cells[2].Paragraphs[0].Append(item.Person.ToString()).FontSize(10);
                    table.Rows[i + 1].Cells[3].Paragraphs[0].Append(item.Position.First().ToString() ?? "")
                        .FontSize(10);
                    table.Rows[i + 1].Cells[4].Paragraphs[0].Append(item.RNOKPP).FontSize(10);
                    table.Rows[i + 1].Cells[5].Paragraphs[0].Append("100%").FontSize(10);
                    table.Rows[i + 1].Cells[6].Paragraphs[0].Append("Відсутнє").FontSize(10);
                }

                // Ширина колонок за вмістом, як у рапорті на ГЗ (інакше колонки ділять сторінку порівну)
                table.AutoFit = XDoc.AutoFit.Contents;
                document.InsertTable(table);

                //Save document
                document.Save();
            }

            UseNumberOnlyListFormat(reportPath);
        }

        #endregion

        #region Рапорт на додаткову винагороду (100/30)

        private static bool TryReadTabel(Worksheet tabelWorksheet, out List<TabelEntry> tabelTable)
        {
            tabelTable = Tabel.ReadTabel(tabelWorksheet);
            if (tabelTable == null || tabelTable.Count == 0)
            {
                UserDialogs.ShowMessage("Нема данних в таблиці Табель. Створення рапорта на ГЗ неможливе.",
                    AddRewardCaption, MessageBoxIcon.Information);
                return false;
            }

            return true;
        }

        /// <summary>
        /// Зіставляє записи Табеля з посадами ШПО за ПІБ. Особи без посади попадають у рапорт, але з попередженням.
        /// </summary>
        private static List<TabelPositionPair> MatchPositions(List<TabelEntry> tabelTable,
            List<PositionsTable.Item> positions)
        {
            var tabelPositions = new List<TabelPositionPair>();
            foreach (var entry in tabelTable)
            {
                var position = positions.FirstOrDefault(p => string.Equals((p.PersonName ?? "").Trim(),
                    (entry.FullName ?? "").Trim(), StringComparison.OrdinalIgnoreCase));
                if (position == null)
                {
                    UserDialogs.ShowMessage(
                        $"Не знайдена посада {entry.FullName} в таблиці ШПО. Перевірте правильність написання ПІБ та наявність цієї особи в ШПО. " +
                        $"Вона буде включена в рапорт, але її посада не буде вказана. {entry.FullName}",
                        AddRewardCaption, MessageBoxIcon.Warning);
                }

                tabelPositions.Add(new TabelPositionPair { Tabel = entry, Position = position });
            }

            return tabelPositions;
        }

        /// <summary>
        /// Дата рапорту з клітинки A3 аркуша Табель; якщо не розпізнано — поточна дата.
        /// </summary>
        private static DateTime ReadReportDate(Worksheet tabelWorksheet)
        {
            var reportDateRaw = tabelWorksheet.Cells[3, 1].Value;
            if (reportDateRaw is DateTime dt)
            {
                return dt;
            }

            if (reportDateRaw is double d)
            {
                return DateTime.FromOADate(d);
            }

            if (DateTime.TryParse(reportDateRaw?.ToString(), out DateTime result))
            {
                return result;
            }

            UserDialogs.ShowMessage(
                "Не вдалося розпізнати дату в таблиці Табель (клітинка A3). Очікується дата в числовому форматі день.місяць.рік. Наразі буде використана поточна дата.",
                AddRewardCaption, MessageBoxIcon.Information);
            return DateTime.Now;
        }

        private void WriteAddRewardDocument(IReadOnlyList<TabelPositionPair> tabelPositions, DateTime reportDate,
            string reportPath)
        {
            using (var document = DocX.Create(reportPath))
            {
                document.SetDefaultFont(new XDoc.Font("Times New Roman"), 14);

                WriteStateSection(document, "100k", tabelPositions, reportDate, "++");
                WriteStateSection(document, "30k", tabelPositions, reportDate, "+");
                WriteStateSection(document, "10k", tabelPositions, reportDate, "-");

                document.Save();
            }

            UseNumberOnlyListFormat(reportPath);
        }

        /// <summary>
        /// Розділ рапорту для одного стану Табеля: заголовок, таблиця осіб (з підзаголовками підрозділів)
        /// і, за потреби, перелік попереджень після таблиці.
        /// </summary>
        private void WriteStateSection(DocX document, string title, IReadOnlyList<TabelPositionPair> tabelPositions,
            DateTime reportDate, string stateString)
        {
            var warnings = new List<string>();

            document.InsertParagraph(title);

            var table = document.AddTable(1, 7);
            table.Design = XDoc.TableDesign.TableGrid;

            // headers
            var headers = new[]
            {
                "№ п/п", "Посада", "Звання", "ПІБ", "Початок виконання завдання", "Завершення періоду виконання",
                "Примітки"
            };
            for (var i = 0; i < headers.Length; i++)
            {
                SetCellText(table.Rows[0].Cells[i], headers[i]);
            }

            // Автонумерація першої колонки (лише для рядків осіб, без підзаголовків), починається з 1 у кожній таблиці
            var numList = document.AddList(null, 0, XDoc.ListItemType.Numbered, 1);

            // fill rows: for each SubUnit group, write a merged SubUnit row, then all data rows in that group
            var lastCommonSubUnit = "";

            foreach (var tabelPosition in tabelPositions)
            {
                if (tabelPosition.Tabel.States.All(s => s.State != stateString))
                    continue;

                // Make subunit subheader
                if (tabelPosition.Position?.SubUnit != null && lastCommonSubUnit != tabelPosition.Position.SubUnit)
                {
                    lastCommonSubUnit = tabelPosition.Position.SubUnit;
                    AddSubUnitRow(table, lastCommonSubUnit);
                }

                //Some validations
                XDraw.Color? color = null;
                if (tabelPosition.Position == null)
                {
                    warnings.Add($"Для {tabelPosition.Tabel.FullName} не знайдена відповідна посада в ШПО.");
                    color = XDraw.Color.Red;
                }
                else if (tabelPosition.Tabel.ContainsEmptyRanges)
                {
                    warnings.Add($"Для {tabelPosition.Tabel.FullName} в Табелі існують незаповнені значення.");
                    color = XDraw.Color.Orange;
                }

                //Add row for entry
                var entryRow = table.InsertRow();

                document.AddListItem(numList, "");
                var listItem = numList.Items.Last();
                listItem.FontSize(10);
                listItem.Append("").FontSize(10);
                listItem.Alignment = XDoc.Alignment.center;
                var numberCell = entryRow.Cells[0];
                numberCell.RemoveParagraphAt(0);
                numberCell.InsertParagraph(listItem);

                SetCellText(entryRow.Cells[1], tabelPosition.Position?.Name ?? "Посада не знайдена", color);
                SetCellText(entryRow.Cells[2], tabelPosition.Tabel.Rank, color);
                SetCellText(entryRow.Cells[3], tabelPosition.Tabel.FullName, color);
                var sequences = tabelPosition.Tabel.States.Where(s => s.State == stateString).ToArray();
                SetCellText(entryRow.Cells[4],
                    string.Join(LineBreak, sequences.Select(s => GetDateTimeString(s.StartDay, reportDate))), color);
                SetCellText(entryRow.Cells[5],
                    string.Join(LineBreak, sequences.Select(s => GetDateTimeString(s.EndDay, reportDate))), color);

                // fill cell 7 with various additional state types in chronological order: вдр, лік, від, ...
                var notes = new List<string>();
                foreach (var state in tabelPosition.Tabel.States)
                {
                    if (state.State != "-" && state.State != "+" && state.State != "++" &&
                        !string.IsNullOrEmpty(state.State))
                    {
                        string label;
                        if (state.State == "вдр")
                            label = "Відрядження";
                        else if (state.State == "лік")
                            label = "Лікування";
                        else if (state.State == "від")
                            label = "Відпустка";
                        else if (state.State == "ВП")
                            label = "Відпустка по пораненню";
                        else if (state.State == "влк")
                            label = "ВЛК";
                        else
                            label = state.State;

                        notes.Add(
                            $"{label} {GetDateTimeString(state.StartDay, reportDate)}-{GetDateTimeString(state.EndDay, reportDate)}");
                    }
                }

                if (notes.Any())
                {
                    SetCellText(entryRow.Cells[6], string.Join(LineBreak, notes), color);
                }

                UpdateStatus("Створення рапорта на ГЗ...");
            }

            table.AutoFit = XDoc.AutoFit.Contents;
            document.InsertTable(table);

            //Add warnings after the table
            if (warnings.Any())
            {
                document.InsertParagraph("Попередження:\n" + string.Join("\n", warnings));
            }
        }

        /// <summary>
        /// Додає рядок-підзаголовок підрозділу: усі 7 комірок об'єднані, текст по центру.
        /// </summary>
        private static void AddSubUnitRow(XDoc.Table table, string subUnit)
        {
            var row = table.InsertRow();
            row.MergeCells(0, row.Cells.Count - 1);

            var cell = row.Cells[0];
            // Після об'єднання в комірці лишаються порожні абзаци з об'єднаних комірок — прибираємо зайві
            while (cell.Paragraphs.Count > 1)
            {
                cell.RemoveParagraphAt(cell.Paragraphs.Count - 1);
            }

            SetCellText(cell, subUnit);
            cell.Paragraphs[0].Alignment = XDoc.Alignment.center;
            cell.VerticalAlignment = XDoc.VerticalAlignment.Center;
        }

        private static void SetCellText(XDoc.Cell cell, string text, XDraw.Color? color = null)
        {
            var paragraph = cell.Paragraphs[0].Append(text ?? string.Empty).FontSize(10);
            if (color.HasValue)
            {
                paragraph.Color(color.Value);
            }
        }

        private static string GetDateTimeString(int dayNumber, DateTime reportDate)
        {
            if (dayNumber < 1 || dayNumber > DateTime.DaysInMonth(reportDate.Year, reportDate.Month))
                throw new ArgumentOutOfRangeException(nameof(dayNumber));

            var date = new DateTime(reportDate.Year, reportDate.Month, dayNumber);
            return date.ToString("dd.MM.yyyy");
        }

        private void UpdateStatus(string operationName)
        {
            excelApp.StatusBar = $"{operationName} {UpdateStates[updateStateIndex++ % UpdateStates.Length]}";
        }

        private class TabelPositionPair
        {
            public TabelEntry Tabel { get; set; }
            public PositionsTable.Item Position { get; set; }
        }

        #endregion
    }
}