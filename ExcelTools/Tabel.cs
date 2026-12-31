using System;
using System.Collections.Generic;
using System.Drawing;
using Microsoft.Office.Interop.Excel;

namespace ZsuTools
{
    /// <summary>
    /// "Табель" table
    /// </summary>
    public class Tabel
    {
        /// <summary>
        /// Назва аркуша Табеля у ЄЖООС книзі.
        /// </summary>
        public const string SheetName = "6. Табель";

        /// <summary>
        /// Статус виконання бойових завдань на позиції.
        /// </summary>
        public const string CombatState = "++";

        /// <summary>
        /// Колір шрифту всіх статусів, крім <see cref="CombatState"/>.
        /// </summary>
        public static readonly Color DefaultStateColor = Color.Black;

        public static bool IsTabel(Worksheet ws)
        {
            return ws.Name == SheetName;
        }

        // Allowed state codes (trimmed, case-sensitive using Ordinal comparison)
        // private static readonly HashSet<string> AllowedStates = new HashSet<string>(StringComparer.Ordinal)
        // {
        // 	"+",
        // 	"-",
        // 	"++",
        // 	"вдр",
        // 	"від",
        // 	"лік",
        // 	"СЗЧ",
        // 	""
        // };
        public static List<TabelEntry> ReadTabel(Worksheet ws)
        {
            if (ws == null) return null;

            var result = new List<TabelEntry>();

            var endCol = FirstDayColumn + GetDaysCount(ws) - 1;

            foreach (var person in GetPersonRows(ws))
            {
                var row = person.Key;
                var entry = new TabelEntry
                {
                    Rank = ws.Cells[row, 1].Value2.ToString(),
                    FullName = person.Value
                };

                // Parse states from columns C..endCol
                var (states, isEmptyRanges) = ParseStates(ws, row, FirstDayColumn, endCol);
                entry.States = states;
                entry.ContainsEmptyRanges = isEmptyRanges;

                result.Add(entry);
            }

            return result;
        }

        /// <summary>
        /// Дата Табеля з клітинки A3. Null, якщо дату не розпізнано.
        /// </summary>
        public static DateTime? ReadDate(Worksheet ws)
        {
            object rawDate = ws.Cells[3, 1].Value;
            if (rawDate is DateTime dt) return dt;
            if (rawDate is double d) return DateTime.FromOADate(d);
            return DateTime.TryParse(rawDate?.ToString(), out DateTime result) ? result : (DateTime?)null;
        }

        /// <summary>
        /// Рядки військовослужбовців: ключ — номер рядка, значення — ПІБ.
        /// Об'єднані рядки (заголовки підрозділів) і рядки без звання пропускаються.
        /// </summary>
        public static List<KeyValuePair<int, string>> GetPersonRows(Worksheet ws)
        {
            var result = new List<KeyValuePair<int, string>>();

            // Find the last row (by PIB column)
            Range lastRowRange = ExcelUtils.GetLastSingleNonEmptyCell(ws, 2);
            if (lastRowRange == null) return result;
            var endRow = lastRowRange.Row;

            for (int row = FirstPersonRow; row <= endRow; row++)
            {
                Range cellA = ws.Cells[row, 1];
                if (cellA.MergeCells is bool m && m) continue;
                if (cellA.Value2 == null) continue;

                string fullName = ws.Cells[row, 2].Value2?.ToString() ?? "";
                result.Add(new KeyValuePair<int, string>(row, fullName));
            }

            return result;
        }

        /// <summary>
        /// Кількість колонок з днями місяця (за рядком з номерами днів).
        /// </summary>
        public static int GetDaysCount(Worksheet ws)
        {
            // Find the last rightmost day number cell
            const String firstDayNumberCell = "C4";
            Range lastColRange = ws.Range[firstDayNumberCell].End[XlDirection.xlToRight];
            return lastColRange.Column - FirstDayColumn + 1;
        }

        /// <summary>
        /// Читає статус (текст і колір шрифту) за вказаний день місяця.
        /// </summary>
        public static CellState ReadState(Worksheet ws, int row, int day)
        {
            Range cell = ws.Cells[row, FirstDayColumn + day - 1];
            return new CellState(cell.Value2?.ToString(), Utils.GetCellFontColor(cell));
        }

        /// <summary>
        /// Записує статус (текст і колір шрифту) за вказаний день місяця. Решта форматування не змінюється.
        /// Зокрема зберігається перекреслення: це внутрішня логіка Табеля, його не можна ні скидати, ні копіювати зі Стройової.
        /// </summary>
        public static void WriteState(Worksheet ws, int row, int day, CellState state)
        {
            Range cell = ws.Cells[row, FirstDayColumn + day - 1];
            // Апостроф — ознака тексту, щоб Excel не сприйняв «+» чи «++» як формулу
            cell.Value2 = "'" + state.Text;
            cell.Font.Color = ColorTranslator.ToOle(state.Color);
        }

        /// <summary>
        /// Статус військовослужбовця за один день: текст і колір шрифту.
        /// </summary>
        public sealed class CellState
        {
            public CellState(string text, Color color)
            {
                Text = (text ?? string.Empty).Trim();
                Color = color;
            }

            public string Text { get; }
            public Color Color { get; }
            public Utils.ColorGroup ColorGroup => Utils.GetColorGroup(Color);

            /// <summary>
            /// Інваріанта Табеля: недефолтний колір шрифту може мати лише статус <see cref="CombatState"/>.
            /// </summary>
            public bool IsColorAllowed => Text == CombatState || ColorGroup == Utils.GetColorGroup(DefaultStateColor);

            public bool IsSame(CellState other)
            {
                return string.Equals(Text, other.Text, StringComparison.Ordinal) && HasSameColor(other);
            }

            /// <summary>
            /// Порівнюються групи кольорів: різні відтінки синього — це той самий колір.
            /// </summary>
            public bool HasSameColor(CellState other) => ColorGroup == other.ColorGroup;
        }

        private const int FirstPersonRow = 5;
        private const int FirstDayColumn = 3;

        /// <summary>
        /// Parse consecutive state codes from a worksheet row between startCol and endCol (inclusive).
        /// Column C corresponds to day 1.
        /// </summary>
        private static (List<TabelEntry.StateRange>, bool) ParseStates(Worksheet ws, int row, int startCol, int endCol)
        {
            var list = new List<TabelEntry.StateRange>();
            if (endCol < startCol) return (list, false);

            bool containsEmpty = false;
            string currentState = null;
            int currentStart = 0;
            int statesCount = endCol - startCol + 1;
            //var allowed = AllowedStates;
            for (int col = startCol; col <= endCol; col++)
            {
                int day = col - startCol + 1;
                string s = ws.Cells[row, col].Value2?.ToString() ?? "";
                s = s.Trim();
                // if (!allowed.Contains(s))
                // {
                // 	throw new InvalidOperationException($"Invalid state '{s}' at row {row}, column {col} of Tabel");
                // }
                if (s == "")
                    containsEmpty = true;

                if (currentState == null)
                {
                    currentState = s;
                    currentStart = day;
                }
                else if (!string.Equals(currentState, s, StringComparison.Ordinal))
                {
                    // only add non-empty states to the result list
                    if (!string.IsNullOrEmpty(currentState))
                    {
                        list.Add(new TabelEntry.StateRange
                            { State = currentState, StartDay = currentStart, EndDay = day - 1 });
                    }

                    currentState = s;
                    currentStart = day;
                }
            }

            if (currentState != null)
            {
                if (!string.IsNullOrEmpty(currentState))
                {
                    list.Add(new TabelEntry.StateRange
                        { State = currentState, StartDay = currentStart, EndDay = statesCount });
                }
            }

            return (list, containsEmpty);
        }
    }
}