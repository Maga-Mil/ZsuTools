using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Microsoft.Office.Interop.Excel;
using ZsuTools.Tables;
using ZsuTools.UI;
using Application = Microsoft.Office.Interop.Excel.Application;

namespace ZsuTools.Workflows
{
    /// <summary>
    /// Процеси роботи з книгою ЄЖООС.
    /// </summary>
    public class EjoosWorkflow
    {
        public EjoosWorkflow(Application excelApp)
        {
            this.excelApp = excelApp;
        }

        /// <summary>
        /// Заповнює статуси (текст і колір шрифту) у Табелі ЄЖООС на основі всіх Стройових Записок місяця.
        /// Змінюються лише дні, для яких є Стройова Записка. Книга не зберігається — це робить користувач.
        /// </summary>
        public void FillTabelFromStroyova(Workbook ejoosWorkbook)
        {
            if (!TryGetTabelSheet(ejoosWorkbook, out var tabelSheet))
            {
                return;
            }

            var monthlyResults = BatchProcessor.ProcessMonthlyFiles(out var stroyovaMonth);
            if (monthlyResults.Count == 0)
            {
                return; // Вибір скасовано або BatchProcessor вже показав помилку
            }

            if (!ConfirmMonthMismatch(Tabel.ReadDate(tabelSheet), stroyovaMonth))
            {
                return;
            }

            var changes = BuildChanges(tabelSheet, monthlyResults, out var problems);
            if (!ConfirmProblems(problems) || !ConfirmOverwrites(changes))
            {
                return;
            }

            Apply(tabelSheet, changes);

            UserDialogs.ShowMessage(
                "Табель ЄЖООС заповнено зі Стройових Записок.\n" +
                $"Оброблено днів: {monthlyResults.Count} ({FormatDays(monthlyResults.Keys)}).\n" +
                $"Змінено комірок: {changes.Count}.\n\n" +
                "Книгу не збережено — перевірте Табель і збережіть її самостійно.",
                TabelCaption, MessageBoxIcon.Information);
        }

        private const string TabelCaption = "Табель ЄЖООС";
        private const int MaxWarningsInMessage = 25;

        private readonly Application excelApp;

        private static bool TryGetTabelSheet(Workbook workbook, out Worksheet tabelSheet)
        {
            tabelSheet = workbook?.Worksheets.OfType<Worksheet>().FirstOrDefault(Tabel.IsTabel);
            if (tabelSheet == null)
            {
                UserDialogs.ShowMessage(
                    $"Відкрийте книгу ЄЖООС з аркушем «{Tabel.SheetName}» і зробіть її активною.",
                    TabelCaption, MessageBoxIcon.Error);
                return false;
            }

            if (tabelSheet.ProtectContents)
            {
                UserDialogs.ShowMessage(
                    $"Аркуш «{Tabel.SheetName}» захищено від змін. Зніміть захист і повторіть операцію.",
                    TabelCaption, MessageBoxIcon.Error);
                return false;
            }

            return true;
        }

        private static bool ConfirmMonthMismatch(DateTime? tabelDate, DateTime? stroyovaMonth)
        {
            if (tabelDate.HasValue && stroyovaMonth.HasValue &&
                tabelDate.Value.Year == stroyovaMonth.Value.Year &&
                tabelDate.Value.Month == stroyovaMonth.Value.Month)
            {
                return true;
            }

            var reason = tabelDate.HasValue && stroyovaMonth.HasValue
                ? "Місяць Табеля ЄЖООС і Стройових Записок не збігається:"
                : "Не вдалося порівняти місяць Табеля ЄЖООС і Стройових Записок:";

            return UserDialogs.Confirm(
                $"{reason}\n\n" +
                $"Табель ЄЖООС (клітинка A3): {FormatMonth(tabelDate)}\n" +
                $"Стройові Записки: {FormatMonth(stroyovaMonth)}\n\n" +
                "OK — продовжити заповнення Табеля.\n" +
                "Скасувати — зупинити операцію, Табель не буде змінено.",
                TabelCaption);
        }

        /// <summary>
        /// Порівнює Стройові Записки з Табелем і повертає комірки, які треба змінити.
        /// Те, що записати неможливо або сумнівно, потрапляє у <paramref name="problems"/>.
        /// </summary>
        private static List<Change> BuildChanges(Worksheet tabelSheet,
            Dictionary<int, List<StroyovaZapyska.Entry>> monthlyResults, out Problems problems)
        {
            problems = new Problems();
            var changes = new List<Change>();
            var daysCount = Tabel.GetDaysCount(tabelSheet);
            var rowsByName = Tabel.GetPersonRows(tabelSheet)
                .ToLookup(p => NormalizeName(p.Value), p => p.Key, StringComparer.InvariantCultureIgnoreCase);

            foreach (var day in monthlyResults.Keys.OrderBy(d => d))
            {
                if (day > daysCount)
                {
                    problems.MissingDays.Add(day.ToString());
                    continue;
                }

                var entriesByName = monthlyResults[day]
                    .GroupBy(e => NormalizeName(e.Person.FullName), StringComparer.InvariantCultureIgnoreCase);
                foreach (var personEntries in entriesByName)
                {
                    var name = personEntries.Key;
                    var rows = rowsByName[name].ToList();
                    if (rows.Count != 1)
                    {
                        (rows.Count == 0 ? problems.NotFound : problems.Ambiguous).Add(name);
                        continue;
                    }

                    var newState = ToCellState(personEntries.First(), out var isKnown);
                    if (personEntries.Skip(1).Any(e => !ToCellState(e, out _).IsSame(newState)))
                    {
                        problems.Conflicts.Add($"{name} — день {day}");
                        continue;
                    }

                    if (newState.Text.Length == 0)
                    {
                        problems.EmptyLocations.Add($"{name} — день {day}");
                        continue;
                    }

                    if (!isKnown)
                    {
                        problems.UnknownLocations.Add(newState.Text);
                    }

                    if (!newState.IsColorAllowed)
                    {
                        problems.AddForbiddenColor(
                            $"{name}: «{newState.Text}», {FormatColor(newState)}", day);
                        newState = new Tabel.CellState(newState.Text, Tabel.DefaultStateColor);
                    }

                    var oldState = Tabel.ReadState(tabelSheet, rows[0], day);
                    if (!oldState.IsSame(newState))
                    {
                        changes.Add(new Change(name, rows[0], day, oldState, newState));
                    }
                }
            }

            return changes;
        }

        private static Tabel.CellState ToCellState(StroyovaZapyska.Entry entry, out bool isKnown)
        {
            var text = ResultTableGenerator.LocationToTabelState(entry.State.Location, entry.State.LocationName,
                out isKnown);
            return new Tabel.CellState(text, entry.Color);
        }

        private static bool ConfirmProblems(Problems problems)
        {
            var message = new StringBuilder();
            AppendSection(message, "У Табелі немає колонок для днів (дні буде пропущено)", problems.MissingDays);
            AppendSection(message, "Не знайдено у Табелі (осіб буде пропущено)", problems.NotFound);
            AppendSection(message, "ПІБ зустрічається у Табелі кілька разів (осіб буде пропущено)",
                problems.Ambiguous);
            AppendSection(message, "Кілька різних статусів в одній Стройовій Записці (день буде пропущено)",
                problems.Conflicts);
            AppendSection(message, "Не вказано місцезнаходження у Стройовій Записці (день буде пропущено)",
                problems.EmptyLocations);
            AppendSection(message, "Невідоме місцезнаходження (буде записано як є)", problems.UnknownLocations);
            AppendSection(message,
                $"Кольоровий шрифт у Стройовій Записці дозволено лише для «{Tabel.CombatState}» " +
                "(статус буде записано чорним)",
                problems.ForbiddenColors.Select(p => $"{p.Key}, дні {FormatDays(p.Value)}").ToList());

            if (message.Length == 0)
            {
                return true;
            }

            message.Append("OK — продовжити попри попередження.\n" +
                           "Скасувати — зупинити операцію, Табель не буде змінено.");
            return UserDialogs.Confirm(message.ToString(), TabelCaption);
        }

        private static void AppendSection(StringBuilder message, string title, ICollection<string> items)
        {
            if (items.Count == 0)
            {
                return;
            }

            message.Append($"{title}: {items.Count}\n");
            message.Append(string.Join(", ", items.Take(MaxWarningsInMessage)));
            message.Append(items.Count > MaxWarningsInMessage
                ? $" …та ще {items.Count - MaxWarningsInMessage}\n\n"
                : "\n\n");
        }

        /// <summary>
        /// Попереджає про вже заповнені комірки, у яких зміниться текст або колір статусу.
        /// Однакові зміни однієї особи об'єднуються в один рядок з переліком днів.
        /// </summary>
        private static bool ConfirmOverwrites(List<Change> changes)
        {
            var overwrites = changes.Where(c => c.OldState.Text.Length > 0).ToList();
            if (overwrites.Count == 0)
            {
                return true;
            }

            var lines = overwrites
                .GroupBy(c => new { c.Row, Text = DescribeChange(c) })
                .OrderBy(g => g.Key.Row)
                .Select(g => $"{g.First().PersonName}, дні {FormatDays(g.Select(c => c.Day))}: {g.Key.Text}")
                .ToList();

            var message = new StringBuilder();
            message.Append($"У Табелі вже є інші статуси, їх буде перезаписано (комірок: {overwrites.Count}):\n\n");
            // MessageBox не прокручується, тому довгий перелік обрізаємо
            message.Append(string.Join("\n", lines.Take(MaxWarningsInMessage)));
            if (lines.Count > MaxWarningsInMessage)
            {
                message.Append($"\n…та ще рядків: {lines.Count - MaxWarningsInMessage}");
            }

            message.Append("\n\nOK — перезаписати статуси.\n" +
                           "Скасувати — зупинити операцію, Табель не буде змінено.");
            return UserDialogs.Confirm(message.ToString(), TabelCaption);
        }

        private static string DescribeChange(Change change)
        {
            var oldState = change.OldState;
            var newState = change.NewState;
            return oldState.HasSameColor(newState)
                ? $"«{oldState.Text}» → «{newState.Text}»"
                : $"«{oldState.Text}» ({FormatColor(oldState)}) → " +
                  $"«{newState.Text}» ({FormatColor(newState)})";
        }

        private void Apply(Worksheet tabelSheet, List<Change> changes)
        {
            if (changes.Count == 0)
            {
                return;
            }

            // Без цього велика книга ЄЖООС перемальовується і перераховується після кожної комірки
            var previousScreenUpdating = excelApp.ScreenUpdating;
            var previousCalculation = excelApp.Calculation;
            try
            {
                excelApp.ScreenUpdating = false;
                excelApp.Calculation = XlCalculation.xlCalculationManual;

                foreach (var change in changes)
                {
                    Tabel.WriteState(tabelSheet, change.Row, change.Day, change.NewState);
                }
            }
            finally
            {
                excelApp.Calculation = previousCalculation;
                excelApp.ScreenUpdating = previousScreenUpdating;
            }
        }

        private static string NormalizeName(string name) => Regex.Replace((name ?? string.Empty).Trim(), @"\s+", " ");

        private static string FormatMonth(DateTime? date) => date?.ToString("MM.yyyy") ?? "не визначено";

        private static string FormatColor(Tabel.CellState state) => state.ColorGroup.ToString().ToLowerInvariant();

        /// <summary>
        /// Стислий перелік днів: 1, 2, 3, 7 → «1–3, 7».
        /// </summary>
        private static string FormatDays(IEnumerable<int> days)
        {
            var ranges = days.OrderBy(d => d)
                .Select((day, index) => new { Day = day, Group = day - index })
                .GroupBy(d => d.Group, d => d.Day)
                .Select(g => g.First() == g.Last() ? $"{g.First()}" : $"{g.First()}–{g.Last()}");
            return string.Join(", ", ranges);
        }

        private sealed class Change
        {
            public Change(string personName, int row, int day, Tabel.CellState oldState, Tabel.CellState newState)
            {
                PersonName = personName;
                Row = row;
                Day = day;
                OldState = oldState;
                NewState = newState;
            }

            public string PersonName { get; }
            public int Row { get; }
            public int Day { get; }
            public Tabel.CellState OldState { get; }
            public Tabel.CellState NewState { get; }
        }

        private sealed class Problems
        {
            public List<string> MissingDays { get; } = new List<string>();
            public HashSet<string> NotFound { get; } = new HashSet<string>(StringComparer.InvariantCultureIgnoreCase);
            public HashSet<string> Ambiguous { get; } = new HashSet<string>(StringComparer.InvariantCultureIgnoreCase);
            public List<string> Conflicts { get; } = new List<string>();
            public List<string> EmptyLocations { get; } = new List<string>();
            public HashSet<string> UnknownLocations { get; } = new HashSet<string>();

            /// <summary>
            /// Опис кольорового статусу, який не є «++», і дні, у які він зустрічається.
            /// </summary>
            public Dictionary<string, List<int>> ForbiddenColors { get; } = new Dictionary<string, List<int>>();

            public void AddForbiddenColor(string description, int day)
            {
                if (!ForbiddenColors.TryGetValue(description, out var days))
                {
                    ForbiddenColors.Add(description, days = new List<int>());
                }

                days.Add(day);
            }
        }
    }
}
