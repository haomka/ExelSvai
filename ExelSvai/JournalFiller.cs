using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace SVAI;

public class BlockInput
{
    public int StartMin;
    public double DurationHours;
    public double S1, S2;
}

public class JournalInput
{
    public double MaxLoadKN;
    public DateTime? Date;
    public double ZeroS1 = 0, ZeroS2 = 0;
    public List<BlockInput> Blocks = new List<BlockInput>();
}

public interface IJournalInput
{
    double MaxLoadKN();
    DateTime? Date();
    (double s1, double s2) ZeroReadings();
    int StartTime(int blockIndex, int n, bool isLoad, int? prevEnd);
    double DurationHours(int blockIndex, int n, bool isLoad);
    (double s1, double s2) Readings(int blockIndex, int n, bool isLoad);
}

public class RowView
{
    public int Row; public string Label = "";
    public int Time, Dt; public double Load, S1, S2, G, H, I; public int J;
}

public class BlockView
{
    public int N; public bool IsLoad; public int LabelRow, EndRow; public double Load, Settlement;
}

public class FillResult
{
    public string Path = "";
    public List<RowView> Rows = new List<RowView>();
    public List<BlockView> Blocks = new List<BlockView>();
    public List<int> LoadSteps = new List<int>();
    public Dictionary<int, List<double?>> Matrix = new Dictionary<int, List<double?>>();
}

public static class JournalFiller
{
    const int DataStartRow = 6;
    const int ColTime = 2, ColInterval = 3, ColLoad = 4, ColS1 = 5, ColS2 = 6;
    const int ColG = 7, ColH = 8, ColI = 9, ColJ = 10;
    const int MatTimeCol = 13, MatFirstStepCol = 14, MatRows = 19;

    static readonly int[] LoadStepsArr = { 2, 4, 6, 7, 8, 9, 10 };
    static readonly int[] UnloadStepsArr = { 8, 6, 4, 2, 0 };

    class Blk
    {
        public int N; public bool IsLoad; public int LabelRow, EndRow, StartMin; public double Load;
        public List<int> Offsets = new List<int>();
        public List<double> IValues = new List<double>();
    }

    public static FillResult Fill(string templatePath, string outPath, IJournalInput inp)
    {
        File.Copy(templatePath, outPath, true);
        using var wb = new XLWorkbook(outPath);
        var ws = wb.Worksheet(1);
        var res = new FillResult();
        res.LoadSteps.AddRange(LoadStepsArr);

        double n10 = inp.MaxLoadKN();
        var loads = LoadStepsArr.ToDictionary(n => n,
            n => Math.Round(n10 / 10.0 * n, 1, MidpointRounding.AwayFromZero));
        loads[0] = 0;

        var blocks = new List<Blk>();
        int? prevEnd = null;
        var seq = LoadStepsArr.Select(n => (n, true)).Concat(UnloadStepsArr.Select(n => (n, false)));
        int idx = 0;

        foreach (var (n, isLoad) in seq)
        {
            int labelRow = FindLabelRow(ws, n, isLoad, blocks);
            if (labelRow < 0) throw new Exception($"Метка '{n} ступ.' не найдена.");

            int nextLabel = FindNextLabelRow(ws, labelRow + 1);
            int existingEnd = nextLabel > 0 ? nextLabel - 1 : FindLastMainRow(ws);
            int existing = existingEnd - labelRow;

            int start = inp.StartTime(idx, n, isLoad, prevEnd);
            double hours = inp.DurationHours(idx, n, isLoad);
            var ints = MakeIntervals(n, isLoad, hours);
            var (s1, s2) = inp.Readings(idx, n, isLoad);

            int hmNow = FindMatrixRow(ws);
            bool canResize = hmNow < 0 || labelRow < hmNow;
            if (!canResize && ints.Count != existing)
            {
                Console.WriteLine($"  ! зона таблиц: строк {existing}, под {hours} ч нужно {ints.Count}. Оставляю {existing} строк по 0:15.");
                ints = Enumerable.Repeat(15, Math.Max(existing, 1)).ToList();
            }
            int needed = ints.Count;

            XLColor gray = ws.Cell(existingEnd, ColI).Style.Fill.BackgroundColor;

            if (canResize && needed > existing)
            {
                int extra = needed - existing;
                int src = existing >= 1 ? existingEnd - 1 : labelRow;
                var formulas = new Dictionary<int, string>();
                for (int c = ColG; c <= ColJ; c++)
                    if (ws.Cell(src, c).HasFormula) formulas[c] = ws.Cell(src, c).FormulaA1;

                int firstNew;
                if (existing >= 1) { ws.Row(existingEnd).InsertRowsAbove(extra); firstNew = existingEnd; }
                else { ws.Row(labelRow).InsertRowsBelow(extra); firstNew = labelRow + 1; }

                for (int r = firstNew; r < firstNew + extra; r++)
                {
                    for (int c = 1; c <= 11; c++) ws.Cell(r, c).Style = ws.Cell(src, c).Style;
                    foreach (var kv in formulas) ws.Cell(r, kv.Key).FormulaA1 = ShiftRows(kv.Value, r - src);
                }
            }
            else if (canResize && needed < existing)
                ws.Rows(labelRow + 1 + needed, existingEnd).Delete();

            int blockEnd = labelRow + needed;
            var b = new Blk { N = n, IsLoad = isLoad, LabelRow = labelRow, EndRow = blockEnd, StartMin = start, Load = loads[n] };
            b.Offsets.Add(0);
            b.IValues.Add(Math.Round((s1 + s2) / 2, 2));

            ws.Cell(labelRow, ColTime).Value = TimeSpan.FromMinutes(start);
            ws.Cell(labelRow, ColTime).Style.NumberFormat.Format = "h:mm";
            ws.Cell(labelRow, ColInterval).Value = TimeSpan.Zero;
            ws.Cell(labelRow, ColInterval).Style.NumberFormat.Format = "h:mm";
            ws.Cell(labelRow, ColLoad).Value = loads[n];
            ws.Cell(labelRow, ColS1).Value = s1;
            ws.Cell(labelRow, ColS2).Value = s2;
            ws.Cell(labelRow, ColS1).Style.NumberFormat.Format = "0.00";
            ws.Cell(labelRow, ColS2).Style.NumberFormat.Format = "0.00";

            double total = 0.02 + new Random().NextDouble() * 0.07;
            double d1 = Math.Round(total * 0.7, 2), d2 = Math.Round(total - d1, 2);
            double sign = isLoad ? 1.0 : -1.0;
            double cum = 0; int off = 0; int t = start;

            for (int i = 1; i <= needed; i++)
            {
                int r = labelRow + i;
                double inc = (i == 1 ? d1 : (i == 2 ? d2 : 0.0)) * sign;
                cum += inc; off += ints[i - 1]; t = start + off;
                double e = Math.Round(s1 + cum, 2), f = Math.Round(s2 + cum, 2);
                b.Offsets.Add(off);
                b.IValues.Add(Math.Round((e + f) / 2, 2));

                ws.Cell(r, ColTime).Value = TimeSpan.FromMinutes(t);
                ws.Cell(r, ColTime).Style.NumberFormat.Format = "h:mm";
                ws.Cell(r, ColInterval).Value = TimeSpan.FromMinutes(ints[i - 1]);
                ws.Cell(r, ColInterval).Style.NumberFormat.Format = "h:mm";
                ws.Cell(r, ColS1).Value = e; ws.Cell(r, ColS2).Value = f;
                ws.Cell(r, ColS1).Style.NumberFormat.Format = "0.00";
                ws.Cell(r, ColS2).Style.NumberFormat.Format = "0.00";
            }

            for (int r = labelRow + 1; r <= blockEnd; r++)
                ws.Cell(r, ColI).Style.Fill.BackgroundColor = (r == blockEnd) ? gray : XLColor.NoColor;

            blocks.Add(b);
            res.Blocks.Add(new BlockView { N = n, IsLoad = isLoad, LabelRow = labelRow, EndRow = blockEnd, Load = loads[n], Settlement = b.IValues.Last() });
            prevEnd = t;
            idx++;
        }

        var (z1, z2) = inp.ZeroReadings();
        int start0 = blocks[0].StartMin;
        ws.Cell(5, ColTime).Value = TimeSpan.FromMinutes(start0);
        ws.Cell(5, ColTime).Style.NumberFormat.Format = "h:mm";
        ws.Cell(5, ColInterval).Value = "-";
        ws.Cell(5, ColS1).Value = z1; ws.Cell(5, ColS2).Value = z2;
        ws.Cell(5, ColLoad).Value = 0;

        int mainEnd = FindLastMainRow(ws);
        for (int r = 5; r <= mainEnd; r++)
        {
            ws.Cell(r, ColG).FormulaA1 = $"=(E{r}+F{r})/2";
            ws.Cell(r, ColH).FormulaA1 = r == 5 ? "=G5" : $"=G{r}-G{r - 1}";
            ws.Cell(r, ColI).FormulaA1 = $"=G{r}";
            ws.Cell(r, ColJ).FormulaA1 = r == 5 ? "=0" : $"=J{r - 1}+C{r}";
            ws.Cell(r, ColG).Style.NumberFormat.Format = "0.00";
            ws.Cell(r, ColH).Style.NumberFormat.Format = "0.00";
            ws.Cell(r, ColI).Style.NumberFormat.Format = "0.00";
            ws.Cell(r, ColJ).Style.NumberFormat.Format = "h:mm";
        }

        double prevG = 0; int acc = 0;
        for (int r = 5; r <= mainEnd; r++)
        {
            double e = ws.Cell(r, ColS1).IsEmpty() ? 0 : ws.Cell(r, ColS1).GetDouble();
            double f = ws.Cell(r, ColS2).IsEmpty() ? 0 : ws.Cell(r, ColS2).GetDouble();
            double g = Math.Round((e + f) / 2, 2);
            double h = r == 5 ? g : Math.Round(g - prevG, 2);
            int dt = ws.Cell(r, ColInterval).DataType == XLDataType.TimeSpan
                ? (int)ws.Cell(r, ColInterval).GetTimeSpan().TotalMinutes : 0;
            acc += dt;
            int tm = ws.Cell(r, ColTime).DataType == XLDataType.TimeSpan
                ? (int)ws.Cell(r, ColTime).GetTimeSpan().TotalMinutes : 0;
            res.Rows.Add(new RowView
            {
                Row = r,
                Label = ws.Cell(r, 1).GetString(),
                Time = tm,
                Dt = dt,
                Load = ws.Cell(r, ColLoad).IsEmpty() ? 0 : ws.Cell(r, ColLoad).GetDouble(),
                S1 = e,
                S2 = f,
                G = g,
                H = h,
                I = g,
                J = acc
            });
            prevG = g;
        }

        int hm = FindMatrixRow(ws), loadRow = FindMatrixLoadRow(ws);
        if (hm > 0)
        {
            int dataStart = -1;
            for (int r = hm + 1; r <= hm + 5; r++)
                if (ws.Cell(r, MatTimeCol).DataType == XLDataType.Number) { dataStart = r; break; }
            if (dataStart > 0)
            {
                for (int j = 0; j < LoadStepsArr.Length; j++)
                {
                    var b = blocks.First(x => x.IsLoad && x.N == LoadStepsArr[j]);
                    var col = new List<double?>();
                    for (int k = 0; k < MatRows; k++)
                    {
                        int t = k * 30, r = dataStart + k;
                        ws.Cell(r, MatTimeCol).Value = t / 60.0;
                        ws.Cell(r, MatTimeCol).Style.NumberFormat.Format = "0.#";
                        int i = b.Offsets.IndexOf(t);
                        int c = MatFirstStepCol + j;
                        if (i >= 0)
                        {
                            ws.Cell(r, c).Value = b.IValues[i];
                            ws.Cell(r, c).Style.NumberFormat.Format = "0.00";
                            col.Add(b.IValues[i]);
                        }
                        else { ws.Cell(r, c).Clear(XLClearOptions.Contents); col.Add(null); }
                    }
                    res.Matrix[LoadStepsArr[j]] = col;
                }
            }
            if (loadRow > 0)
                for (int j = 0; j < LoadStepsArr.Length; j++)
                {
                    var b = blocks.First(x => x.IsLoad && x.N == LoadStepsArr[j]);
                    ws.Cell(loadRow, MatFirstStepCol + j).FormulaA1 = $"=D{b.LabelRow}";
                    ws.Cell(loadRow, MatFirstStepCol + j).Style.NumberFormat.Format = "0.#";
                }
        }

        int hs = FindSummaryRow(ws);
        if (hs > 0)
        {
            ws.Cell(hs + 1, 1).Value = 0; ws.Cell(hs + 1, 2).Value = 0; ws.Cell(hs + 1, 3).Value = 0;
            for (int i = 0; i < blocks.Count; i++)
            {
                int r = hs + 2 + i;
                ws.Cell(r, 1).Value = blocks[i].N;
                ws.Cell(r, 2).Value = blocks[i].Load;
                ws.Cell(r, 3).Value = blocks[i].IValues.Last();
                ws.Cell(r, 2).Style.NumberFormat.Format = "0.#";
                ws.Cell(r, 3).Style.NumberFormat.Format = "0.00";
            }
        }

        var date = inp.Date();
        if (date.HasValue)
        { ws.Cell(5, 1).Value = date.Value; ws.Cell(5, 1).Style.DateFormat.Format = "DD.MM.YYYY"; }

        wb.Save();
        res.Path = outPath;
        return res;
    }

    public static List<int> MakeIntervals(int n, bool isLoad, double hours)
    {
        int rem = (int)Math.Round(hours * 60);
        if (rem <= 0 || rem % 15 != 0) throw new Exception("Длительность должна быть >0 и кратна 0,25 ч");
        var list = new List<int>(); int i = 0;
        while (rem > 0)
        {
            int iv = (isLoad && n == 2 && i < 2) ? 15 : (isLoad ? 30 : 15);
            if (rem < iv) iv = rem;
            list.Add(iv); rem -= iv; i++;
        }
        return list;
    }

    static int FindLabelRow(IXLWorksheet ws, int n, bool isLoad, List<Blk> done)
    {
        int from = DataStartRow;
        if (!isLoad) { var ten = done.FirstOrDefault(x => x.IsLoad && x.N == 10); if (ten != null) from = ten.EndRow + 1; }
        int last = ws.LastRowUsed()?.RowNumber() ?? 0;
        for (int r = from; r <= last; r++)
            if (Regex.IsMatch(ws.Cell(r, 1).GetString().Trim(), $"^{n}\\s*ступ", RegexOptions.IgnoreCase)) return r;
        return -1;
    }
    static int FindNextLabelRow(IXLWorksheet ws, int from)
    {
        int last = ws.LastRowUsed()?.RowNumber() ?? 0;
        for (int r = from; r <= last; r++)
            if (Regex.IsMatch(ws.Cell(r, 1).GetString().Trim(), @"^\d+\s*ступ", RegexOptions.IgnoreCase)) return r;
        return -1;
    }
    static int FindSummaryRow(IXLWorksheet ws)
    {
        int last = ws.LastRowUsed()?.RowNumber() ?? 0;
        for (int r = DataStartRow; r <= last; r++)
            if (ws.Cell(r, 1).GetString().Trim().Equals("ступень", StringComparison.OrdinalIgnoreCase)) return r;
        return -1;
    }
    static int FindMatrixRow(IXLWorksheet ws)
    {
        int last = ws.LastRowUsed()?.RowNumber() ?? 0;
        for (int r = DataStartRow; r <= last; r++)
            if (ws.Cell(r, MatTimeCol).GetString().Trim().Equals("время", StringComparison.OrdinalIgnoreCase)) return r;
        return -1;
    }
    static int FindMatrixLoadRow(IXLWorksheet ws)
    {
        int last = ws.LastRowUsed()?.RowNumber() ?? 0;
        for (int r = DataStartRow; r <= last; r++)
            if (ws.Cell(r, MatTimeCol).GetString().Trim().Equals("нагрузка", StringComparison.OrdinalIgnoreCase)) return r;
        return -1;
    }
    static int FindLastMainRow(IXLWorksheet ws)
    {
        int last = ws.LastRowUsed()?.RowNumber() ?? DataStartRow;
        int hs = FindSummaryRow(ws);
        int boundary = hs > 0 ? hs - 1 : last;
        for (int r = boundary; r >= DataStartRow; r--)
            for (int c = 1; c <= 11; c++) if (!ws.Cell(r, c).IsEmpty()) return r;
        return DataStartRow;
    }
    static string ShiftRows(string f, int d) =>
        Regex.Replace(f, @"([A-Z]{1,3})(\d+)", m => m.Groups[1].Value + (int.Parse(m.Groups[2].Value) + d));
}