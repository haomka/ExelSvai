using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace SVAI;

// ================= ПАЛИТРА =================
internal static class Theme
{
    public static readonly Color Bg = ColorTranslator.FromHtml("#0F141D");
    public static readonly Color PanelBg = ColorTranslator.FromHtml("#121822");
    public static readonly Color RowOdd = ColorTranslator.FromHtml("#171E2A");
    public static readonly Color RowEven = ColorTranslator.FromHtml("#1D2634");
    public static readonly Color HeadBg = ColorTranslator.FromHtml("#202837");
    public static readonly Color Border = ColorTranslator.FromHtml("#303C50");
    public static readonly Color Accent = ColorTranslator.FromHtml("#2A7AE9");
    public static readonly Color Load = ColorTranslator.FromHtml("#42B8FF");
    public static readonly Color Unload = ColorTranslator.FromHtml("#E99443");
    public static readonly Color Ok = ColorTranslator.FromHtml("#4FBA48");
    public static readonly Color Text = ColorTranslator.FromHtml("#E5EAF2");
    public static readonly Color Label = ColorTranslator.FromHtml("#C3CBD8");
    public static readonly Color Muted = ColorTranslator.FromHtml("#858FA0");

    // поле ввода фиксированного размера с тонким контуром; при фокусе контур синий
    public static Panel Bordered(Control inner, Size size)
    {
        var p = new Panel { BackColor = Border, Padding = new Padding(1), Size = new Size(size.Width + 2, size.Height + 2) };
        inner.Dock = DockStyle.Fill;
        p.Controls.Add(inner);
        inner.Enter += (s, e) => p.BackColor = Accent;
        inner.Leave += (s, e) => p.BackColor = Border;
        return p;
    }

    public static void BottomLine(Control c) =>
        c.Paint += (s, e) => { using var pen = new Pen(Border); e.Graphics.DrawLine(pen, 0, c.ClientSize.Height - 1, c.ClientSize.Width, c.ClientSize.Height - 1); };
    public static void TopLine(Control c) =>
        c.Paint += (s, e) => { using var pen = new Pen(Border); e.Graphics.DrawLine(pen, 0, 0, c.ClientSize.Width, 0); };
}

// ================= ФОРМА =================
public class JournalForm : Form
{
    private TextBox txtOutputPath;
    private Button btnBrowse;
    private NumericUpDown nudMaxLoad;
    private DateTimePicker dtpDate;

    private Panel stepsArea;
    private Panel stepsScroll;

    private Button btnGenerate;
    private Label lblStatus;

    private TableLayoutPanel topPanel;
    private Panel bottomPanel;

    private readonly List<StepRowControl> _stepRows = new();

    static readonly int[] LoadStepsArr = { 2, 4, 6, 7, 8, 9, 10 };
    static readonly int[] UnloadStepsArr = { 8, 6, 4, 2, 0 };

    public JournalForm()
    {
        Text = "Журнал испытаний — заполнение шаблона";
        Size = new Size(950, 750);
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(860, 620);
        BackColor = Theme.Bg;
        ForeColor = Theme.Text;
        Font = new Font("Segoe UI", 9.5f);

        BuildTopPanel();
        BuildStepsArea();
        BuildBottomPanel();

        // Dock.Fill добавляется ПЕРВЫМ, иначе панели наезжают друг на друга
        Controls.Add(stepsArea);
        Controls.Add(bottomPanel);
        Controls.Add(topPanel);

        PopulateSteps();
        Load += (s, e) => RelayoutRows();
    }

    // ================= ВЕРХНЯЯ ПАНЕЛЬ =================
    private void BuildTopPanel()
    {
        topPanel = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            BackColor = Theme.PanelBg,
            Padding = new Padding(14, 12, 14, 12),
        };
        topPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 215));
        topPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        Theme.BottomLine(topPanel);

        int row = 0;

        topPanel.Controls.Add(MakeLabel("Сохранить файл (.xlsx):"), 0, row);
        var pathRow = new FlowLayoutPanel { FlowDirection = FlowDirection.LeftToRight, AutoSize = true };
        txtOutputPath = new TextBox
        {
            ReadOnly = true,
            BorderStyle = BorderStyle.None,
            BackColor = Theme.PanelBg,
            ForeColor = Theme.Text,
            Padding = new Padding(4, 0, 0, 0),
        };
        btnBrowse = new Button
        {
            Text = "Обзор...",
            Width = 90,
            Height = 26,
            FlatStyle = FlatStyle.Flat,
            BackColor = Theme.PanelBg,
            ForeColor = Theme.Label,
        };
        btnBrowse.FlatAppearance.BorderColor = Theme.Border;
        btnBrowse.Click += BtnBrowse_Click;
        pathRow.Controls.Add(Theme.Bordered(txtOutputPath, new Size(470, 22)));
        pathRow.Controls.Add(btnBrowse);
        topPanel.Controls.Add(pathRow, 1, row++);

        topPanel.Controls.Add(MakeLabel("Макс. нагрузка (10 ступ.), кН:"), 0, row);
        nudMaxLoad = MakeNumeric(1, 99999, 1, 1.0m, 922m, Theme.PanelBg);
        nudMaxLoad.ValueChanged += (s, e) => UpdateStepLoads();
        topPanel.Controls.Add(Theme.Bordered(nudMaxLoad, new Size(120, 22)), 1, row++);

        topPanel.Controls.Add(MakeLabel("Дата испытания:"), 0, row);
        dtpDate = new DateTimePicker
        {
            Format = DateTimePickerFormat.Custom,
            CustomFormat = "dd.MM.yyyy",
            Width = 150,
            Value = DateTime.Now,
            BackColor = Theme.PanelBg,
            ForeColor = Theme.Text,
            CalendarMonthBackground = Theme.PanelBg,
            CalendarForeColor = Theme.Text,
            CalendarTitleBackColor = Theme.HeadBg,
            CalendarTitleForeColor = Theme.Label,
            CalendarTrailingForeColor = Theme.Muted,
        };
        topPanel.Controls.Add(dtpDate, 1, row);
    }

    private static Label MakeLabel(string text) =>
        new Label { Text = text, AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Theme.Label, TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(0, 6, 0, 0) };

    private static NumericUpDown MakeNumeric(decimal min, decimal max, int dec, decimal inc, decimal val, Color bg) =>
        new NumericUpDown
        {
            Minimum = min,
            Maximum = max,
            DecimalPlaces = dec,
            Increment = inc,
            Value = val,
            BorderStyle = BorderStyle.None,
            BackColor = bg,
            ForeColor = Theme.Text,
        };

    // ================= ЗОНА СТУПЕНЕЙ =================
    private void BuildStepsArea()
    {
        stepsArea = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Border, Padding = new Padding(1) };
        var inner = new Panel { Dock = DockStyle.Fill, BackColor = Theme.Bg };
        stepsArea.Controls.Add(inner);

        var header = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            Height = 30,
            ColumnCount = 7,
            Padding = new Padding(10, 0, 10, 0),
            BackColor = Theme.HeadBg,
        };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 100));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 100));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        string[] headers = { "Ступень", "Тип", "Время нач.", "Длит., ч", "Нагр., кН", "S1, мм", "S2, мм" };
        for (int i = 0; i < headers.Length; i++)
            header.Controls.Add(new Label
            {
                Text = headers[i],
                Font = new Font(Font, FontStyle.Bold),
                ForeColor = Theme.Label,
                AutoSize = false,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
            }, i, 0);

        stepsScroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Theme.Bg };
        stepsScroll.Resize += (s, e) => RelayoutRows();

        inner.Controls.Add(stepsScroll);
        inner.Controls.Add(header);
    }

    private void PopulateSteps()
    {
        var seq = LoadStepsArr.Select(n => (n, true))
                              .Concat(UnloadStepsArr.Select(n => (n, false)))
                              .ToList();
        for (int i = 0; i < seq.Count; i++)
        {
            var rowColor = i % 2 == 0 ? Theme.RowOdd : Theme.RowEven;
            var row = new StepRowControl(i, seq[i].Item1, seq[i].Item2, nudMaxLoad.Value, rowColor) { Height = 34 };
            row.TimeOrDurationChanged += () => CascadeFrom(row.Index);
            _stepRows.Add(row);
            stepsScroll.Controls.Add(row);
        }
        RelayoutRows();
    }

    private void CascadeFrom(int i)
    {
        for (int j = i + 1; j < _stepRows.Count; j++)
        {
            var prev = _stepRows[j - 1];
            int next = prev.GetStartMinutes() + (int)Math.Round((double)prev.NudDuration.Value * 60);
            _stepRows[j].SetStart(next);
        }
    }

    private void RelayoutRows()
    {
        if (stepsScroll == null || _stepRows.Count == 0) return;
        int sb = stepsScroll.VerticalScroll.Visible ? SystemInformation.VerticalScrollBarWidth : 0;
        int w = stepsScroll.ClientSize.Width - sb - 20;
        if (w < 400) w = 400;
        int y = 0;
        foreach (var row in _stepRows)
        {
            row.Location = new Point(10, y);
            row.Width = w;
            y += row.Height;
        }
    }

    private void UpdateStepLoads()
    {
        foreach (var row in _stepRows)
            row.UpdateLoad(nudMaxLoad.Value);
    }

    // ================= НИЖНЯЯ ПАНЕЛЬ =================
    private void BuildBottomPanel()
    {
        bottomPanel = new Panel { Dock = DockStyle.Bottom, Height = 52, BackColor = Theme.PanelBg, Padding = new Padding(10, 9, 10, 9) };
        Theme.TopLine(bottomPanel);

        btnGenerate = new Button
        {
            Text = "Сгенерировать файл",
            Width = 190,
            Dock = DockStyle.Right,
            FlatStyle = FlatStyle.Flat,
            BackColor = Theme.Accent,
            ForeColor = Color.White,
            Font = new Font(Font, FontStyle.Bold),
        };
        btnGenerate.FlatAppearance.BorderColor = Theme.Accent;
        btnGenerate.Click += BtnGenerate_Click;

        lblStatus = new Label
        {
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Theme.Muted,
        };

        bottomPanel.Controls.Add(lblStatus);
        bottomPanel.Controls.Add(btnGenerate);
    }

    // ================= СОБЫТИЯ =================
    private void BtnBrowse_Click(object sender, EventArgs e)
    {
        using var dlg = new SaveFileDialog
        {
            Filter = "Excel файлы (*.xlsx)|*.xlsx",
            FileName = $"journal_{DateTime.Now:yyyy-MM-dd_HH-mm-ss}.xlsx",
            DefaultExt = "xlsx",
        };
        if (dlg.ShowDialog() == DialogResult.OK)
            txtOutputPath.Text = dlg.FileName;
    }

    private async void BtnGenerate_Click(object sender, EventArgs e)
    {
        if (string.IsNullOrWhiteSpace(txtOutputPath.Text))
        {
            MessageBox.Show("Укажите путь сохранения файла.", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var errors = _stepRows.Select(r => r.ValidateRow()).Where(v => !string.IsNullOrEmpty(v)).ToList();
        if (errors.Any())
        {
            MessageBox.Show(string.Join("\n", errors), "Ошибки ввода", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        string templatePath = Path.Combine(AppContext.BaseDirectory, "template.xlsx");
        if (!File.Exists(templatePath))
        {
            MessageBox.Show($"Шаблон не найден:\n{templatePath}\n\nПоложи template.xlsx рядом с .exe файлом.", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }

        btnGenerate.Enabled = false;
        lblStatus.Text = "Генерация...";
        lblStatus.ForeColor = Theme.Muted;

        try
        {
            var input = new FormJournalInput(this);
            FillResult result = await Task.Run(() => JournalFiller.Fill(templatePath, txtOutputPath.Text, input));

            lblStatus.Text = $"Готово! {Path.GetFileName(result.Path)}";
            lblStatus.ForeColor = Theme.Ok;
            MessageBox.Show($"Файл успешно создан:\n{result.Path}", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            lblStatus.Text = "Ошибка!";
            lblStatus.ForeColor = Theme.Unload;
            MessageBox.Show($"Ошибка при генерации:\n{ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            btnGenerate.Enabled = true;
        }
    }

    // ================= АДАПТЕР ВВОДА (логика не тронута) =================
    private class FormJournalInput : IJournalInput
    {
        private readonly JournalForm _form;
        public FormJournalInput(JournalForm form) { _form = form; }

        public double MaxLoadKN() => (double)_form.nudMaxLoad.Value;
        public DateTime? Date() => _form.dtpDate.Value;
        public (double s1, double s2) ZeroReadings() => (0, 0);
        public int StartTime(int i, int n, bool isLoad, int? prevEnd) => _form._stepRows[i].GetStartMinutes();
        public double DurationHours(int i, int n, bool isLoad) => (double)_form._stepRows[i].NudDuration.Value;
        public (double s1, double s2) Readings(int i, int n, bool isLoad) =>
            ((double)_form._stepRows[i].NudS1.Value, (double)_form._stepRows[i].NudS2.Value);
    }
}

// ================= СТРОКА ОДНОЙ СТУПЕНИ =================
public class StepRowControl : UserControl
{
    public int Index { get; }
    public int StepNumber { get; }
    public bool IsLoad { get; }

    public event Action TimeOrDurationChanged;

    private Label lblLoad;
    private TextBox txtStartTime;
    public NumericUpDown NudDuration, NudS1, NudS2;

    private bool _suppress;

    public StepRowControl(int index, int stepNumber, bool isLoad, decimal maxLoad, Color rowColor)
    {
        Index = index;
        StepNumber = stepNumber;
        IsLoad = isLoad;
        BackColor = rowColor;

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 7,
            RowCount = 1,
            Margin = Padding.Empty,
            Padding = Padding.Empty,
            BackColor = rowColor,
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 100));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 100));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

        var lblStep = new Label { Text = $"{stepNumber} ступ.", ForeColor = Theme.Text, AutoSize = false, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
        var lblType = new Label
        {
            Text = isLoad ? "нагруж." : "разгр.",
            ForeColor = isLoad ? Theme.Load : Theme.Unload,
            AutoSize = false,
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
        };
        lblLoad = new Label { AutoSize = false, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, ForeColor = Theme.Text };

        txtStartTime = new TextBox
        {
            Multiline = true,          // многострочный TextBox гарантированно красит фон начисто
            WordWrap = false,
            ScrollBars = ScrollBars.None,
            BorderStyle = BorderStyle.None,
            BackColor = rowColor,
            ForeColor = Theme.Text,
            Padding = new Padding(4, 3, 0, 0),   // 3 сверху — вертикальное центрирование текста
        };
        // Enter в многострочном поле не должен вставлять перенос строки
        txtStartTime.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) e.SuppressKeyPress = true; };
        NudDuration = MakeNum(0.25m, 24, 2, 0.25m, 1.5m, rowColor);
        NudS1 = MakeNum(-100, 100, 2, 0.01m, 0, rowColor);
        NudS2 = MakeNum(-100, 100, 2, 0.01m, 0, rowColor);

        // компактные поля фиксированной ширины (как в верхней панели) — без серых полос
        var wTime = Theme.Bordered(txtStartTime, new Size(92, 24));
        var wDur = Theme.Bordered(NudDuration, new Size(86, 24));
        var wS1 = Theme.Bordered(NudS1, new Size(80, 24));
        var wS2 = Theme.Bordered(NudS2, new Size(80, 24));
        wTime.Margin = wDur.Margin = wS1.Margin = wS2.Margin = new Padding(0, 5, 0, 5);

        layout.Controls.Add(lblStep, 0, 0);
        layout.Controls.Add(lblType, 1, 0);
        layout.Controls.Add(wTime, 2, 0);
        layout.Controls.Add(wDur, 3, 0);
        layout.Controls.Add(lblLoad, 4, 0);
        layout.Controls.Add(wS1, 5, 0);
        layout.Controls.Add(wS2, 6, 0);

        Controls.Add(layout);

        txtStartTime.TextChanged += (s, e) => { if (!_suppress) TimeOrDurationChanged?.Invoke(); };
        NudDuration.ValueChanged += (s, e) => { if (!_suppress) TimeOrDurationChanged?.Invoke(); };

        UpdateLoad(maxLoad);
    }

    private static NumericUpDown MakeNum(decimal min, decimal max, int dec, decimal inc, decimal val, Color bg) =>
        new NumericUpDown
        {
            Minimum = min,
            Maximum = max,
            DecimalPlaces = dec,
            Increment = inc,
            Value = val,
            BorderStyle = BorderStyle.None,
            BackColor = bg,
            ForeColor = Theme.Text,
        };

    public void SetStart(int minutes)
    {
        _suppress = true;
        txtStartTime.Text = $"{minutes / 60}:{minutes % 60:D2}";
        _suppress = false;
    }

    public void UpdateLoad(decimal maxLoad)
    {
        double load = StepNumber == 0 ? 0 : Math.Round((double)maxLoad / 10.0 * StepNumber, 1, MidpointRounding.AwayFromZero);
        lblLoad.Text = load.ToString("0.#");
    }

    public int GetStartMinutes()
    {
        string raw = txtStartTime.Text.Trim().Replace('.', ':');
        if (string.IsNullOrEmpty(raw)) return 0;
        var parts = raw.Split(':');
        if (int.TryParse(parts[0], out int h) && h >= 0)
        {
            int m = parts.Length > 1 && int.TryParse(parts[1], out int min) ? min : 0;
            return h * 60 + m;
        }
        return 0;
    }

    public string ValidateRow()
    {
        if (string.IsNullOrWhiteSpace(txtStartTime.Text))
            return $"Ступень {StepNumber}: не указано время начала";
        string raw = txtStartTime.Text.Trim().Replace('.', ':');
        var parts = raw.Split(':');
        if (!int.TryParse(parts[0], out int h) || h < 0 || h >= 48)
            return $"Ступень {StepNumber}: некорректный формат времени (Ч:ММ)";
        int m = 0;
        if (parts.Length > 1 && (!int.TryParse(parts[1], out m) || m < 0 || m > 59))
            return $"Ступень {StepNumber}: некорректный формат времени (Ч:ММ)";
        if (NudDuration.Value <= 0)
            return $"Ступень {StepNumber}: длительность должна быть > 0";
        if ((NudDuration.Value * 60) % 15 != 0)
            return $"Ступень {StepNumber}: длительность должна быть кратна 0,25 ч";
        return null;
    }
}