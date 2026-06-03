using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

namespace Lab26PriceTags;

public sealed class MainForm : Form
{
    private readonly string _workFolder = @"C:\Users\Yutik\Desktop\12345";
    private readonly string _templatesFolder;
    private readonly string _outputFolder;

    private readonly List<TemplateInfo> _templates = [];

    private TextBox txtStore = null!;
    private TextBox txtAddress = null!;
    private TextBox txtProduct = null!;
    private TextBox txtSku = null!;
    private TextBox txtUnit = null!;
    private TextBox txtPrice = null!;
    private ComboBox cmbCurrency = null!;
    private DateTimePicker dtValidUntil = null!;
    private TextBox txtNote = null!;

    private ListBox lstTemplates = null!;
    private RichTextBox rtbPreview = null!;

    private TextBox txtOutputPath = null!;
    private TextBox txtFind = null!;
    private TextBox txtReplace = null!;

    public MainForm()
    {
        _templatesFolder = Path.Combine(_workFolder, "Templates");
        _outputFolder = Path.Combine(_workFolder, "Ready");

        Directory.CreateDirectory(_templatesFolder);
        Directory.CreateDirectory(_outputFolder);

        PrepareTemplateList();
        InitializeComponent();
        FillDemoData();
        LoadTemplateList();
    }

    private void PrepareTemplateList()
    {
        _templates.Add(new TemplateInfo(
            "Стандартний цінник",
            "StandardPriceTag.dotx",
            """
            Шаблон містить 10 однакових цінників на аркуші A4.
            У кожному ціннику є назва магазину, адреса, товар, артикул,
            одиниця виміру, ціна, валюта, дата дії та примітка.
            """));

        _templates.Add(new TemplateInfo(
            "Акційний цінник",
            "PromoPriceTag.dotx",
            """
            Шаблон для акційної пропозиції.
            Ціна виводиться великим шрифтом, зверху розміщено напис «АКЦІЯ».
            Підходить для товарів зі знижкою або спеціальною пропозицією.
            """));

        _templates.Add(new TemplateInfo(
            "Мінімалістичний цінник",
            "MinimalPriceTag.dotx",
            """
            Простий шаблон без зайвих деталей.
            Основний акцент зроблено на назві товару та ціні.
            Підходить для швидкого друку цінників у магазині.
            """));
    }

    private void InitializeComponent()
    {
        Text = "ЛР26 — Цінник на товар у магазині";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(1180, 720);
        Size = new Size(1250, 760);

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Padding = new Padding(10)
        };

        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52));

        root.Controls.Add(CreateDataBlock(), 0, 0);
        root.Controls.Add(CreateTemplateBlock(), 1, 0);

        Controls.Add(root);
    }

    private Control CreateDataBlock()
    {
        var group = new GroupBox
        {
            Text = "Дані для цінника",
            Dock = DockStyle.Fill,
            Padding = new Padding(10)
        };

        var panel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 13
        };

        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
        panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

        txtStore = CreateTextBox();
        txtAddress = CreateTextBox();
        txtProduct = CreateTextBox();
        txtSku = CreateTextBox();
        txtUnit = CreateTextBox();
        txtPrice = CreateTextBox();
        cmbCurrency = CreateComboBox();
        dtValidUntil = new DateTimePicker
        {
            Dock = DockStyle.Fill,
            Format = DateTimePickerFormat.Short
        };
        txtNote = CreateTextBox();

        cmbCurrency.Items.AddRange(["грн", "USD", "EUR"]);
        cmbCurrency.SelectedIndex = 0;

        txtOutputPath = CreateTextBox();
        txtFind = CreateTextBox();
        txtReplace = CreateTextBox();

        AddField(panel, "Магазин*", txtStore, 0);
        AddField(panel, "Адреса", txtAddress, 1);
        AddField(panel, "Товар*", txtProduct, 2);
        AddField(panel, "Артикул", txtSku, 3);
        AddField(panel, "Одиниця", txtUnit, 4);
        AddField(panel, "Ціна*", txtPrice, 5);
        AddField(panel, "Валюта", cmbCurrency, 6);
        AddField(panel, "Діє до", dtValidUntil, 7);
        AddField(panel, "Примітка", txtNote, 8);
        AddField(panel, "Знайти", txtFind, 9);
        AddField(panel, "Замінити на", txtReplace, 10);

        var outputPanel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2
        };
        outputPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        outputPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        var btnChoosePath = CreateButton("Обрати...");
        btnChoosePath.Click += ChooseOutputPath_Click;

        outputPanel.Controls.Add(txtOutputPath, 0, 0);
        outputPanel.Controls.Add(btnChoosePath, 1, 0);

        AddField(panel, "Куди зберегти", outputPanel, 11);

        var buttonPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            FlowDirection = FlowDirection.LeftToRight
        };

        var btnCreate = CreateButton("Створити документ Word");
        btnCreate.Click += CreateDocument_Click;

        var btnClear = CreateButton("Очистити поля");
        btnClear.Click += (_, _) => ClearInputs();

        buttonPanel.Controls.Add(btnCreate);
        buttonPanel.Controls.Add(btnClear);

        panel.Controls.Add(buttonPanel, 1, 12);

        group.Controls.Add(panel);
        return group;
    }

    private Control CreateTemplateBlock()
    {
        var group = new GroupBox
        {
            Text = "Шаблони",
            Dock = DockStyle.Fill,
            Padding = new Padding(10)
        };

        var panel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            RowCount = 4,
            ColumnCount = 1
        };

        panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 130));
        panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        lstTemplates = new ListBox
        {
            Dock = DockStyle.Fill
        };
        lstTemplates.SelectedIndexChanged += (_, _) => RefreshTemplatePreview();

        rtbPreview = new RichTextBox
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            Font = new Font("Segoe UI", 10),
            BackColor = Color.White
        };

        var buttonPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true
        };

        var btnPreview = CreateButton("Переглянути шаблон у Word");
        btnPreview.Click += PreviewTemplate_Click;

        var btnOpenTemplatesFolder = CreateButton("Відкрити папку шаблонів");
        btnOpenTemplatesFolder.Click += (_, _) =>
        {
            Process.Start(new ProcessStartInfo(_templatesFolder)
            {
                UseShellExecute = true
            });
        };

        buttonPanel.Controls.Add(btnPreview);
        buttonPanel.Controls.Add(btnOpenTemplatesFolder);

        var info = new Label
        {
            Text = "ВИКОНАВ ПЄШКО ВЛАДИСЛАВ",
            Dock = DockStyle.Fill,
            AutoSize = true,
            Padding = new Padding(0, 8, 0, 0)
        };

        panel.Controls.Add(lstTemplates, 0, 0);
        panel.Controls.Add(rtbPreview, 0, 1);
        panel.Controls.Add(buttonPanel, 0, 2);
        panel.Controls.Add(info, 0, 3);

        group.Controls.Add(panel);
        return group;
    }

    private void FillDemoData()
    {
        txtStore.Text = "Магазин «ТехноСвіт»";
        txtAddress.Text = "м. Полтава, вул. Центральна, 15";
        txtProduct.Text = "Комп'ютерна миша Logitech M185";
        txtSku.Text = "SKU-10025";
        txtUnit.Text = "1 шт.";
        txtPrice.Text = "499,00";
        cmbCurrency.SelectedItem = "грн";
        dtValidUntil.Value = DateTime.Today.AddDays(14);
        txtNote.Text = "Гарантія 12 місяців";

        txtOutputPath.Text = Path.Combine(_outputFolder, "LR26.docx");

        txtFind.Text = "";
        txtReplace.Text = "";
    }

    private void LoadTemplateList()
    {
        lstTemplates.DataSource = null;
        lstTemplates.DisplayMember = nameof(TemplateInfo.DisplayName);
        lstTemplates.DataSource = _templates;

        if (lstTemplates.Items.Count > 0)
        {
            lstTemplates.SelectedIndex = 0;
        }
    }

    private void RefreshTemplatePreview()
    {
        if (lstTemplates.SelectedItem is not TemplateInfo template)
        {
            rtbPreview.Clear();
            return;
        }

        string path = GetTemplatePath(template);

        rtbPreview.Text =
            $"Назва шаблону: {template.DisplayName}\n\n" +
            $"{template.Description}\n\n" +
            $"Файл шаблону:\n{path}\n\n" +
            "Поля, які автоматично замінюються в документі:\n" +
            "[STORE] — назва магазину\n" +
            "[ADDRESS] — адреса магазину\n" +
            "[PRODUCT] — назва товару\n" +
            "[SKU] — артикул\n" +
            "[UNIT] — одиниця виміру\n" +
            "[PRICE] — ціна\n" +
            "[CURRENCY] — валюта\n" +
            "[VALID_UNTIL] — дата дії цінника\n" +
            "[NOTE] — примітка";
    }
   

    private void ChooseOutputPath_Click(object? sender, EventArgs e)
    {
        using var dialog = new SaveFileDialog
        {
            Title = "Куди зберегти готовий документ",
            Filter = "Документ Word (*.docx)|*.docx",
            FileName = "Cinnik_LR26.docx"
        };

        if (dialog.ShowDialog() == DialogResult.OK)
        {
            txtOutputPath.Text = dialog.FileName;
        }
    }

    private void PreviewTemplate_Click(object? sender, EventArgs e)
    {
        if (lstTemplates.SelectedItem is not TemplateInfo template)
        {
            MessageBox.Show("Оберіть шаблон.", "Перегляд", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        string path = GetTemplatePath(template);

        if (!File.Exists(path))
        {
            MessageBox.Show(
                "Файл шаблону не знайдено.\n\n" +
                "Створи його вручну у Word і збережи сюди:\n" + path,
                "Перегляд",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);

            return;
        }

        Word.Application? word = null;
        Word.Document? doc = null;

        try
        {
            word = new Word.Application
            {
                Visible = true
            };

            doc = word.Documents.Open(
                FileName: path,
                ReadOnly: true);

            word.Activate();

            ReleaseCom(doc);
            ReleaseCom(word);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Не вдалося відкрити шаблон у Word:\n" + ex.Message,
                "Помилка",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void CreateDocument_Click(object? sender, EventArgs e)
    {
        if (!ValidateInput()) return;

        if (lstTemplates.SelectedItem is not TemplateInfo template)
        {
            MessageBox.Show("Оберіть шаблон.", "Помилка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        string templatePath = GetTemplatePath(template);

        if (!File.Exists(templatePath))
        {
            MessageBox.Show(
                "Шаблон Word не знайдено.\n\n" +
                "Створи шаблон вручну і збережи його сюди:\n" + templatePath,
                "Помилка",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);

            return;
        }

        string outputPath = txtOutputPath.Text.Trim();

        if (string.IsNullOrWhiteSpace(outputPath))
        {
            MessageBox.Show("Оберіть шлях для збереження документа.", "Помилка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        if (!outputPath.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
        {
            outputPath += ".docx";
        }

        string? directory = Path.GetDirectoryName(outputPath);
        if (string.IsNullOrWhiteSpace(directory) || !Directory.Exists(directory))
        {
            MessageBox.Show("Папка для збереження не існує.", "Помилка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        Word.Application? word = null;
        Word.Document? doc = null;

        try
        {
            word = new Word.Application
            {
                Visible = false,
                DisplayAlerts = Word.WdAlertLevel.wdAlertsNone
            };

            doc = word.Documents.Add(
                Template: templatePath,
                NewTemplate: false,
                DocumentType: 0,
                Visible: false);

            string price = FormatPrice(txtPrice.Text);

            var replacements = new Dictionary<string, string>
            {
                ["[STORE]"] = txtStore.Text.Trim(),
                ["[ADDRESS]"] = txtAddress.Text.Trim(),
                ["[PRODUCT]"] = txtProduct.Text.Trim(),
                ["[SKU]"] = txtSku.Text.Trim(),
                ["[UNIT]"] = txtUnit.Text.Trim(),
                ["[PRICE]"] = price,
                ["[CURRENCY]"] = cmbCurrency.Text,
                ["[VALID_UNTIL]"] = dtValidUntil.Value.ToShortDateString(),
                ["[NOTE]"] = txtNote.Text.Trim()
            };

            foreach (var item in replacements)
            {
                ReplaceAll(doc, item.Key, item.Value);
            }

            if (!string.IsNullOrWhiteSpace(txtFind.Text))
            {
                ReplaceAll(doc, txtFind.Text.Trim(), txtReplace.Text.Trim());
            }

            doc.SaveAs2(
                FileName: outputPath,
                FileFormat: Word.WdSaveFormat.wdFormatXMLDocument);

            CloseDocument(doc);
            doc = null;

            MessageBox.Show(
                "Документ успішно створено:\n" + outputPath,
                "Готово",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);

            DialogResult openResult = MessageBox.Show(
                "Відкрити створений документ?",
                "Відкрити",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (openResult == DialogResult.Yes)
            {
                Process.Start(new ProcessStartInfo(outputPath)
                {
                    UseShellExecute = true
                });
            }
        }
        catch (COMException)
        {
            MessageBox.Show(
                "Не вдалося створити документ через Microsoft Word COM.\n\n" +
                "Перевірте, що Microsoft Word встановлено і не заблоковано системою.",
                "Помилка Word COM",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "Помилка створення документа:\n" + ex.Message,
                "Помилка",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
        finally
        {
            CloseDocument(doc);
            QuitWord(word);
        }
    }

    private bool ValidateInput()
    {
        if (string.IsNullOrWhiteSpace(txtStore.Text))
        {
            ShowRequired(txtStore, "Магазин");
            return false;
        }

        if (string.IsNullOrWhiteSpace(txtProduct.Text))
        {
            ShowRequired(txtProduct, "Товар");
            return false;
        }

        if (string.IsNullOrWhiteSpace(txtPrice.Text))
        {
            ShowRequired(txtPrice, "Ціна");
            return false;
        }

        try
        {
            _ = FormatPrice(txtPrice.Text);
        }
        catch
        {
            MessageBox.Show(
                "Ціну потрібно ввести числом. Наприклад: 499,00",
                "Помилка",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);

            txtPrice.Focus();
            return false;
        }

        return true;
    }

    private static void ShowRequired(Control control, string fieldName)
    {
        MessageBox.Show(
            $"Заповніть поле: {fieldName}.",
            "Перевірка даних",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning);

        control.Focus();
    }

    private static string FormatPrice(string source)
    {
        string normalized = source.Trim().Replace(',', '.');

        if (!decimal.TryParse(
                normalized,
                NumberStyles.Number,
                CultureInfo.InvariantCulture,
                out decimal price))
        {
            throw new FormatException("Неправильний формат ціни.");
        }

        return price.ToString("0.00", CultureInfo.InvariantCulture).Replace('.', ',');
    }

    private static void ReplaceAll(Word.Document doc, string findText, string replaceText)
    {
        Word.Range? range = null;
        Word.Find? find = null;

        try
        {
            range = doc.Content;
            find = range.Find;

            find.ClearFormatting();
            find.Replacement.ClearFormatting();

            find.Text = findText;
            find.Replacement.Text = replaceText;
            find.Forward = true;
            find.Wrap = Word.WdFindWrap.wdFindContinue;
            find.Format = false;
            find.MatchCase = false;
            find.MatchWholeWord = false;
            find.MatchWildcards = false;

            find.Execute(Replace: Word.WdReplace.wdReplaceAll);
        }
        finally
        {
            ReleaseCom(find);
            ReleaseCom(range);
        }
    }

    private string GetTemplatePath(TemplateInfo template)
    {
        return Path.Combine(_templatesFolder, template.FileName);
    }

    private void ClearInputs()
    {
        txtStore.Clear();
        txtAddress.Clear();
        txtProduct.Clear();
        txtSku.Clear();
        txtUnit.Clear();
        txtPrice.Clear();
        txtNote.Clear();
        txtFind.Clear();
        txtReplace.Clear();

        cmbCurrency.SelectedIndex = 0;
        dtValidUntil.Value = DateTime.Today;

        txtStore.Focus();
    }

    private static TextBox CreateTextBox()
    {
        return new TextBox
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(3, 5, 3, 5)
        };
    }

    private static ComboBox CreateComboBox()
    {
        return new ComboBox
        {
            Dock = DockStyle.Fill,
            DropDownStyle = ComboBoxStyle.DropDownList,
            Margin = new Padding(3, 5, 3, 5)
        };
    }

    private static Button CreateButton(string text)
    {
        return new Button
        {
            Text = text,
            AutoSize = true,
            Height = 32,
            Margin = new Padding(4)
        };
    }

    private static void AddField(TableLayoutPanel panel, string labelText, Control control, int row)
    {
        var label = new Label
        {
            Text = labelText,
            AutoSize = true,
            Anchor = AnchorStyles.Left,
            Padding = new Padding(0, 8, 0, 0)
        };

        control.Dock = DockStyle.Fill;

        panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        panel.Controls.Add(label, 0, row);
        panel.Controls.Add(control, 1, row);
    }

    private static void CloseDocument(Word.Document? doc)
    {
        if (doc is null) return;

        try
        {
            doc.Close(SaveChanges: Word.WdSaveOptions.wdDoNotSaveChanges);
        }
        catch
        {
            // Якщо Word уже закрив документ, нічого не робимо.
        }
        finally
        {
            ReleaseCom(doc);
        }
    }

    private static void QuitWord(Word.Application? word)
    {
        if (word is null) return;

        try
        {
            word.Quit(SaveChanges: Word.WdSaveOptions.wdDoNotSaveChanges);
        }
        catch
        {
            // Якщо Word уже закритий, нічого не робимо.
        }
        finally
        {
            ReleaseCom(word);
        }
    }

    private static void ReleaseCom(object? comObject)
    {
        if (comObject is null) return;

        try
        {
            if (Marshal.IsComObject(comObject))
            {
                Marshal.ReleaseComObject(comObject);
            }
        }
        catch
        {
            // Безпечне звільнення COM-об'єктів.
        }
    }
}

public sealed class TemplateInfo
{
    public TemplateInfo(string displayName, string fileName, string description)
    {
        DisplayName = displayName;
        FileName = fileName;
        Description = description;
    }

    public string DisplayName { get; }
    public string FileName { get; }
    public string Description { get; }

    public override string ToString()
    {
        return DisplayName;
    }
}