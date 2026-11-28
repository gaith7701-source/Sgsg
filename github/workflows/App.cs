using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Microsoft.Maui.Controls.Shapes;

namespace StudentResults;

// ============================================================
//  الإعدادات والألوان
// ============================================================
public static class Theme
{
    // الكلمة اللي تظهر في شاشة البداية — غيّرها من هنا فقط
    public const string SplashWord = "powered by gaith";

    public const double PassMark = 60; // الناجح: العلامة >= 60

    public static readonly Color Bg = Color.FromArgb("#F5F8FC");
    public static readonly Color Primary = Color.FromArgb("#4F8FD6");
    public static readonly Color PrimaryDark = Color.FromArgb("#2F6DB5");
    public static readonly Color PrimaryLight = Color.FromArgb("#E6F0FB");
    public static readonly Color Accent = Color.FromArgb("#9CC5F0");
    public static readonly Color Text = Color.FromArgb("#243447");
    public static readonly Color Muted = Color.FromArgb("#8795A6");
    public static readonly Color Line = Color.FromArgb("#E3EAF2");
    public static readonly Color Pass = Color.FromArgb("#2E9E5B");
    public static readonly Color PassBg = Color.FromArgb("#E3F5EA");
    public static readonly Color Fail = Color.FromArgb("#D65A55");
    public static readonly Color FailBg = Color.FromArgb("#FCE9E8");
}

public record Student(string Id, string Name, double Score);

// ============================================================
//  نقطة البداية
// ============================================================
public static class MauiProgram
{
    public static MauiApp CreateMauiApp()
    {
        var builder = MauiApp.CreateBuilder();
        builder.UseMauiApp<App>();
        return builder.Build();
    }
}

public class App : Application
{
    public App()
    {
        MainPage = new SplashPage();
    }
}

// ============================================================
//  البيانات: قراءة ملف الإكسل + البحث
// ============================================================
public static class Data
{
    public static List<Student> Students { get; private set; } = new();
    public static event Action? Changed;

    static string LocalPath => System.IO.Path.Combine(FileSystem.AppDataDirectory, "students.xlsx");

    public static async Task LoadAsync()
    {
        var list = new List<Student>();

        // 1) الملف الذي استوردته أنت من الهاتف (إن وُجد)
        try
        {
            if (File.Exists(LocalPath))
                list = ParseXlsx(new MemoryStream(await File.ReadAllBytesAsync(LocalPath)));
        }
        catch { }

        // 2) الملف المرفق داخل التطبيق
        if (list.Count == 0)
        {
            try
            {
                using var pkg = await FileSystem.OpenAppPackageFileAsync("students.xlsx");
                var ms = new MemoryStream();
                await pkg.CopyToAsync(ms);
                ms.Position = 0;
                list = ParseXlsx(ms);
            }
            catch { }
        }

        Students = list;
        Changed?.Invoke();
    }

    // يستورد ملف إكسل جديد ويحفظه؛ يرجع عدد الطلاب
    public static int Import(byte[] bytes)
    {
        var list = ParseXlsx(new MemoryStream(bytes));
        if (list.Count == 0) return 0;
        File.WriteAllBytes(LocalPath, bytes);
        Students = list;
        Changed?.Invoke();
        return list.Count;
    }

    // ---------- قراءة xlsx بدون أي مكتبة خارجية ----------
    public static List<Student> ParseXlsx(Stream stream)
    {
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        using var zip = new ZipArchive(stream, ZipArchiveMode.Read);

        var shared = new List<string>();
        var ssEntry = zip.GetEntry("xl/sharedStrings.xml");
        if (ssEntry != null)
        {
            using var s = ssEntry.Open();
            foreach (var si in XDocument.Load(s).Root!.Elements(ns + "si"))
                shared.Add(string.Concat(si.Descendants(ns + "t").Select(t => t.Value)));
        }

        var entry = zip.GetEntry("xl/worksheets/sheet1.xml")
                    ?? throw new InvalidDataException("sheet not found");
        XDocument sheet;
        using (var s = entry.Open()) sheet = XDocument.Load(s);

        var result = new List<Student>();
        foreach (var row in sheet.Descendants(ns + "row"))
        {
            var cells = new Dictionary<int, string>();
            foreach (var c in row.Elements(ns + "c"))
            {
                int col = ColIndex((string?)c.Attribute("r") ?? "");
                string type = (string?)c.Attribute("t") ?? "";
                string val;
                if (type == "inlineStr")
                {
                    val = string.Concat(c.Descendants(ns + "t").Select(t => t.Value));
                }
                else
                {
                    val = (string?)c.Element(ns + "v") ?? "";
                    if (type == "s" && int.TryParse(val, out int idx) && idx >= 0 && idx < shared.Count)
                        val = shared[idx];
                }
                cells[col] = val.Trim();
            }

            string id = cells.GetValueOrDefault(2, "");     // العمود B: رقم الاكتتاب
            string name = cells.GetValueOrDefault(3, "");   // العمود C: اسم الطالب
            string sc = cells.GetValueOrDefault(4, "");     // العمود D: العلامة
            if (id == "" || name == "") continue;
            if (!double.TryParse(sc, NumberStyles.Float, CultureInfo.InvariantCulture, out double score)) continue;
            if (id.All(char.IsDigit) && id.Length < 3) id = id.PadLeft(3, '0');
            result.Add(new Student(id, name, score));
        }
        return result;
    }

    static int ColIndex(string cellRef)
    {
        int n = 0;
        foreach (char ch in cellRef)
        {
            if (ch < 'A' || ch > 'Z') break;
            n = n * 26 + (ch - 'A' + 1);
        }
        return n;
    }

    // ---------- البحث ----------
    public static List<Student> Find(string q)
    {
        if (q.All(char.IsDigit))
        {
            string qid = q.TrimStart('0');
            var byId = Students.Where(s => s.Id.TrimStart('0') == qid).ToList();
            if (byId.Count > 0) return byId;
        }

        var words = q.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        return Students.Where(s =>
        {
            string n = Normalize(s.Name);
            return words.All(w => n.Contains(w));
        }).ToList();
    }

    // توحيد النص: يشيل التشكيل والتطويل ويوحّد الهمزات والتاء المربوطة والأرقام العربية
    public static string Normalize(string input)
    {
        var sb = new StringBuilder();
        foreach (char c0 in input.Trim())
        {
            char c = c0;
            if (c >= '\u064B' && c <= '\u065F') continue;
            if (c == '\u0640') continue;
            if (c == 'أ' || c == 'إ' || c == 'آ') c = 'ا';
            if (c == 'ة') c = 'ه';
            if (c == 'ى') c = 'ي';
            if (c >= '\u0660' && c <= '\u0669') c = (char)('0' + (c - '\u0660'));
            sb.Append(char.ToLowerInvariant(c));
        }
        return string.Join(" ", sb.ToString().Split(' ', StringSplitOptions.RemoveEmptyEntries));
    }
}

// ============================================================
//  عناصر واجهة مشتركة
// ============================================================
static class UI
{
    public static Label Text(string text, double size, Color color, bool bold = false, TextAlignment align = TextAlignment.Start)
        => new Label
        {
            Text = text,
            FontSize = size,
            TextColor = color,
            FontAttributes = bold ? FontAttributes.Bold : FontAttributes.None,
            HorizontalTextAlignment = align
        };

    public static Label Title(string text)
        => Text(text, 26, Theme.PrimaryDark, true);

    public static Border Card(View content, Thickness? padding = null)
        => new Border
        {
            Content = content,
            BackgroundColor = Colors.White,
            Stroke = Theme.Line,
            StrokeThickness = 1,
            StrokeShape = new RoundRectangle { CornerRadius = new CornerRadius(16) },
            Padding = padding ?? new Thickness(16),
            Shadow = new Shadow { Brush = Brush.Black, Opacity = 0.06f, Radius = 8, Offset = new Point(0, 2) }
        };

    public static string Num(double v) => v.ToString("0.##", CultureInfo.InvariantCulture);

    // بطاقة نتيجة طالب
    public static View StudentCard(Student s)
    {
        bool pass = s.Score >= Theme.PassMark;
        Color main = pass ? Theme.Pass : Theme.Fail;

        var info = new VerticalStackLayout
        {
            Spacing = 4,
            Children =
            {
                Text(s.Name, 19, Theme.Text, true),
                Text("رقم الاكتتاب: " + s.Id, 14, Theme.Muted),
                Text(Num(s.Score), 30, main, true)
            }
        };

        var badge = new Border
        {
            BackgroundColor = pass ? Theme.PassBg : Theme.FailBg,
            Stroke = Colors.Transparent,
            StrokeShape = new RoundRectangle { CornerRadius = new CornerRadius(12) },
            Padding = new Thickness(18, 10),
            VerticalOptions = LayoutOptions.Center,
            Content = Text(pass ? "ناجح" : "راسب", 18, main, true)
        };

        var grid = new Grid
        {
            ColumnSpacing = 12,
            ColumnDefinitions =
            {
                new ColumnDefinition(GridLength.Star),
                new ColumnDefinition(GridLength.Auto)
            }
        };
        grid.Add(info, 0, 0);
        grid.Add(badge, 1, 0);
        return Card(grid);
    }
}

// ============================================================
//  شاشة البداية
// ============================================================
public class SplashPage : ContentPage
{
    readonly Label _word;
    readonly BoxView _line;

    public SplashPage()
    {
        BackgroundColor = Theme.Bg;

        _word = new Label
        {
            Text = Theme.SplashWord,
            FontSize = 30,
            FontAttributes = FontAttributes.Bold,
            TextColor = Theme.PrimaryDark,
            CharacterSpacing = 2,
            HorizontalOptions = LayoutOptions.Center,
            Opacity = 0
        };
        _line = new BoxView
        {
            HeightRequest = 4,
            WidthRequest = 64,
            CornerRadius = 2,
            Color = Theme.Accent,
            HorizontalOptions = LayoutOptions.Center,
            Opacity = 0
        };

        Content = new VerticalStackLayout
        {
            VerticalOptions = LayoutOptions.Center,
            Spacing = 16,
            Children = { _word, _line }
        };
    }

    protected override async void OnAppearing()
    {
        base.OnAppearing();
        var load = Data.LoadAsync();
        await Task.WhenAll(_word.FadeTo(1, 900), _line.FadeTo(1, 900));
        await Task.Delay(1100);
        await load;
        Application.Current!.MainPage = new MainPage();
    }
}

// ============================================================
//  الصفحة الرئيسية: تبويبان (بحث / إحصائيات)
// ============================================================
public class MainPage : ContentPage
{
    readonly ContentView _host = new();
    readonly SearchView _search = new();
    readonly StatsView _stats = new();
    readonly Button _tabSearch;
    readonly Button _tabStats;

    public MainPage()
    {
        BackgroundColor = Theme.Bg;
        FlowDirection = FlowDirection.RightToLeft;

        _tabSearch = MakeTab("🔍  البحث");
        _tabStats = MakeTab("📊  الإحصائيات");
        _tabSearch.Clicked += (_, _) => Select(true);
        _tabStats.Clicked += (_, _) => Select(false);

        var bar = new Grid
        {
            BackgroundColor = Colors.White,
            ColumnDefinitions =
            {
                new ColumnDefinition(GridLength.Star),
                new ColumnDefinition(GridLength.Star)
            }
        };
        bar.Add(_tabSearch, 0, 0);
        bar.Add(_tabStats, 1, 0);

        var root = new Grid
        {
            RowDefinitions =
            {
                new RowDefinition(GridLength.Star),
                new RowDefinition(GridLength.Auto)
            }
        };
        root.Add(_host, 0, 0);
        root.Add(new BoxView { HeightRequest = 1, Color = Theme.Line, VerticalOptions = LayoutOptions.Start }, 0, 1);
        root.Add(bar, 0, 1);
        Content = root;

        Select(true);
    }

    static Button MakeTab(string text) => new Button
    {
        Text = text,
        FontSize = 15,
        BackgroundColor = Colors.Transparent,
        CornerRadius = 0,
        HeightRequest = 58
    };

    void Select(bool search)
    {
        _host.Content = search ? _search : _stats;
        _tabSearch.TextColor = search ? Theme.Primary : Theme.Muted;
        _tabStats.TextColor = search ? Theme.Muted : Theme.Primary;
        _tabSearch.FontAttributes = search ? FontAttributes.Bold : FontAttributes.None;
        _tabStats.FontAttributes = search ? FontAttributes.None : FontAttributes.Bold;
    }
}

// ============================================================
//  تبويب البحث
// ============================================================
class SearchView : ContentView
{
    readonly Entry _entry;
    readonly Label _hint;
    readonly VerticalStackLayout _list;

    public SearchView()
    {
        _entry = new Entry
        {
            Placeholder = "اكتب اسم الطالب أو رقم الاكتتاب",
            PlaceholderColor = Theme.Muted,
            TextColor = Theme.Text,
            FontSize = 17,
            ReturnType = ReturnType.Search,
            ClearButtonVisibility = ClearButtonVisibility.WhileEditing,
            BackgroundColor = Colors.Transparent
        };
        _entry.TextChanged += (_, _) => Refresh();
        _entry.Completed += (_, _) => Refresh();

        var box = new Border
        {
            Content = _entry,
            BackgroundColor = Colors.White,
            Stroke = Theme.Accent,
            StrokeThickness = 1.5,
            StrokeShape = new RoundRectangle { CornerRadius = new CornerRadius(14) },
            Padding = new Thickness(14, 2)
        };

        _hint = UI.Text("", 15, Theme.Muted, false, TextAlignment.Center);
        _list = new VerticalStackLayout { Spacing = 12 };

        var header = new VerticalStackLayout
        {
            Spacing = 14,
            Padding = new Thickness(18, 18, 18, 6),
            Children = { UI.Title("نتيجة الطالب"), box, _hint }
        };

        var grid = new Grid
        {
            RowDefinitions =
            {
                new RowDefinition(GridLength.Auto),
                new RowDefinition(GridLength.Star)
            }
        };
        grid.Add(header, 0, 0);
        grid.Add(new ScrollView
        {
            Content = new VerticalStackLayout
            {
                Padding = new Thickness(18, 6, 18, 20),
                Children = { _list }
            }
        }, 0, 1);
        Content = grid;

        Data.Changed += () => MainThread.BeginInvokeOnMainThread(Refresh);
        Refresh();
    }

    void Refresh()
    {
        _list.Children.Clear();
        string q = Data.Normalize(_entry.Text ?? "");

        if (q == "")
        {
            _hint.Text = Data.Students.Count > 0
                ? "عدد الطلاب في الملف: " + Data.Students.Count
                : "لا توجد بيانات — حدّث الملف من تبويب الإحصائيات";
            return;
        }

        var found = Data.Find(q);
        if (found.Count == 0)
        {
            _hint.Text = "لا يوجد طالب بهذا الاسم أو الرقم";
            return;
        }

        _hint.Text = found.Count == 1 ? "" : "عدد النتائج: " + found.Count;
        foreach (var s in found) _list.Children.Add(UI.StudentCard(s));
    }
}

// ============================================================
//  تبويب الإحصائيات
// ============================================================
class StatsView : ContentView
{
    readonly VerticalStackLayout _body = new()
    {
        Spacing = 14,
        Padding = new Thickness(18, 18, 18, 24)
    };

    public StatsView()
    {
        Content = new ScrollView { Content = _body };
        Data.Changed += () => MainThread.BeginInvokeOnMainThread(Build);
        Build();
    }

    void Build()
    {
        _body.Children.Clear();
        _body.Children.Add(UI.Title("الإحصائيات"));

        var st = Data.Students;
        int n = st.Count;
        if (n == 0)
        {
            _body.Children.Add(UI.Text("لا توجد بيانات. حدّث البيانات من ملف إكسل.", 15, Theme.Muted));
            _body.Children.Add(ImportButton());
            return;
        }

        int pass = st.Count(s => s.Score >= Theme.PassMark);
        int fail = n - pass;
        double rate = pass * 100.0 / n;
        double avg = st.Average(s => s.Score);
        var hi = st.MaxBy(s => s.Score)!;
        var lo = st.MinBy(s => s.Score)!;

        // ثلاث بطاقات صغيرة
        var row = new Grid
        {
            ColumnSpacing = 12,
            ColumnDefinitions =
            {
                new ColumnDefinition(GridLength.Star),
                new ColumnDefinition(GridLength.Star),
                new ColumnDefinition(GridLength.Star)
            }
        };
        row.Add(Mini("عدد الطلاب", n.ToString(), Theme.PrimaryDark), 0, 0);
        row.Add(Mini("الناجحون", pass.ToString(), Theme.Pass), 1, 0);
        row.Add(Mini("الراسبون", fail.ToString(), Theme.Fail), 2, 0);
        _body.Children.Add(row);

        // نسبة النجاح
        _body.Children.Add(UI.Card(new VerticalStackLayout
        {
            Spacing = 10,
            Children =
            {
                UI.Text("نسبة النجاح", 15, Theme.Muted),
                UI.Text(rate.ToString("0.#", CultureInfo.InvariantCulture) + "%", 32, Theme.Pass, true),
                new ProgressBar { Progress = pass / (double)n, ProgressColor = Theme.Pass }
            }
        }));

        // المعدل + الأعلى + الأدنى
        _body.Children.Add(Info("المعدل العام", UI.Num(avg), "", Theme.PrimaryDark));
        _body.Children.Add(Info("أعلى علامة", UI.Num(hi.Score), hi.Name, Theme.Pass));
        _body.Children.Add(Info("أدنى علامة", UI.Num(lo.Score), lo.Name, Theme.Fail));

        _body.Children.Add(ImportButton());
    }

    static View Mini(string title, string value, Color color) => UI.Card(
        new VerticalStackLayout
        {
            Spacing = 4,
            Children =
            {
                UI.Text(value, 28, color, true, TextAlignment.Center),
                UI.Text(title, 13, Theme.Muted, false, TextAlignment.Center)
            }
        }, new Thickness(8, 16));

    static View Info(string title, string value, string sub, Color color)
    {
        var left = new VerticalStackLayout { Spacing = 2 };
        left.Children.Add(UI.Text(title, 15, Theme.Muted));
        if (sub != "") left.Children.Add(UI.Text(sub, 16, Theme.Text, true));

        var grid = new Grid
        {
            ColumnDefinitions =
            {
                new ColumnDefinition(GridLength.Star),
                new ColumnDefinition(GridLength.Auto)
            }
        };
        grid.Add(left, 0, 0);
        var val = UI.Text(value, 30, color, true);
        val.VerticalOptions = LayoutOptions.Center;
        grid.Add(val, 1, 0);
        return UI.Card(grid);
    }

    View ImportButton()
    {
        var btn = new Button
        {
            Text = "📥  تحديث البيانات من ملف إكسل",
            FontSize = 15,
            TextColor = Theme.PrimaryDark,
            BackgroundColor = Theme.PrimaryLight,
            CornerRadius = 14,
            HeightRequest = 52,
            Margin = new Thickness(0, 6, 0, 0)
        };
        btn.Clicked += async (_, _) => await ImportAsync();
        return btn;
    }

    static async Task ImportAsync()
    {
        var page = Application.Current!.MainPage!;
        try
        {
            var types = new FilePickerFileType(new Dictionary<DevicePlatform, IEnumerable<string>>
            {
                { DevicePlatform.Android, new[]
                    {
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        "application/octet-stream"
                    } }
            });

            var file = await FilePicker.Default.PickAsync(new PickOptions
            {
                PickerTitle = "اختر ملف الإكسل",
                FileTypes = types
            });
            if (file == null) return;

            using var src = await file.OpenReadAsync();
            using var ms = new MemoryStream();
            await src.CopyToAsync(ms);

            int count = Data.Import(ms.ToArray());
            if (count == 0)
                await page.DisplayAlert("تنبيه", "لم أجد بيانات طلاب في الملف.\nتأكد أن الأعمدة: رقم الاكتتاب، الاسم، العلامة.", "حسناً");
            else
                await page.DisplayAlert("تم", "تم تحميل " + count + " طالب.", "حسناً");
        }
        catch (Exception ex)
        {
            await page.DisplayAlert("خطأ", "تعذّر قراءة الملف:\n" + ex.Message, "حسناً");
        }
    }
}
