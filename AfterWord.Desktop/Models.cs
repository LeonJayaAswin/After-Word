namespace AfterWord;

public sealed class Manuscript
{
    public string Title { get; set; } = "Untitled Manuscript";
    public string Mode { get; set; } = "Novel";
    public int DailyGoal { get; set; } = 500;
    public List<Chapter> Chapters { get; set; } = [new Chapter { Title = "Chapter One" }];
    public string HeaderText { get; set; } = "{chapter}";
    public string FooterText { get; set; } = "";
    public string PageNumberPlacement { get; set; } = "Footer right";
    public string PaperSize { get; set; } = "A4";
    public string PageTheme { get; set; } = "Dark";
    public string Notes { get; set; } = "";
    public int ActiveChapter { get; set; }
    public int TodayWords { get; set; }
    public DateTime GoalDate { get; set; } = DateTime.Today;
    public double EditorFontSize { get; set; } = 17;
    public string EditorFontFamily { get; set; } = "Cascadia Mono";
    public int EditorTone { get; set; }
    public int LineSpacing { get; set; } = 1;
    public string? SourceFilePath { get; set; }
    public DateTime UpdatedAt { get; set; } = DateTime.Now;
}

public sealed class Chapter
{
    [System.Text.Json.Serialization.JsonIgnore]
    public int DisplayNumber { get; set; }
    public Guid Id { get; set; } = Guid.NewGuid();
    public string Title { get; set; } = "Untitled Chapter";
    public string Text { get; set; } = "";
    public List<string> Pages { get; set; } = [];
    public List<int> PageBreakOffsets { get; set; } = [];
    public List<string> PageMarkup { get; set; } = [];
}

public sealed class Revision
{
    public DateTime SavedAt { get; set; }
    public Manuscript Snapshot { get; set; } = new();
}
