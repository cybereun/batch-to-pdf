using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.Win32;

namespace Paperflow;

public partial class MainWindow : Window
{
    private readonly ObservableCollection<QueueFile> files = [];
    private readonly string settingsPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Paperflow", "settings.json");
    private string folder = "";
    private bool running;
    private bool ready;

    public MainWindow()
    {
        InitializeComponent();
        Queue.ItemsSource = files;
        StateChanged += (_, _) => MaximizeGlyph.Data = (Geometry)FindResource(
            WindowState == WindowState.Maximized ? "RestoreIcon" : "MaxIcon");

        var settings = ReadSettings();
        string documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        folder = Directory.Exists(settings.Folder) ? settings.Folder
            : Directory.Exists(documents) ? documents : Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        OpenAfterConversion.IsChecked = settings.OpenAfterConversion;
        ready = true;
        RefreshFolder();
        RefreshQueue();

        string[] arguments = Environment.GetCommandLineArgs()[1..];
        if (arguments.Length > 0)
            AddFiles(arguments);
    }

    private void AddFiles_Click(object sender, RoutedEventArgs e) => BrowseFiles();

    private void BrowseFiles()
    {
        if (running)
            return;

        var dialog = new OpenFileDialog
        {
            Title = "PDF로 변환할 문서 선택",
            Filter = PdfConverter.FileFilter,
            Multiselect = true,
            CheckFileExists = true
        };
        if (dialog.ShowDialog(this) == true)
            AddFiles(dialog.FileNames);
    }

    private void AddFiles(IEnumerable<string> paths)
    {
        var known = files.Select(file => file.InputPath).ToHashSet(StringComparer.OrdinalIgnoreCase);
        int added = 0, skipped = 0, duplicate = 0;
        foreach (string path in paths)
        {
            if (!Path.IsPathFullyQualified(path) || PdfConverter.KindFor(path) is not { } kind || !File.Exists(path))
            {
                skipped++;
                continue;
            }

            string fullPath = Path.GetFullPath(path);
            if (!known.Add(fullPath))
            {
                duplicate++;
                continue;
            }

            files.Add(new QueueFile(fullPath, kind));
            added++;
        }

        if (added > 0)
            ResetProgress();
        RefreshQueue();
        var notes = new List<string>();
        if (added > 0) notes.Add($"{added}개 파일을 추가했습니다.");
        if (duplicate > 0) notes.Add($"이미 추가된 파일 {duplicate}개는 건너뛰었습니다.");
        if (skipped > 0) notes.Add($"열 수 없거나 지원하지 않는 파일 {skipped}개는 건너뛰었습니다.");
        if (notes.Count > 0)
            SetProgressMessage(string.Join(" ", notes));
    }

    private void Files_DragOver(object sender, DragEventArgs e)
    {
        bool allowed = !running && e.Data.GetDataPresent(DataFormats.FileDrop);
        e.Effects = allowed ? DragDropEffects.Copy : DragDropEffects.None;
        SetDropAccent(allowed);
        e.Handled = true;
    }

    private void Files_DragLeave(object sender, DragEventArgs e) => SetDropAccent(false);

    private void Files_Drop(object sender, DragEventArgs e)
    {
        SetDropAccent(false);
        if (!running && e.Data.GetData(DataFormats.FileDrop) is string[] paths)
            AddFiles(paths);
        e.Handled = true;
    }

    private void SetDropAccent(bool active)
    {
        DropOutline.Stroke = active ? (Brush)FindResource("Green") : QueueFile.BrushFor("#AEC5B5");
        DropSurface.Background = active ? (Brush)FindResource("Soft") : QueueFile.BrushFor("#F7FAF6");
    }

    private void ChooseFolder_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFolderDialog
        {
            Title = "변환된 PDF를 저장할 폴더 선택",
            InitialDirectory = Directory.Exists(folder) ? folder : ""
        };
        if (dialog.ShowDialog(this) != true)
            return;
        folder = dialog.FolderName;
        RefreshFolder();
        SaveSettings();
    }

    private void RefreshFolder()
    {
        string name = new DirectoryInfo(folder).Name;
        OutputName.Text = name;
        OutputPath.Text = folder;
        OutputPath.ToolTip = folder;
        AutomationProperties.SetName(OutputPath, $"선택한 저장 경로 {folder}");
        OpenFolderButton.IsEnabled = Directory.Exists(folder);
    }

    private void OpenFolder_Click(object sender, RoutedEventArgs e) => OpenPath(folder, true);

    private void OpenPdf_Click(object sender, RoutedEventArgs e)
    {
        if ((sender as FrameworkElement)?.DataContext is QueueFile { OutputPath: { } path })
            OpenPath(path, false);
    }

    private void OpenPath(string path, bool isFolder)
    {
        if (!(isFolder ? Directory.Exists(path) : File.Exists(path)))
        {
            MessageBox.Show(this, "저장 위치에서 항목을 찾을 수 없습니다.", Title,
                MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        try { Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }); }
        catch (Win32Exception exception)
        {
            MessageBox.Show(this, exception.Message, "항목을 열 수 없습니다", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    private void RemoveFile_Click(object sender, RoutedEventArgs e)
    {
        if (running || (sender as FrameworkElement)?.DataContext is not QueueFile file)
            return;
        files.Remove(file);
        ResetProgress();
        RefreshQueue();
    }

    private void Clear_Click(object sender, RoutedEventArgs e)
    {
        if (running)
            return;
        files.Clear();
        ResetProgress();
        RefreshQueue();
    }

    private async void ConvertAll_Click(object sender, RoutedEventArgs e) =>
        await ConvertAsync(files.Where(file => file.CanConvert).ToArray());

    private async void ConvertFile_Click(object sender, RoutedEventArgs e)
    {
        if ((sender as FrameworkElement)?.DataContext is QueueFile { CanConvert: true } file)
            await ConvertAsync([file]);
    }

    private async Task ConvertAsync(QueueFile[] batch)
    {
        if (running || batch.Length == 0)
            return;

        running = true;
        RefreshQueue();
        int completed = 0, failed = 0;
        UpdateProgress(0, batch.Length);
        try
        {
            await PdfConverter.RunAsync(batch.Select(file => file.InputPath).ToArray(), folder,
                (index, output, error) => Dispatcher.Invoke(() =>
                {
                    var file = batch[index];
                    if (output is null && error is null)
                    {
                        file.SetStatus(FileStatus.Working);
                        SetProgressMessage(file.Kind == DocumentKind.Hangul
                            ? "한글 파일을 변환 중입니다. 접근 확인 창이 나타나면 확인해 주세요."
                            : $"{index + 1:N0}번째 파일을 변환 중입니다.");
                        return;
                    }

                    file.SetStatus(output is null ? FileStatus.Failed : FileStatus.Completed, output, error);
                    if (output is null)
                        failed++;
                    else
                        completed++;
                    UpdateProgress(completed + failed, batch.Length);
                }));
            SetProgressMessage(failed == 0
                ? $"{completed:N0}개 PDF를 저장했습니다."
                : $"완료 {completed:N0}개 · 실패 {failed:N0}개. 목록에서 실패 이유를 확인할 수 있습니다.");
        }
        catch (Exception exception)
        {
            string reason = PdfConverter.Explain(exception);
            foreach (var file in batch.Where(file => !file.IsCompleted))
                file.SetStatus(FileStatus.Failed, error: reason);
            UpdateProgress(batch.Length, batch.Length);
            SetProgressMessage(reason);
        }
        finally
        {
            running = false;
            RefreshQueue();
        }

        if (completed > 0 && OpenAfterConversion.IsChecked == true)
            OpenPath(folder, true);
    }

    private void RefreshQueue()
    {
        QueueCount.Text = $"{files.Count:N0}개";
        EmptyQueue.Visibility = files.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        Queue.Visibility = files.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
        Queue.Tag = !running;
        AddFilesButton.IsEnabled = !running;
        ClearButton.IsEnabled = !running && files.Count > 0;
        ChooseFolderButton.IsEnabled = !running;
        int pending = files.Count(file => file.CanConvert);
        ConvertButton.IsEnabled = !running && pending > 0;
        ConvertLabel.Text = running ? "변환 중…" : pending > 1 ? $"{pending:N0}개를 PDF로 변환" : "PDF로 변환";
        AutomationProperties.SetName(ConvertButton, ConvertLabel.Text);
    }

    private void UpdateProgress(int processed, int total)
    {
        BatchProgress.Maximum = Math.Max(1, total);
        BatchProgress.Value = processed;
        ProgressCount.Text = $"{processed:N0} / {total:N0}";
    }

    private void SetProgressMessage(string message)
    {
        ProgressMessage.Text = message;
        FrameworkElementAutomationPeer.FromElement(ProgressMessage)?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);
    }

    private void ResetProgress()
    {
        UpdateProgress(0, 0);
        SetProgressMessage(files.Count == 0 ? "파일을 추가하면 변환을 시작할 수 있어요."
            : files.Any(file => file.CanConvert) ? "파일을 선택하거나 한 번에 변환하세요." : "변환된 PDF를 목록에서 열 수 있습니다.");
    }

    private void Help_Click(object sender, RoutedEventArgs e) => ShowHelp();

    private void ShowHelp()
    {
        string[] formats = ["HWP, HWPX", "XLS, XLSX, XLSM, XLSB", "PPT, PPTX, PPTM, PPS, PPSX", "DOC, DOCX, DOCM, RTF"];
        var engines = Enum.GetValues<DocumentKind>().Select((kind, index) =>
            $"{formats[index]}  ·  {PdfConverter.EngineName(kind)}  ({(PdfConverter.IsInstalled(kind) ? "설치됨" : "설치 필요")})");
        MessageBox.Show(this,
            "파일을 추가하고 저장 폴더를 선택한 다음 PDF로 변환하세요. 한 파일만 변환하려면 목록에서 해당 파일의 ‘변환’을 누르세요.\n\n"
            + string.Join("\n", engines)
            + "\n\n한글에서 파일 접근을 묻는 창이 표시되면 내용을 확인해 주세요. 같은 이름의 PDF가 있으면 번호를 붙여 저장합니다.",
            $"{Title} 도움말", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void Window_KeyDown(object sender, KeyEventArgs e)
    {
        if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.O && !running)
        {
            e.Handled = true;
            BrowseFiles();
        }
        else if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.Enter && ConvertButton.IsEnabled)
        {
            e.Handled = true;
            ConvertAll_Click(sender, e);
        }
        else if (e.Key == Key.F1)
        {
            e.Handled = true;
            ShowHelp();
        }
    }

    private void Minimize_Click(object sender, RoutedEventArgs e) => WindowState = WindowState.Minimized;
    private void Maximize_Click(object sender, RoutedEventArgs e) =>
        WindowState = WindowState == WindowState.Maximized ? WindowState.Normal : WindowState.Maximized;
    private void Close_Click(object sender, RoutedEventArgs e) => Close();

    private void Window_Closing(object? sender, CancelEventArgs e)
    {
        if (!running)
            return;
        e.Cancel = true;
        MessageBox.Show(this, "변환이 끝난 뒤 창을 닫을 수 있습니다. 한글 또는 Office 확인 창이 열린 경우 내용을 확인해 주세요.",
            "변환 중", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void OpenAfterConversion_Changed(object sender, RoutedEventArgs e)
    {
        if (ready)
            SaveSettings();
    }

    private Settings ReadSettings()
    {
        try { return JsonSerializer.Deserialize<Settings>(File.ReadAllText(settingsPath)) ?? new(); }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or JsonException)
        {
            return new();
        }
    }

    private void SaveSettings()
    {
        string temporary = settingsPath + $".{Guid.NewGuid():N}.tmp";
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(settingsPath)!);
            File.WriteAllText(temporary, JsonSerializer.Serialize(new Settings(folder, OpenAfterConversion.IsChecked == true)));
            File.Move(temporary, settingsPath, overwrite: true);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            Debug.WriteLine(exception.Message);
        }
        finally
        {
            try { File.Delete(temporary); }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                Debug.WriteLine(exception.Message);
            }
        }
    }

    private sealed record Settings(string Folder = "", bool OpenAfterConversion = false);
}

internal enum FileStatus { Queued, Working, Completed, Failed }

internal sealed class QueueFile : INotifyPropertyChanged
{
    private FileStatus status;
    private string? error;
    private static readonly Brush Muted = BrushFor("#59665F");
    private static readonly Brush Green = BrushFor("#286248");
    private static readonly Brush Red = BrushFor("#9C3C2B");

    internal QueueFile(string path, DocumentKind kind)
    {
        InputPath = path;
        Name = Path.GetFileName(path);
        Extension = Path.GetExtension(path).TrimStart('.').ToUpperInvariant();
        Kind = kind;
        (TypeBackground, TypeForeground) = kind switch
        {
            DocumentKind.Hangul => (BrushFor("#E8EEF8"), BrushFor("#3B5880")),
            DocumentKind.Excel => (BrushFor("#E3F1E8"), Green),
            DocumentKind.PowerPoint => (BrushFor("#F8ECE4"), BrushFor("#8F4A29")),
            _ => (BrushFor("#EEEAF6"), BrushFor("#5F517E"))
        };
    }

    public string InputPath { get; }
    public string Name { get; }
    public string Extension { get; }
    internal DocumentKind Kind { get; }
    public Brush TypeBackground { get; }
    public Brush TypeForeground { get; }
    public string? OutputPath { get; private set; }
    public bool CanConvert => status is FileStatus.Queued or FileStatus.Failed;
    public bool IsCompleted => status == FileStatus.Completed;
    public string Detail => OutputPath is not null ? Path.GetFileName(OutputPath) : error ?? PdfConverter.EngineName(Kind);
    public string StatusLabel => status switch
    {
        FileStatus.Working => "변환 중",
        FileStatus.Completed => "완료",
        FileStatus.Failed => "실패",
        _ => "대기"
    };
    public Brush StatusForeground => status switch
    {
        FileStatus.Completed or FileStatus.Working => Green,
        FileStatus.Failed => Red,
        _ => Muted
    };

    internal void SetStatus(FileStatus value, string? output = null, string? error = null)
    {
        status = value;
        OutputPath = output;
        this.error = error;
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(null));
    }

    internal static Brush BrushFor(string value)
    {
        var brush = (SolidColorBrush)new BrushConverter().ConvertFromInvariantString(value)!;
        brush.Freeze();
        return brush;
    }

    public event PropertyChangedEventHandler? PropertyChanged;
}
