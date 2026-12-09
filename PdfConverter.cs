using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace Paperflow;

internal enum DocumentKind { Hangul, Excel, PowerPoint, Word }

internal static class PdfConverter
{
    internal const string FileFilter =
        "지원 문서|*.hwp;*.hwpx;*.xls;*.xlsx;*.xlsm;*.xlsb;*.ppt;*.pptx;*.pptm;*.pps;*.ppsx;*.doc;*.docx;*.docm;*.rtf";

    internal static DocumentKind? KindFor(string file) => Path.GetExtension(file).ToLowerInvariant() switch
    {
        ".hwp" or ".hwpx" => DocumentKind.Hangul,
        ".xls" or ".xlsx" or ".xlsm" or ".xlsb" => DocumentKind.Excel,
        ".ppt" or ".pptx" or ".pptm" or ".pps" or ".ppsx" => DocumentKind.PowerPoint,
        ".doc" or ".docx" or ".docm" or ".rtf" => DocumentKind.Word,
        _ => null
    };

    internal static string EngineName(DocumentKind kind) => kind switch
    {
        DocumentKind.Hangul => "한컴오피스 한글",
        DocumentKind.Excel => "Microsoft Excel",
        DocumentKind.PowerPoint => "Microsoft PowerPoint",
        _ => "Microsoft Word"
    };

    private static string ProgId(DocumentKind kind) => kind switch
    {
        DocumentKind.Hangul => "HWPFrame.HwpObject",
        DocumentKind.Excel => "Excel.Application",
        DocumentKind.PowerPoint => "PowerPoint.Application",
        _ => "Word.Application"
    };

    internal static bool IsInstalled(DocumentKind kind) => Type.GetTypeFromProgID(ProgId(kind)) is not null;

    internal static Task RunAsync(
        IReadOnlyList<string> files, string folder, Action<int, string?, string?> report)
    {
        var completion = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try
            {
                using var session = new Mutex(false, @"Local\Paperflow.PdfConverter");
                if (!EnterSession(session))
                    throw new InvalidOperationException("다른 창에서 이미 PDF로 변환 중입니다. 완료 후 다시 시도해 주세요.");

                try { Run(files, folder, report); }
                finally { session.ReleaseMutex(); }
                completion.SetResult();
            }
            catch (Exception exception)
            {
                completion.SetException(exception);
            }
        }) { IsBackground = true, Name = "PDF conversion" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return completion.Task;
    }

    private static bool EnterSession(Mutex mutex)
    {
        try { return mutex.WaitOne(0); }
        catch (AbandonedMutexException) { return true; }
    }

    private static void Run(IReadOnlyList<string> files, string folder, Action<int, string?, string?> report)
    {
        if (!Directory.Exists(folder))
            throw new DirectoryNotFoundException("선택한 저장 폴더를 찾을 수 없습니다.");

        string staging = Path.Combine(folder, $".paperflow-{Guid.NewGuid():N}");
        Directory.CreateDirectory(staging);
        var engines = new Dictionary<DocumentKind, Engine>();
        try
        {
            for (int index = 0; index < files.Count; index++)
            {
                string input = files[index];
                string temporary = Path.Combine(staging, $"{index}.pdf");
                report(index, null, null);
                try
                {
                    if (!File.Exists(input))
                        throw new FileNotFoundException("원본 파일을 찾을 수 없습니다.");

                    var kind = KindFor(input) ?? throw new NotSupportedException("지원하지 않는 파일 형식입니다.");
                    if (!engines.TryGetValue(kind, out var engine))
                    {
                        engine = new Engine(kind);
                        engines.Add(kind, engine);
                    }

                    engine.Export(input, temporary);
                    CheckPdf(temporary);
                    string output = SaveWithUniqueName(temporary, folder, Path.GetFileNameWithoutExtension(input));
                    report(index, output, null);
                }
                catch (Exception exception)
                {
                    report(index, null, Explain(exception));
                }
            }
        }
        finally
        {
            foreach (var engine in engines.Values)
                engine.Dispose();

            IgnoreCleanup(() =>
            {
                foreach (string remaining in Directory.EnumerateFiles(staging))
                    File.Delete(remaining);
                Directory.Delete(staging);
            });
        }
    }

    private static void CheckPdf(string path)
    {
        if (File.Exists(path))
        {
            using var pdf = File.OpenRead(path);
            Span<byte> signature = stackalloc byte[5];
            if (pdf.Length > 5 && pdf.Read(signature) == signature.Length && signature.SequenceEqual("%PDF-"u8))
                return;
        }
        throw new InvalidDataException("변환 프로그램에서 유효한 PDF를 만들지 못했습니다.");
    }

    private static string SaveWithUniqueName(string temporary, string folder, string name)
    {
        for (int number = 1; ; number++)
        {
            string fileName = number == 1 ? $"{name}.pdf" : $"{name} ({number}).pdf";
            string output = Path.Combine(folder, fileName);
            if (Directory.Exists(output))
                continue;
            try
            {
                File.Move(temporary, output);
                return output;
            }
            catch (IOException) when (File.Exists(output) || Directory.Exists(output))
            {
                // Another conversion or application claimed this name first.
            }
        }
    }

    internal static string Explain(Exception exception) => exception switch
    {
        COMException { HResult: unchecked((int)0x80040154) } => "변환에 필요한 프로그램을 찾을 수 없습니다.",
        COMException { HResult: unchecked((int)0x80010001) } => "변환 프로그램이 응답을 보류했습니다. 열려 있는 대화창을 확인해 주세요.",
        COMException => $"문서를 변환할 수 없습니다. 원본이 열리는지 확인해 주세요. (0x{exception.HResult:X8})",
        UnauthorizedAccessException => "파일 또는 저장 폴더에 접근할 수 없습니다.",
        PathTooLongException => "파일 경로가 너무 깁니다. 더 짧은 경로를 사용해 주세요.",
        _ => exception.Message
    };

    private static void IgnoreCleanup(Action action)
    {
        try { action(); }
        catch (Exception exception) { Debug.WriteLine(exception.Message); }
    }

    private static void Release(object? value)
    {
        if (value is not null && Marshal.IsComObject(value))
            Marshal.ReleaseComObject(value);
    }

    private sealed class Engine : IDisposable
    {
        private readonly DocumentKind kind;
        private readonly dynamic app;
        private readonly HashSet<int> existingProcesses;
        private bool ownsApplication;

        internal Engine(DocumentKind kind)
        {
            this.kind = kind;
            var type = Type.GetTypeFromProgID(ProgId(kind))
                ?? throw new InvalidOperationException($"{EngineName(kind)}을(를) 설치한 뒤 다시 시도해 주세요.");

            string processName = kind switch
            {
                DocumentKind.Hangul => "Hwp",
                DocumentKind.Excel => "EXCEL",
                DocumentKind.PowerPoint => "POWERPNT",
                _ => "WINWORD"
            };
            var processes = Process.GetProcessesByName(processName);
            existingProcesses = processes.Select(process => process.Id).ToHashSet();
            foreach (var process in processes)
                process.Dispose();

            app = Activator.CreateInstance(type)
                ?? throw new InvalidOperationException($"{EngineName(kind)}을(를) 시작할 수 없습니다.");
            try
            {
                if (kind == DocumentKind.Hangul)
                    InitializeHangul();
                else
                {
                    ownsApplication = kind switch
                    {
                        DocumentKind.Excel => IsNewWindow(new IntPtr((int)app.Hwnd)),
                        DocumentKind.Word => true, // COM activation starts a separate Word instance.
                        _ => existingProcesses.Count == 0
                    };
                    if (kind == DocumentKind.Excel && !ownsApplication)
                        throw new InvalidOperationException("별도의 엑셀 변환 창을 열 수 없습니다. 기존 엑셀 창을 닫고 다시 시도해 주세요.");
                    if (kind is DocumentKind.Excel or DocumentKind.Word)
                        app.DisplayAlerts = kind == DocumentKind.Excel ? (object)false : 0;
                }
            }
            catch
            {
                Dispose();
                throw;
            }
        }

        private void InitializeHangul()
        {
            dynamic windows = app.XHwpWindows;
            try
            {
                dynamic window = windows.Item(0);
                try
                {
                    ownsApplication = IsNewWindow(new IntPtr(Convert.ToInt64(window.WindowHandle)));
                    if (!ownsApplication)
                        throw new InvalidOperationException("별도의 한글 변환 창을 열 수 없습니다. 기존 한글 창을 닫고 다시 시도해 주세요.");
                    window.Visible = false;
                }
                finally { Release(window); }
            }
            finally { Release(windows); }

            string? module = Environment.GetEnvironmentVariable("PAPERFLOW_HWP_SECURITY_MODULE")
                ?? Environment.GetEnvironmentVariable("HWPX_DOCS_SECURITY_MODULE")
                ?? Environment.GetEnvironmentVariable("HWPX_DOCS_MODULE");
            if (string.IsNullOrWhiteSpace(module))
                return;

            using var key = Registry.CurrentUser.OpenSubKey(@"Software\HNC\HwpAutomation\Modules");
            if (key?.GetValue(module) is string path && File.Exists(path))
                IgnoreCleanup(() => app.RegisterModule("FilePathCheckDLL", module));
        }

        private bool IsNewWindow(IntPtr window)
        {
            _ = GetWindowThreadProcessId(window, out uint pid);
            return pid != 0 && !existingProcesses.Contains((int)pid);
        }

        internal void Export(string input, string output)
        {
            if (kind == DocumentKind.Hangul)
            {
                ExportHangul(input, output);
                return;
            }

            object previousSecurity = app.AutomationSecurity;
            dynamic? document = null;
            try
            {
                app.AutomationSecurity = 3; // msoAutomationSecurityForceDisable
                document = OpenOfficeDocument(input);
            }
            finally
            {
                IgnoreCleanup(() => app.AutomationSecurity = previousSecurity);
            }

            try
            {
                switch (kind)
                {
                    case DocumentKind.Excel:
                        document.ExportAsFixedFormat(0, output);
                        break;
                    case DocumentKind.PowerPoint:
                        document.SaveAs(output, 32);
                        break;
                    case DocumentKind.Word:
                        document.ExportAsFixedFormat(output, 17);
                        break;
                }
            }
            finally
            {
                IgnoreCleanup(() =>
                {
                    if (kind == DocumentKind.PowerPoint)
                        document.Close();
                    else
                        document.Close(false);
                });
                Release(document);
            }
        }

        private object OpenOfficeDocument(string input)
        {
            dynamic collection = kind switch
            {
                DocumentKind.Excel => app.Workbooks,
                DocumentKind.PowerPoint => app.Presentations,
                _ => app.Documents
            };
            try
            {
                return kind switch
                {
                    DocumentKind.Excel => collection.Open(input, UpdateLinks: 0, ReadOnly: true,
                        Password: "", WriteResPassword: "", IgnoreReadOnlyRecommended: true, AddToMru: false),
                    DocumentKind.PowerPoint => collection.Open(input, ReadOnly: -1, Untitled: -1, WithWindow: 0),
                    _ => collection.Open(input, ConfirmConversions: false, ReadOnly: true,
                        AddToRecentFiles: false, PasswordDocument: "", Visible: false)
                };
            }
            finally { Release(collection); }
        }

        private void ExportHangul(string input, string output)
        {
            if (!(bool)app.Open(input, "", "readonly:true"))
                throw new InvalidOperationException("한글 문서를 열 수 없습니다. 접근 허용 여부와 파일 상태를 확인해 주세요.");

            try
            {
                if (!(bool)app.SaveAs(output, "PDF", ""))
                    throw new InvalidOperationException("한글에서 PDF를 저장하지 못했습니다.");
            }
            finally { IgnoreCleanup(() => app.Clear(1)); }
        }

        public void Dispose()
        {
            if (ownsApplication)
                IgnoreCleanup(() =>
                {
                    if (kind != DocumentKind.PowerPoint)
                    {
                        app.Quit();
                        return;
                    }

                    dynamic presentations = app.Presentations;
                    try
                    {
                        if ((int)presentations.Count == 0)
                            app.Quit();
                    }
                    finally { Release(presentations); }
                });
            Release(app);
        }
    }

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
