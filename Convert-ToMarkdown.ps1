<#
  Convert-ToMarkdown.ps1
  Morrow Utility: the Markdown converter. Converts documents to Markdown using Microsoft's MarkItDown.
  In command-line mode, Markdown files are saved beside their source documents.

  Run without arguments for the drag-and-drop graphical app. The command-line
  interface also accepts one or more files or folders:
    powershell -ExecutionPolicy Bypass -File Convert-ToMarkdown.ps1 "C:\path\to\folder"

  Options:
    -Force      Re-convert files even if an up-to-date .md already exists
    -NoRecurse  Only convert files directly inside selected folders
    -NoPause    Don't wait for Enter before closing (command-line mode)
    -Theme      System (default), Light or Dark (graphical app)
#>
[CmdletBinding(PositionalBinding = $false)]   # every unnamed argument is a file or folder
param(
    [Parameter(ValueFromRemainingArguments = $true)][string[]]$Folders,
    [switch]$Force, [switch]$NoRecurse, [switch]$NoPause,
    [ValidateSet('System', 'Light', 'Dark')][string]$Theme = 'System'
)

$ErrorActionPreference = 'Continue'
$Extensions = '.pdf', '.docx', '.pptx', '.xlsx', '.xls', '.html', '.htm', '.csv',
              '.json', '.xml', '.epub', '.msg', '.ipynb', '.txt', '.rtf'
$script:ExitCode = 0
$script:Ui = $null                 # named WPF elements while the graphical app runs
$script:CancelRequested = $false
$script:TemporaryOutputRoot = Join-Path $env:TEMP ("MarkItDown Converter\" + [Guid]::NewGuid().ToString('N'))

# Long-running Python worker: imports MarkItDown once (about 3 s), then converts one file per
# stdin line. Replies are prefixed so stray library output can't be mistaken for a reply.
# Output is written to "<target>.partial" and renamed, so a failure never touches an existing file.
# (No double quotes or backslashes in here: it is passed to python -c as one quoted argument.)
$script:WorkerCode = @'
import sys, json, os, traceback
sys.stdin.reconfigure(encoding='utf-8-sig')   # .NET may start the stream with a byte-order mark
sys.stdout.reconfigure(encoding='utf-8')
from markitdown import MarkItDown
converter = MarkItDown()
def reply(**data):
    print('@@MID ' + json.dumps(data), flush=True)
reply(ready=True)
for line in sys.stdin:
    job = json.loads(line)
    partial = job['dst'] + '.partial'
    try:
        result = converter.convert(job['src'])
        text = getattr(result, 'markdown', None)
        if text is None:
            text = result.text_content
        with open(partial, 'w', encoding='utf-8') as f:
            f.write(text)
        os.replace(partial, job['dst'])
        reply(ok=True)
    except Exception as e:
        if os.path.exists(partial):
            os.remove(partial)
        reply(ok=False, error=''.join(traceback.format_exception_only(type(e), e)).strip())
'@

#region Native helpers (child processes, Mica, folder picker)
function Initialize-Native {
    if ('MarkItDownNative' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

// Child process whose output lines are queued from background threads, so the caller can poll
// without blocking (and keep the window responsive).
public sealed class MarkItDownChild : IDisposable {
    public readonly Process Proc = new Process();
    public readonly ConcurrentQueue<string> Lines = new ConcurrentQueue<string>();
    public readonly ConcurrentQueue<string> Errors = new ConcurrentQueue<string>();
    private int openStreams = 2;
    private readonly StreamWriter input;

    public MarkItDownChild(string exe, string arguments, bool withInput, bool mergeErrors) {
        ProcessStartInfo psi = new ProcessStartInfo(exe, arguments);
        psi.UseShellExecute = false;
        psi.CreateNoWindow = true;
        psi.RedirectStandardOutput = true;
        psi.RedirectStandardError = true;
        psi.RedirectStandardInput = withInput;
        psi.StandardOutputEncoding = new UTF8Encoding(false);
        psi.StandardErrorEncoding = new UTF8Encoding(false);
        psi.EnvironmentVariables["PYTHONIOENCODING"] = "utf-8";
        Proc.StartInfo = psi;
        ConcurrentQueue<string> errorTarget = mergeErrors ? Lines : Errors;
        Proc.OutputDataReceived += (s, e) => { if (e.Data == null) Interlocked.Decrement(ref openStreams); else Lines.Enqueue(e.Data); };
        Proc.ErrorDataReceived += (s, e) => { if (e.Data == null) Interlocked.Decrement(ref openStreams); else errorTarget.Enqueue(e.Data); };
        Proc.Start();
        Proc.BeginOutputReadLine();
        Proc.BeginErrorReadLine();
        if (withInput) {
            input = new StreamWriter(Proc.StandardInput.BaseStream, new UTF8Encoding(false));
            input.AutoFlush = true;
            input.NewLine = "\n";
        }
    }
    public bool Finished { get { return Volatile.Read(ref openStreams) <= 0; } }
    public void WriteLine(string line) { input.WriteLine(line); }
    public string[] RecentErrors(int count) {
        string[] all = Errors.ToArray();
        int skip = Math.Max(0, all.Length - count);
        string[] recent = new string[all.Length - skip];
        Array.Copy(all, skip, recent, 0, recent.Length);
        return recent;
    }
    public void Kill() { try { if (!Proc.HasExited) Proc.Kill(); } catch { } }
    public void Dispose() {
        try { if (input != null) input.Dispose(); } catch { }
        Kill();
        Proc.Dispose();
    }
}

public static class MarkItDownNative {
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    public static extern int SetCurrentProcessExplicitAppUserModelID(string appID);

    [StructLayout(LayoutKind.Sequential)] struct Margins { public int Left, Right, Top, Bottom; }
    [DllImport("dwmapi.dll")] static extern int DwmExtendFrameIntoClientArea(IntPtr hwnd, ref Margins margins);
    [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int value, int size);

    public static void UseDarkTitleBar(IntPtr hwnd, bool dark) {
        int value = dark ? 1 : 0;
        DwmSetWindowAttribute(hwnd, 20, ref value, 4);           // DWMWA_USE_IMMERSIVE_DARK_MODE
    }
    public static bool EnableMica(IntPtr hwnd) {
        int value = 2;                                           // DWMSBT_MAINWINDOW (Mica)
        if (DwmSetWindowAttribute(hwnd, 38, ref value, 4) != 0) return false;   // DWMWA_SYSTEMBACKDROP_TYPE
        Margins all = new Margins { Left = -1, Right = -1, Top = -1, Bottom = -1 };
        return DwmExtendFrameIntoClientArea(hwnd, ref all) == 0;
    }

    // Modern (Windows Vista+) folder picker, which WinForms/WPF on .NET Framework don't offer.
    [ComImport, Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")] class FileOpenDialog { }
    [ComImport, Guid("d57c7288-d4ad-4768-be02-9d969532d960"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IFileOpenDialog {
        [PreserveSig] int Show(IntPtr parent);
        void SetFileTypes(uint count, IntPtr specs);
        void SetFileTypeIndex(uint index);
        void GetFileTypeIndex(out uint index);
        void Advise(IntPtr events, out uint cookie);
        void Unadvise(uint cookie);
        void SetOptions(uint options);
        void GetOptions(out uint options);
        void SetDefaultFolder(IShellItem item);
        void SetFolder(IShellItem item);
        void GetFolder(out IShellItem item);
        void GetCurrentSelection(out IShellItem item);
        void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string name);
        void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string name);
        void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string title);
        void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string label);
        void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string label);
        void GetResult(out IShellItem item);
        void AddPlace(IShellItem item, int place);
        void SetDefaultExtension([MarshalAs(UnmanagedType.LPWStr)] string extension);
        void Close(int hr);
        void SetClientGuid(ref Guid guid);
        void ClearClientData();
        void SetFilter(IntPtr filter);
        void GetResults(out IShellItemArray items);
        void GetSelectedItems(out IShellItemArray items);
    }
    [ComImport, Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IShellItem {
        void BindToHandler(IntPtr bindContext, ref Guid handler, ref Guid riid, out IntPtr result);
        void GetParent(out IShellItem parent);
        void GetDisplayName(uint form, [MarshalAs(UnmanagedType.LPWStr)] out string name);
        void GetAttributes(uint mask, out uint attributes);
        void Compare(IShellItem other, uint hint, out int order);
    }
    [ComImport, Guid("b63ea76d-1f85-456f-a19c-48159efa858b"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IShellItemArray {
        void BindToHandler(IntPtr bindContext, ref Guid handler, ref Guid riid, out IntPtr result);
        void GetPropertyStore(int flags, ref Guid riid, out IntPtr result);
        void GetPropertyDescriptionList(IntPtr key, ref Guid riid, out IntPtr result);
        void GetAttributes(int flags, uint mask, out uint attributes);
        void GetCount(out uint count);
        void GetItemAt(uint index, out IShellItem item);
        void EnumItems(out IntPtr items);
    }
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    static extern void SHCreateItemFromParsingName(string path, IntPtr bindContext,
        [MarshalAs(UnmanagedType.LPStruct)] Guid riid, out IShellItem item);

    public static string[] PickFolders(IntPtr owner, string title, bool multiple, string initialFolder) {
        IFileOpenDialog dialog = (IFileOpenDialog)new FileOpenDialog();
        try {
            uint options = 0x20u | 0x40u | 0x800u;               // PICKFOLDERS | FORCEFILESYSTEM | PATHMUSTEXIST
            if (multiple) options |= 0x200u;                     // ALLOWMULTISELECT
            dialog.SetOptions(options);
            dialog.SetTitle(title);
            if (!string.IsNullOrEmpty(initialFolder) && Directory.Exists(initialFolder)) {
                IShellItem folder;
                SHCreateItemFromParsingName(initialFolder, IntPtr.Zero, typeof(IShellItem).GUID, out folder);
                dialog.SetFolder(folder);
            }
            if (dialog.Show(owner) != 0) return new string[0];  // canceled
            IShellItemArray results;
            dialog.GetResults(out results);
            uint count;
            results.GetCount(out count);
            string[] paths = new string[count];
            for (uint i = 0; i < count; i++) {
                IShellItem item;
                results.GetItemAt(i, out item);
                item.GetDisplayName(0x80058000u, out paths[i]);  // SIGDN_FILESYSPATH
            }
            return paths;
        } finally {
            Marshal.ReleaseComObject(dialog);
        }
    }
}
'@
}
#endregion

#region Conversion
function Update-Ui {
    # Lets the window process pending input and repaint while long work runs on this thread.
    if (-not $script:Ui) { return }
    $frame = [System.Windows.Threading.DispatcherFrame]::new()
    [void][System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke(
        [System.Windows.Threading.DispatcherPriority]::Background,
        [System.Windows.Threading.DispatcherOperationCallback]{ param($f) $f.Continue = $false; $null }, $frame)
    [System.Windows.Threading.Dispatcher]::PushFrame($frame)
}

function Write-Log([string]$Message) {
    if (-not $script:Ui) { Write-Host $Message; return }
    $script:Ui.Log.AppendText($Message + "`r`n")
    $script:Ui.Log.ScrollToEnd()
    Update-Ui
}

function Set-Status([string]$Text, [int]$Value = -1, [int]$Maximum = 1) {
    if (-not $script:Ui) { return }
    $script:Ui.Status.Text = $Text
    $bar = $script:Ui.Progress
    $bar.Visibility = 'Visible'
    $bar.IsIndeterminate = $Value -lt 0
    if ($Value -ge 0) { $bar.Maximum = [Math]::Max(1, $Maximum); $bar.Value = $Value }
    Update-Ui
}

function Join-Arguments([string[]]$Arguments) { ($Arguments | ForEach-Object { '"' + $_ + '"' }) -join ' ' }

# Next stdout line of a child process; $null once it has ended. Keeps the window responsive
# and kills the child when the user cancels.
function Read-ChildLine($Child) {
    $line = $null
    while (-not $Child.Lines.TryDequeue([ref]$line)) {
        if ($Child.Finished) {
            if ($Child.Lines.TryDequeue([ref]$line)) { return $line }
            return $null
        }
        if ($script:CancelRequested) {
            $Child.Kill()
            throw [System.OperationCanceledException]::new('Conversion canceled.')
        }
        Update-Ui
        Start-Sleep -Milliseconds 15
    }
    $line
}

# Runs a program to completion, showing its output in the log. Returns the exit code.
function Invoke-Streamed([string]$Exe, [string[]]$Arguments) {
    $child = [MarkItDownChild]::new($Exe, (Join-Arguments $Arguments), $false, $true)
    try {
        while ($null -ne ($line = Read-ChildLine $child)) {
            # Skip blank lines and winget's spinner / progress-bar redraws.
            if ($line.Trim() -and $line -notmatch '^\s*[-\\|/]\s*$|[\u2580-\u259F]') { Write-Log "  $line" }
        }
        $child.Proc.WaitForExit()
        $child.Proc.ExitCode
    } finally {
        $child.Dispose()
    }
}

function Test-PythonVersion([string]$Exe) {
    & $Exe -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" 2>$null
    $LASTEXITCODE -eq 0
}

# First Python 3.10+ found (MarkItDown's minimum): the py launcher, PATH, then standard install folders.
function Find-Python {
    $candidates = @()
    if (Get-Command py -ErrorAction SilentlyContinue) { $candidates += & py -3 -c "import sys; print(sys.executable)" 2>$null }
    $candidates += Get-Command python, python3 -CommandType Application -All -ErrorAction SilentlyContinue |
        Where-Object { $_.Source -notlike '*\WindowsApps\*' } | ForEach-Object Source
    # Sort numerically: as text, "Python39" would come before "Python312".
    $candidates += Get-ChildItem "$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe", "$env:ProgramFiles\Python3*\python.exe" -ErrorAction SilentlyContinue |
        Sort-Object { if ($_.Directory.Name -match '^Python(\d+)') { [int]$Matches[1] } else { 0 } } -Descending |
        ForEach-Object FullName
    foreach ($candidate in $candidates) {
        $path = "$candidate".Trim()
        if ($path -and (Test-Path -LiteralPath $path) -and (Test-PythonVersion $path)) { return $path }
    }
}

function Install-Python {
    $winget = (Get-Command winget -ErrorAction SilentlyContinue).Source
    if (-not $winget) {
        throw 'Python 3.10 or newer is required and winget is not available. Install Python from https://www.python.org/downloads/ and try again.'
    }
    $question = "Python 3.10 or newer is required and wasn't found. Install Python 3.12 for your account with winget now?" +
                "`n`nThis accepts the Python license and the winget source agreements."
    if ($script:Ui) {
        $ok = [System.Windows.MessageBox]::Show($script:Ui.Window, $question, 'Python required', 'YesNo', 'Question') -eq 'Yes'
    } else {
        $ok = (Read-Host "$question (Y/N)") -match '^[Yy]'
    }
    if (-not $ok) { throw 'Python is required to convert documents.' }
    Write-Log 'Installing Python 3.12 with winget...'
    Set-Status 'Installing Python'
    $code = Invoke-Streamed $winget ('install', '-e', '--id', 'Python.Python.3.12', '--scope', 'user',
        '--accept-source-agreements', '--accept-package-agreements', '--disable-interactivity')
    if ($code -ne 0) { Write-Log "winget finished with exit code $code." }
    $env:Path = [Environment]::GetEnvironmentVariable('Path', 'User') + ';' +
                [Environment]::GetEnvironmentVariable('Path', 'Machine')
}

# Reads worker output until its next reply; $null if the worker ended.
function Read-WorkerReply($Worker) {
    while ($null -ne ($line = Read-ChildLine $Worker)) {
        if ($line.StartsWith('@@MID ')) { return $line.Substring(6) | ConvertFrom-Json }
    }
}

function Start-Worker([string]$Python) {
    $worker = [MarkItDownChild]::new($Python, (Join-Arguments '-c', $script:WorkerCode), $true, $false)
    try { $reply = Read-WorkerReply $worker } catch { $worker.Dispose(); throw }
    if ($reply.ready) { return $worker }
    $script:WorkerError = $worker.RecentErrors(3) -join ' '
    $worker.Dispose()
}

# Finds (or installs) Python and MarkItDown and returns a running worker.
function Start-Converter {
    Set-Status 'Starting MarkItDown'
    $python = Find-Python
    if (-not $python) {
        Write-Log 'Python 3.10 or newer was not found.'
        Install-Python
        $python = Find-Python
        if (-not $python) { throw 'Python still was not found. Close this window, open a new one, and try again.' }
    }
    Write-Log "Using Python: $python"
    $worker = Start-Worker $python
    if ($worker) { return $worker }
    Write-Log 'Installing MarkItDown (first run only, takes a minute or two)...'
    Set-Status 'Installing MarkItDown'
    [void](Invoke-Streamed $python ('-m', 'pip', 'install', '--upgrade', '--no-warn-script-location',
        '--disable-pip-version-check', 'markitdown[all]'))
    $worker = Start-Worker $python
    if (-not $worker) { throw "MarkItDown could not be started. $script:WorkerError" }
    Write-Log 'MarkItDown installed.'
    $worker
}

# MarkItDown has no RTF converter (it would output raw RTF code), so RTF is read as plain text.
function Convert-Rtf([string]$Source, [string]$Target) {
    Add-Type -AssemblyName System.Windows.Forms
    $box = [System.Windows.Forms.RichTextBox]::new()
    try {
        $box.Rtf = [System.IO.File]::ReadAllText($Source)
        $text = (($box.Text -split "\r?\n") | ForEach-Object { $_.TrimEnd() } | Where-Object { $_ }) -join "`r`n`r`n"
    } finally {
        $box.Dispose()
    }
    [System.IO.File]::WriteAllText($Target, $text + "`r`n", [System.Text.UTF8Encoding]::new($false))
}

function Add-OutputResult([string]$Path) {
    if (-not $script:Ui) { return }
    $folder = [System.IO.Path]::GetDirectoryName($Path)
    if ($folder.StartsWith($script:TemporaryOutputRoot, [StringComparison]::OrdinalIgnoreCase)) {
        $folder = 'Temporary folder' + $folder.Substring($script:TemporaryOutputRoot.Length)   # hide the session GUID path
    }
    $script:Ui.Results.Add([pscustomobject]@{ Path = $Path; Name = [System.IO.Path]::GetFileName($Path); Folder = $folder })
    $script:Ui.ResultsSection.Visibility = $script:Ui.ResultsCard.Visibility = 'Visible'
}

function Convert-OneFile($Job, $Run, [bool]$ForceConvert, [int]$Index) {
    $file, $target = $Job.File, $Job.Target
    $status = "Converting $($Index + 1) of $($Run.Jobs.Count): $($file.Name)"
    Set-Status $status $Index $Run.Jobs.Count
    if (-not $ForceConvert -and (Test-Path -LiteralPath $target) -and (Get-Item -LiteralPath $target).LastWriteTime -ge $file.LastWriteTime) {
        $Run.Skipped++
        Add-OutputResult $target
        Write-Log "  [skip] $($Job.Name) (already up to date)"
        return
    }
    New-Item -ItemType Directory -Force -Path (Split-Path $target -Parent) | Out-Null
    $problem = $null
    if ($file.Extension -eq '.rtf') {
        try { Convert-Rtf $file.FullName $target } catch { $problem = $_.Exception.Message }
    } else {
        if (-not $Run.Worker) {
            $Run.Worker = Start-Converter          # started lazily: no Python needed if everything is up to date
            Set-Status $status $Index $Run.Jobs.Count
        }
        $reply = $null
        try {
            $Run.Worker.WriteLine((@{ src = $file.FullName; dst = $target } | ConvertTo-Json -Compress))
            $reply = Read-WorkerReply $Run.Worker
        } catch [System.Management.Automation.MethodInvocationException] { }   # worker already gone
        if (-not $reply) {
            # The worker crashed on this file; report it and start a fresh one for the next file.
            $problem = ('MarkItDown stopped unexpectedly. ' + ($Run.Worker.RecentErrors(3) -join ' ')).Trim()
            $Run.Worker.Dispose()
            $Run.Worker = $null
        } elseif (-not $reply.ok) {
            $problem = $reply.error
        }
    }
    if ($problem) {
        $Run.Failed.Add($Job.Name)
        Write-Log "  [FAIL] $($Job.Name)"
        Write-Log "         $problem"
    } else {
        $Run.Converted++
        Add-OutputResult $target
        Write-Log "  [ ok ] $($Job.Name)"
    }
}

# Mode: Beside (next to each source), Subfolder ("markdown" folder next to each source)
# or Folder (inside -Destination). Returns counts and an exit code.
function Invoke-Conversion([string[]]$Paths, [bool]$Recurse, [bool]$ForceConvert,
                           [ValidateSet('Beside', 'Subfolder', 'Folder')][string]$Mode, [string]$Destination) {
    if (-not $Paths) { throw 'Add at least one file or folder to convert.' }
    if ($Mode -eq 'Folder' -and -not ($Destination -and (Test-Path -LiteralPath $Destination -PathType Container))) {
        throw 'Choose an existing destination folder.'
    }
    $run = @{ Jobs = [System.Collections.Generic.List[object]]::new(); Failed = [System.Collections.Generic.List[string]]::new()
              Converted = 0; Skipped = 0; Worker = $null }
    $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    # Two sources may map to the same output (same file name, or folders with the same name, in one
    # destination). Later ones get "name (2).md", "name (3).md", ... instead of overwriting.
    $usedTargets = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $addJob = {
        param($File, [string]$Target, [string]$Name)
        if (-not $seen.Add($File.FullName)) { return }
        $candidate, $n = $Target, 2
        while (-not $usedTargets.Add($candidate)) { $candidate = $Target -replace '\.md$', " ($n).md"; $n++ }
        $run.Jobs.Add(@{ File = $File; Target = $candidate; Name = $Name })
    }

    foreach ($path in $Paths) {
        if (Test-Path -LiteralPath $path -PathType Container) {
            # Get-Item instead of Resolve-Path: Resolve-Path prefixes UNC paths with "...FileSystem::".
            $dir = Get-Item -LiteralPath $path -Force
            $root = $dir.FullName.TrimEnd('\')
            $outRoot = switch ($Mode) {
                'Beside' { $null }
                'Folder' { Join-Path $Destination $dir.Name.TrimEnd('\', ':') }
                default  { Join-Path $root 'markdown' }
            }
            $files = @(Get-ChildItem -LiteralPath $dir.FullName -File -Recurse:$Recurse | Where-Object {
                $Extensions -contains $_.Extension.ToLowerInvariant() -and
                (-not $outRoot -or -not $_.FullName.StartsWith($outRoot.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase))
            })
            Write-Log "Folder: $root ($($files.Count) supported file(s))"
            foreach ($file in $files) {
                $relative = $file.FullName.Substring($root.Length).TrimStart('\')
                $target = if ($outRoot) { Join-Path $outRoot "$relative.md" } else { Join-Path $file.DirectoryName "$($file.Name).md" }
                & $addJob $file $target $relative
            }
        } elseif (Test-Path -LiteralPath $path -PathType Leaf) {
            $file = Get-Item -LiteralPath $path -Force
            if ($Extensions -notcontains $file.Extension.ToLowerInvariant()) {
                Write-Log "  [skip] Unsupported file type: $($file.Name)"; continue
            }
            $dir = switch ($Mode) { 'Folder' { $Destination } 'Beside' { $file.DirectoryName } default { Join-Path $file.DirectoryName 'markdown' } }
            & $addJob $file (Join-Path $dir "$($file.Name).md") $file.FullName
        } else {
            Write-Log "  [FAIL] Not found: $path"
            $run.Failed.Add($path)
        }
    }

    try {
        for ($i = 0; $i -lt $run.Jobs.Count; $i++) { Convert-OneFile $run.Jobs[$i] $run $ForceConvert $i }
    } finally {
        if ($run.Worker) { $run.Worker.Dispose() }
    }

    Write-Log ''
    Write-Log "Done. $($run.Jobs.Count) file(s) found: $($run.Converted) converted, $($run.Skipped) skipped, $($run.Failed.Count) failed."
    if ($run.Failed.Count) {
        Write-Log 'Failed files:'
        $run.Failed | ForEach-Object { Write-Log "  $_" }
    }
    [pscustomobject]@{ ExitCode = [int]($run.Failed.Count -gt 0); Total = $run.Jobs.Count
                       Converted = $run.Converted; Skipped = $run.Skipped; Failed = $run.Failed }
}
#endregion

#region Graphical app (WPF, Windows 11 style)
# Brushes are generated per theme and inserted at <!--THEME-->.
$script:WindowXaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Morrow Utility" Width="620" Height="700" MinWidth="460" MinHeight="420"
        WindowStartupLocation="CenterScreen" AllowDrop="True" UseLayoutRounding="True"
        TextOptions.TextFormattingMode="Display"
        FontFamily="Segoe UI Variable Text, Segoe UI" FontSize="13"
        Background="{DynamicResource Base}" Foreground="{DynamicResource TextPrimary}">
  <Window.Resources>
    <!--THEME-->
    <BooleanToVisibilityConverter x:Key="BoolToVis"/>

    <DrawingImage x:Key="AppIcon">
      <DrawingImage.Drawing>
        <DrawingGroup>
          <GeometryDrawing Brush="Transparent" Geometry="M0,0 H64 V64 H0 Z"/>
          <GeometryDrawing Brush="#087B83"><GeometryDrawing.Geometry><RectangleGeometry Rect="0,0,64,64" RadiusX="13" RadiusY="13"/></GeometryDrawing.Geometry></GeometryDrawing>
          <DrawingGroup Transform="0.3 0 0 0.3 9.4 18.2">
            <GeometryDrawing Brush="White" Geometry="M8,84 L14,81 56,8 98,81 104,84 H82 V82 L83,79 56,37 29,79 30,82 V84 Z M47,84 L53,81 95,8 137,81 143,84 H121 V82 L122,79 95,37 68,79 69,82 V84 Z"/>
          </DrawingGroup>
        </DrawingGroup>
      </DrawingImage.Drawing>
    </DrawingImage>

    <Style x:Key="Focus">
      <Setter Property="Control.Template">
        <Setter.Value><ControlTemplate><Border Margin="-3" BorderThickness="2" CornerRadius="7" BorderBrush="{StaticResource TextPrimary}"/></ControlTemplate></Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Icon" TargetType="TextBlock">
      <Setter Property="FontFamily" Value="Segoe Fluent Icons, Segoe MDL2 Assets"/>
      <Setter Property="FontSize" Value="14"/>
      <Setter Property="VerticalAlignment" Value="Center"/>
    </Style>
    <Style x:Key="CardIcon" TargetType="TextBlock" BasedOn="{StaticResource Icon}">
      <Setter Property="FontSize" Value="16"/>
      <Setter Property="Margin" Value="0,0,12,0"/>
    </Style>
    <Style x:Key="Caption" TargetType="TextBlock">
      <Setter Property="FontSize" Value="11.5"/>
      <Setter Property="Foreground" Value="{StaticResource TextSecondary}"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
    </Style>
    <Style x:Key="SectionHeader" TargetType="TextBlock">
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Margin" Value="0,14,0,6"/>
    </Style>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="{StaticResource CardFill}"/>
      <Setter Property="BorderBrush" Value="{StaticResource CardStroke}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="4"/>
      <Setter Property="Padding" Value="12,6"/>
      <Setter Property="MinHeight" Value="46"/>
    </Style>
    <Style x:Key="ExpanderBody" TargetType="Border">
      <Setter Property="Background" Value="{StaticResource CardFillSecondary}"/>
      <Setter Property="BorderBrush" Value="{StaticResource CardStroke}"/>
      <Setter Property="BorderThickness" Value="1,0,1,1"/>
      <Setter Property="CornerRadius" Value="0,0,4,4"/>
      <Setter Property="Padding" Value="12,8"/>
    </Style>

    <!-- One button template; each style supplies its hover/pressed colors as resources. Tag = icon glyph. -->
    <ControlTemplate x:Key="ButtonTemplate" TargetType="Button">
      <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}"
              BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" SnapsToDevicePixels="True">
        <StackPanel Orientation="Horizontal" Margin="{TemplateBinding Padding}" HorizontalAlignment="Center" VerticalAlignment="Center">
          <TextBlock x:Name="Glyph" Text="{Binding Tag, RelativeSource={RelativeSource TemplatedParent}}" Margin="0,0,6,0"
                     FontFamily="Segoe Fluent Icons, Segoe MDL2 Assets" FontSize="13" VerticalAlignment="Center"
                     Foreground="{TemplateBinding Foreground}"/>
          <ContentPresenter x:Name="Cp" VerticalAlignment="Center" RecognizesAccessKey="True"/>
        </StackPanel>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="Tag" Value="{x:Null}"><Setter TargetName="Glyph" Property="Visibility" Value="Collapsed"/></Trigger>
        <Trigger Property="Content" Value="{x:Null}"><Setter TargetName="Glyph" Property="Margin" Value="0"/></Trigger>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource BtnHover}"/></Trigger>
        <Trigger Property="IsPressed" Value="True">
          <Setter TargetName="Bd" Property="Background" Value="{DynamicResource BtnPressed}"/>
          <Setter TargetName="Cp" Property="TextElement.Foreground" Value="{DynamicResource BtnPressedText}"/>
          <Setter TargetName="Glyph" Property="Foreground" Value="{DynamicResource BtnPressedText}"/>
        </Trigger>
        <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Bd" Property="Opacity" Value="0.45"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate>
    <Style TargetType="Button">
      <Style.Resources>
        <StaticResource x:Key="BtnHover" ResourceKey="ControlFillHover"/>
        <StaticResource x:Key="BtnPressed" ResourceKey="ControlFillPressed"/>
        <StaticResource x:Key="BtnPressedText" ResourceKey="TextSecondary"/>
      </Style.Resources>
      <Setter Property="Template" Value="{StaticResource ButtonTemplate}"/>
      <Setter Property="Background" Value="{StaticResource ControlFill}"/>
      <Setter Property="BorderBrush" Value="{StaticResource ControlStroke}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
      <Setter Property="Padding" Value="10,3,10,4"/>
      <Setter Property="MinHeight" Value="28"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource Focus}"/>
    </Style>
    <Style x:Key="AccentButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Style.Resources>
        <StaticResource x:Key="BtnHover" ResourceKey="AccentHover"/>
        <StaticResource x:Key="BtnPressed" ResourceKey="AccentPressed"/>
        <StaticResource x:Key="BtnPressedText" ResourceKey="TextOnAccentPressed"/>
      </Style.Resources>
      <Setter Property="Background" Value="{StaticResource Accent}"/>
      <Setter Property="BorderBrush" Value="{StaticResource AccentStroke}"/>
      <Setter Property="Foreground" Value="{StaticResource TextOnAccent}"/>
    </Style>
    <Style x:Key="SubtleButton" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Style.Resources>
        <StaticResource x:Key="BtnHover" ResourceKey="SubtleHover"/>
        <StaticResource x:Key="BtnPressed" ResourceKey="SubtleSelected"/>
        <StaticResource x:Key="BtnPressedText" ResourceKey="TextSecondary"/>
      </Style.Resources>
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="BorderBrush" Value="Transparent"/>
      <Setter Property="Padding" Value="5"/>
      <Setter Property="MinHeight" Value="24"/>
      <Setter Property="MinWidth" Value="24"/>
    </Style>

    <Style x:Key="ToggleSwitch" TargetType="CheckBox">
      <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource Focus}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="CheckBox">
            <StackPanel Orientation="Horizontal" Background="Transparent">
              <TextBlock x:Name="State" Text="Off" Width="24" Margin="0,0,6,0" VerticalAlignment="Center" Foreground="{TemplateBinding Foreground}"/>
              <Grid Width="36" Height="18">
                <Border x:Name="Track" CornerRadius="9" BorderThickness="1" Background="{StaticResource ToggleOffFill}" BorderBrush="{StaticResource ToggleOffStroke}"/>
                <Ellipse x:Name="Knob" Width="10" Height="10" HorizontalAlignment="Left" Margin="4,0,4,0" Fill="{StaticResource ToggleOffStroke}"/>
              </Grid>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Knob" Property="Width" Value="12"/>
                <Setter TargetName="Knob" Property="Height" Value="12"/>
                <Setter TargetName="Knob" Property="Margin" Value="3,0,3,0"/>
              </Trigger>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="State" Property="Text" Value="On"/>
                <Setter TargetName="Track" Property="Background" Value="{StaticResource Accent}"/>
                <Setter TargetName="Track" Property="BorderBrush" Value="{StaticResource Accent}"/>
                <Setter TargetName="Knob" Property="Fill" Value="{StaticResource TextOnAccent}"/>
                <Setter TargetName="Knob" Property="HorizontalAlignment" Value="Right"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="RadioButton">
      <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
      <Setter Property="Margin" Value="0,3"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource Focus}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="RadioButton">
            <Grid Background="Transparent">
              <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
              <Grid Width="16" Height="16" VerticalAlignment="Top" Margin="0,1,0,0">
                <Ellipse x:Name="Outer" Fill="{StaticResource ToggleOffFill}" Stroke="{StaticResource ToggleOffStroke}" StrokeThickness="1"/>
                <Ellipse x:Name="Dot" Width="6" Height="6" Fill="{StaticResource TextOnAccent}" Visibility="Collapsed"/>
              </Grid>
              <ContentPresenter Grid.Column="1" Margin="8,0,0,0" VerticalAlignment="Center"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Outer" Property="Fill" Value="{StaticResource SubtleHover}"/></Trigger>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Outer" Property="Fill" Value="{StaticResource Accent}"/>
                <Setter TargetName="Outer" Property="Stroke" Value="{StaticResource Accent}"/>
                <Setter TargetName="Dot" Property="Visibility" Value="Visible"/>
              </Trigger>
              <MultiTrigger>
                <MultiTrigger.Conditions><Condition Property="IsChecked" Value="True"/><Condition Property="IsMouseOver" Value="True"/></MultiTrigger.Conditions>
                <Setter TargetName="Dot" Property="Width" Value="8"/>
                <Setter TargetName="Dot" Property="Height" Value="8"/>
              </MultiTrigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <!-- Card header that expands a body below it (Windows 11 settings expander). -->
    <Style x:Key="ExpanderHeader" TargetType="ToggleButton">
      <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource Focus}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ToggleButton">
            <Border x:Name="Bd" Background="{StaticResource CardFill}" BorderBrush="{StaticResource CardStroke}" BorderThickness="1"
                    CornerRadius="4" Padding="12,6,8,6" MinHeight="46">
              <Grid>
                <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                <ContentPresenter VerticalAlignment="Center"/>
                <Border x:Name="Chevron" Grid.Column="1" Width="26" Height="26" CornerRadius="4" Margin="6,0,0,0" Background="Transparent">
                  <TextBlock x:Name="ChevronGlyph" Style="{StaticResource Icon}" FontSize="10" Text="&#xE70D;"
                             HorizontalAlignment="Center" RenderTransformOrigin="0.5,0.5"/>
                </Border>
              </Grid>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Chevron" Property="Background" Value="{StaticResource SubtleHover}"/></Trigger>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Bd" Property="CornerRadius" Value="4,4,0,0"/>
                <Setter TargetName="ChevronGlyph" Property="RenderTransform"><Setter.Value><RotateTransform Angle="180"/></Setter.Value></Setter>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="TextBox">
      <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
      <Setter Property="CaretBrush" Value="{StaticResource TextPrimary}"/>
      <Setter Property="Background" Value="{StaticResource ControlFill}"/>
      <Setter Property="BorderBrush" Value="{StaticResource ControlStroke}"/>
      <Setter Property="Padding" Value="8,3"/>
      <Setter Property="MinHeight" Value="28"/>
      <Setter Property="VerticalContentAlignment" Value="Center"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="TextBox">
            <Grid>
              <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="4"/>
              <ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="Center" Focusable="False"/>
              <Border x:Name="Underline" Height="1" VerticalAlignment="Bottom" Margin="3,0" Background="{StaticResource TextSecondary}"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{StaticResource ControlFillHover}"/></Trigger>
              <Trigger Property="IsKeyboardFocused" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="{StaticResource ControlFillInput}"/>
                <Setter TargetName="Underline" Property="Height" Value="2"/>
                <Setter TargetName="Underline" Property="Background" Value="{StaticResource Accent}"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="LogBox" TargetType="TextBox">
      <Setter Property="IsReadOnly" Value="True"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
      <Setter Property="FontFamily" Value="Cascadia Mono, Consolas"/>
      <Setter Property="FontSize" Value="11"/>
      <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
      <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
      <Setter Property="Template">
        <Setter.Value><ControlTemplate TargetType="TextBox"><ScrollViewer x:Name="PART_ContentHost" Focusable="False"/></ControlTemplate></Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="ScrollBar">
      <Setter Property="Width" Value="8"/>
      <Setter Property="MinWidth" Value="8"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ScrollBar">
            <Track x:Name="PART_Track" IsDirectionReversed="True">
              <Track.Thumb>
                <Thumb>
                  <Thumb.Template><ControlTemplate><Border CornerRadius="3" Margin="1,2" Background="{StaticResource ScrollThumb}"/></ControlTemplate></Thumb.Template>
                </Thumb>
              </Track.Thumb>
            </Track>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="ListBox">
      <Setter Property="Background" Value="Transparent"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
      <Setter Property="Padding" Value="0,2"/>
      <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
      <Setter Property="Template">
        <Setter.Value><ControlTemplate TargetType="ListBox"><ScrollViewer Focusable="False" Padding="{TemplateBinding Padding}"><ItemsPresenter/></ScrollViewer></ControlTemplate></Setter.Value>
      </Setter>
    </Style>
    <Style TargetType="ListBoxItem">
      <Setter Property="Margin" Value="4,1"/>
      <Setter Property="Padding" Value="10,3,4,3"/>
      <Setter Property="HorizontalContentAlignment" Value="Stretch"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource Focus}"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ListBoxItem">
            <Grid>
              <Border x:Name="Bd" CornerRadius="4" Background="Transparent"/>
              <Border x:Name="Pill" Width="3" Height="14" CornerRadius="1.5" HorizontalAlignment="Left" Background="{StaticResource Accent}" Visibility="Collapsed"/>
              <ContentPresenter Margin="{TemplateBinding Padding}"/>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{StaticResource SubtleHover}"/></Trigger>
              <Trigger Property="IsSelected" Value="True">
                <Setter TargetName="Bd" Property="Background" Value="{StaticResource SubtleSelected}"/>
                <Setter TargetName="Pill" Property="Visibility" Value="Visible"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="ProgressBar">
      <Setter Property="Height" Value="3"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ProgressBar">
            <Grid ClipToBounds="True">
              <Border Height="1" VerticalAlignment="Center" CornerRadius="0.5" Background="{StaticResource ProgressTrack}"/>
              <Border x:Name="PART_Track"/>
              <Border x:Name="PART_Indicator" HorizontalAlignment="Left" CornerRadius="1.5" Background="{StaticResource Accent}"/>
              <Border x:Name="Runner" Width="140" HorizontalAlignment="Left" CornerRadius="1.5" Background="{StaticResource Accent}" Visibility="Collapsed">
                <Border.RenderTransform><TranslateTransform X="-140"/></Border.RenderTransform>
              </Border>
            </Grid>
            <ControlTemplate.Triggers>
              <Trigger Property="IsIndeterminate" Value="True">
                <Setter TargetName="PART_Indicator" Property="Visibility" Value="Collapsed"/>
                <Setter TargetName="Runner" Property="Visibility" Value="Visible"/>
                <Trigger.EnterActions>
                  <BeginStoryboard x:Name="Run">
                    <Storyboard RepeatBehavior="Forever">
                      <DoubleAnimation Storyboard.TargetName="Runner" Storyboard.TargetProperty="(UIElement.RenderTransform).(TranslateTransform.X)"
                                       From="-140" To="900" Duration="0:0:1.6"/>
                    </Storyboard>
                  </BeginStoryboard>
                </Trigger.EnterActions>
                <Trigger.ExitActions><StopStoryboard BeginStoryboardName="Run"/></Trigger.ExitActions>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType="ToolTip">
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="ToolTip">
            <Border Background="{StaticResource ToolTipFill}" BorderBrush="{StaticResource CardStroke}" BorderThickness="1" CornerRadius="4" Padding="8,5">
              <ContentPresenter TextElement.Foreground="{StaticResource TextPrimary}" TextElement.FontSize="12"/>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>

  <Grid>
    <Grid.RowDefinitions><RowDefinition/><RowDefinition Height="Auto"/></Grid.RowDefinitions>

    <ScrollViewer x:Name="Page" VerticalScrollBarVisibility="Auto" Focusable="False">
      <StackPanel Margin="20,10,20,16" MaxWidth="900">
        <!-- The logo file beside this script takes the place of the name -->
        <TextBlock x:Name="BrandName" Text="Morrow Utility" FontFamily="Georgia" FontSize="22" FontWeight="Bold"/>
        <Image x:Name="BrandLogo" Height="34" HorizontalAlignment="Left" Visibility="Collapsed" AutomationProperties.Name="Morrow Utility"/>
        <TextBlock Margin="0,8,0,0" Text="Markdown converter" FontFamily="Segoe UI Variable Display, Segoe UI" FontSize="16" FontWeight="SemiBold"/>
        <TextBlock Margin="0,2,0,0" Style="{StaticResource Caption}"
                   Text="Turn PDFs, Office files, web pages, e-books and more into Markdown you can paste, search or feed to other tools."/>

        <TextBlock Style="{StaticResource SectionHeader}" Text="Documents"/>
        <Grid x:Name="InputsArea">
          <Grid x:Name="DropZone" MinHeight="120">
            <Rectangle x:Name="DropOutline" RadiusX="8" RadiusY="8" Fill="{StaticResource CardFill}" Stroke="{StaticResource DashStroke}"
                       StrokeThickness="1" StrokeDashArray="5 3"/>
            <StackPanel HorizontalAlignment="Center" VerticalAlignment="Center" Margin="16,14">
              <TextBlock x:Name="DropGlyph" Style="{StaticResource Icon}" Text="&#xE896;" FontSize="22" Foreground="{StaticResource Accent}" HorizontalAlignment="Center"/>
              <TextBlock Text="Drop files or folders here" FontSize="14" FontWeight="SemiBold" HorizontalAlignment="Center" Margin="0,6,0,2"/>
              <TextBlock Style="{StaticResource Caption}" TextAlignment="Center" MaxWidth="440"
                         Text="PDF, Word, PowerPoint, Excel, HTML, CSV, JSON, XML, EPUB, Outlook, Jupyter, text and RTF files"/>
              <StackPanel Orientation="Horizontal" HorizontalAlignment="Center" Margin="0,10,0,0">
                <Button x:Name="AddFilesEmpty" Tag="&#xE8E5;" Content="Add files"/>
                <Button x:Name="AddFoldersEmpty" Tag="&#xE8F4;" Content="Add folders" Margin="6,0,0,0"/>
              </StackPanel>
            </StackPanel>
          </Grid>
          <Border x:Name="InputCard" Style="{StaticResource Card}" Padding="0" Visibility="Collapsed">
            <DockPanel>
              <Border DockPanel.Dock="Bottom" BorderBrush="{StaticResource CardStroke}" BorderThickness="0,1,0,0" Padding="12,6,8,6">
                <DockPanel>
                  <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                    <Button x:Name="AddFiles" Tag="&#xE8E5;" Content="Add files"/>
                    <Button x:Name="AddFolders" Tag="&#xE8F4;" Content="Add folders" Margin="6,0,0,0"/>
                    <Button x:Name="ClearInputs" Tag="&#xE74D;" Content="Clear" Margin="6,0,0,0"/>
                  </StackPanel>
                  <TextBlock x:Name="InputCount" Style="{StaticResource Caption}" VerticalAlignment="Center"/>
                </DockPanel>
              </Border>
              <ListBox x:Name="InputList" SelectionMode="Extended" MaxHeight="170" AutomationProperties.Name="Documents to convert">
                <ListBox.ItemTemplate>
                  <DataTemplate>
                    <Grid>
                      <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                      <TextBlock Style="{StaticResource Icon}" Text="{Binding Glyph}" FontSize="16" Foreground="{StaticResource TextSecondary}" Margin="0,0,10,0"/>
                      <StackPanel Grid.Column="1" VerticalAlignment="Center">
                        <TextBlock Text="{Binding Name}" TextTrimming="CharacterEllipsis"/>
                        <TextBlock Text="{Binding Location}" Style="{StaticResource Caption}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
                      </StackPanel>
                      <Button Grid.Column="2" Style="{StaticResource SubtleButton}" Tag="&#xE711;" ToolTip="Remove" AutomationProperties.Name="Remove" Margin="6,0,0,0"/>
                    </Grid>
                  </DataTemplate>
                </ListBox.ItemTemplate>
              </ListBox>
            </DockPanel>
          </Border>
        </Grid>

        <TextBlock Style="{StaticResource SectionHeader}" Text="Options"/>
        <StackPanel x:Name="OptionsPanel">
          <Border Style="{StaticResource Card}" Margin="0,0,0,4">
            <Grid>
              <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <TextBlock Style="{StaticResource CardIcon}" Text="&#xE8B7;"/>
              <StackPanel Grid.Column="1" VerticalAlignment="Center" Margin="0,0,16,0">
                <TextBlock Text="Include subfolders"/>
                <TextBlock Style="{StaticResource Caption}" Text="Also convert documents in folders inside the folders you add."/>
              </StackPanel>
              <CheckBox x:Name="RecurseToggle" Grid.Column="2" Style="{StaticResource ToggleSwitch}" IsChecked="True" AutomationProperties.Name="Include subfolders"/>
            </Grid>
          </Border>
          <Border Style="{StaticResource Card}" Margin="0,0,0,4">
            <Grid>
              <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <TextBlock Style="{StaticResource CardIcon}" Text="&#xE72C;"/>
              <StackPanel Grid.Column="1" VerticalAlignment="Center" Margin="0,0,16,0">
                <TextBlock Text="Overwrite existing Markdown"/>
                <TextBlock Style="{StaticResource Caption}" Text="Convert again even when an up-to-date .md file already exists."/>
              </StackPanel>
              <CheckBox x:Name="ForceToggle" Grid.Column="2" Style="{StaticResource ToggleSwitch}" AutomationProperties.Name="Overwrite existing Markdown"/>
            </Grid>
          </Border>
          <ToggleButton x:Name="SaveToggle" Style="{StaticResource ExpanderHeader}" AutomationProperties.Name="Save converted files">
            <Grid>
              <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
              <TextBlock Style="{StaticResource CardIcon}" Text="&#xE74E;"/>
              <StackPanel Grid.Column="1" VerticalAlignment="Center" Margin="0,0,16,0">
                <TextBlock Text="Save converted files"/>
                <TextBlock Style="{StaticResource Caption}" Text="Choose where the Markdown files go."/>
              </StackPanel>
              <TextBlock x:Name="SaveSummary" Grid.Column="2" Foreground="{StaticResource TextSecondary}" VerticalAlignment="Center"/>
            </Grid>
          </ToggleButton>
          <Border Style="{StaticResource ExpanderBody}" Visibility="{Binding IsChecked, ElementName=SaveToggle, Converter={StaticResource BoolToVis}}">
            <StackPanel Margin="28,0,0,0">
              <RadioButton x:Name="ModeTemp" GroupName="Mode" IsChecked="True" Tag="Temporary folder">
                <StackPanel>
                  <TextBlock Text="Temporary folder"/>
                  <TextBlock Style="{StaticResource Caption}" Text="Deleted when you close the app. Drag files out to keep them."/>
                </StackPanel>
              </RadioButton>
              <RadioButton x:Name="ModeBeside" GroupName="Mode" Tag="Next to each original" Content="Next to each original"/>
              <RadioButton x:Name="ModeSubfolder" GroupName="Mode" Tag="In a markdown folder" Content="In a &#x201C;markdown&#x201D; folder next to each original"/>
              <RadioButton x:Name="ModeFolder" GroupName="Mode" Tag="In a folder you choose" Content="In a folder you choose"/>
              <Grid x:Name="DestinationRow" Margin="24,2,0,4" Visibility="Collapsed">
                <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                <TextBox x:Name="Destination" AutomationProperties.Name="Destination folder"/>
                <Button x:Name="BrowseDestination" Grid.Column="1" Tag="&#xE838;" Content="Browse" Margin="6,0,0,0"/>
              </Grid>
            </StackPanel>
          </Border>
        </StackPanel>

        <StackPanel x:Name="ResultsSection" Visibility="Collapsed">
          <TextBlock Style="{StaticResource SectionHeader}" Text="Converted files"/>
          <Border x:Name="InfoBar" CornerRadius="4" BorderThickness="1" BorderBrush="{StaticResource CardStroke}" Padding="12,8" Margin="0,0,0,6" Visibility="Collapsed">
            <Grid>
              <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
              <TextBlock x:Name="InfoIcon" Style="{StaticResource Icon}" VerticalAlignment="Top" Margin="0,1,10,0"/>
              <TextBlock Grid.Column="1" TextWrapping="Wrap"><Run x:Name="InfoTitle" FontWeight="SemiBold"/><Run Text="  "/><Run x:Name="InfoMessage"/></TextBlock>
            </Grid>
          </Border>
          <Border x:Name="ResultsCard" Style="{StaticResource Card}" Padding="0" Visibility="Collapsed">
            <DockPanel>
              <Border DockPanel.Dock="Bottom" BorderBrush="{StaticResource CardStroke}" BorderThickness="0,1,0,0" Padding="12,6,8,6">
                <DockPanel>
                  <Button x:Name="ShowInFolder" DockPanel.Dock="Right" Tag="&#xE838;" Content="Show in folder"/>
                  <TextBlock Style="{StaticResource Caption}" VerticalAlignment="Center" Margin="0,0,12,0"
                             Text="Drag files into another app, or double-click one to open it."/>
                </DockPanel>
              </Border>
              <ListBox x:Name="ResultList" SelectionMode="Extended" MaxHeight="190" AutomationProperties.Name="Converted files">
                <ListBox.ItemTemplate>
                  <DataTemplate>
                    <Grid>
                      <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
                      <TextBlock Style="{StaticResource Icon}" Text="&#xE8A5;" FontSize="16" Foreground="{StaticResource TextSecondary}" Margin="0,0,10,0"/>
                      <StackPanel Grid.Column="1" VerticalAlignment="Center">
                        <TextBlock Text="{Binding Name}" TextTrimming="CharacterEllipsis"/>
                        <TextBlock Text="{Binding Folder}" Style="{StaticResource Caption}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
                      </StackPanel>
                    </Grid>
                  </DataTemplate>
                </ListBox.ItemTemplate>
              </ListBox>
            </DockPanel>
          </Border>
        </StackPanel>

        <ToggleButton x:Name="ActivityToggle" Style="{StaticResource ExpanderHeader}" Margin="0,14,0,0" AutomationProperties.Name="Activity">
          <Grid>
            <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
            <TextBlock Style="{StaticResource CardIcon}" Text="&#xE81C;"/>
            <StackPanel Grid.Column="1" VerticalAlignment="Center">
              <TextBlock Text="Activity"/>
              <TextBlock Style="{StaticResource Caption}" Text="Details from the last conversion, including errors."/>
            </StackPanel>
          </Grid>
        </ToggleButton>
        <Border Style="{StaticResource ExpanderBody}" Visibility="{Binding IsChecked, ElementName=ActivityToggle, Converter={StaticResource BoolToVis}}">
          <TextBox x:Name="Log" Style="{StaticResource LogBox}" Height="140" AutomationProperties.Name="Activity log"/>
        </Border>
      </StackPanel>
    </ScrollViewer>

    <Border Grid.Row="1" Background="{StaticResource FooterFill}" BorderBrush="{StaticResource CardStroke}" BorderThickness="0,1,0,0" Padding="20,8">
      <Grid MaxWidth="900">
        <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <StackPanel VerticalAlignment="Center" Margin="0,0,24,0">
          <TextBlock x:Name="Status" Foreground="{StaticResource TextSecondary}" TextTrimming="CharacterEllipsis"/>
          <ProgressBar x:Name="Progress" Margin="0,6,0,0" Visibility="Collapsed"/>
        </StackPanel>
        <Button x:Name="ConvertButton" Grid.Column="1" Style="{StaticResource AccentButton}" Content="Convert" MinWidth="100"/>
      </Grid>
    </Border>
  </Grid>
</Window>
'@

function Get-ThemeBrushes([bool]$Dark) {
    # Windows 11 (Fluent) color tokens, as #AARRGGBB without the "#".
    $t = if ($Dark) {
        @{ Base = 'FF202020'; TextPrimary = 'FFFFFFFF'; TextSecondary = 'C5FFFFFF'
           CardFill = '0DFFFFFF'; CardFillSecondary = '08FFFFFF'; CardStroke = '19000000'
           ControlFill = '0FFFFFFF'; ControlFillHover = '15FFFFFF'; ControlFillPressed = '08FFFFFF'; ControlFillInput = 'B31E1E1E'
           ControlStroke = '17FFFFFF'; SubtleHover = '0FFFFFFF'; SubtleSelected = '15FFFFFF'
           ToggleOffFill = '19000000'; ToggleOffStroke = 'C5FFFFFF'; DashStroke = '87FFFFFF'; FooterFill = '4C3A3A3A'
           ScrollThumb = '8BFFFFFF'; ProgressTrack = '8BFFFFFF'; ToolTipFill = 'FF2C2C2C'; AccentStroke = '14FFFFFF'
           TextOnAccent = 'FF000000'; TextOnAccentPressed = '80000000'
           SuccessBg = 'FF393D1B'; SuccessFg = 'FF6CCB5F'; ErrorBg = 'FF442726'; ErrorFg = 'FFFF99A4'; CautionBg = 'FF433519'; CautionFg = 'FFFCE100' }
    } else {
        @{ Base = 'FFF3F3F3'; TextPrimary = 'E4000000'; TextSecondary = '9E000000'
           CardFill = 'B3FFFFFF'; CardFillSecondary = '80F6F6F6'; CardStroke = '14000000'
           ControlFill = 'B3FFFFFF'; ControlFillHover = '80F9F9F9'; ControlFillPressed = '4DF9F9F9'; ControlFillInput = 'FFFFFFFF'
           ControlStroke = '1F000000'; SubtleHover = '09000000'; SubtleSelected = '0F000000'
           ToggleOffFill = '05000000'; ToggleOffStroke = '9E000000'; DashStroke = '72000000'; FooterFill = '80FFFFFF'
           ScrollThumb = '72000000'; ProgressTrack = '72000000'; ToolTipFill = 'FFF9F9F9'; AccentStroke = '14000000'
           TextOnAccent = 'FFFFFFFF'; TextOnAccentPressed = 'B3FFFFFF'
           SuccessBg = 'FFDFF6DD'; SuccessFg = 'FF0F7B0F'; ErrorBg = 'FFFDE7E9'; ErrorFg = 'FFC42B1C'; CautionBg = 'FFFFF4CE'; CautionFg = 'FF9D5D00' }
    }
    # The color of Morrow Utility, lighter on dark backgrounds.
    $accent = if ($Dark) { '63C5CC' } else { '087B83' }
    $t.Accent = "FF$accent"; $t.AccentHover = "E6$accent"; $t.AccentPressed = "CC$accent"
    ($t.GetEnumerator() | ForEach-Object { "<SolidColorBrush x:Key=`"$($_.Key)`" Color=`"#$($_.Value)`"/>" }) -join "`n"
}

function Start-ConverterGui {
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    Initialize-Native
    $hr = [MarkItDownNative]::SetCurrentProcessExplicitAppUserModelID('MarkItDownConverter.DesktopApp')
    if ($hr -ne 0) { throw ('Could not set the converter taskbar identity (HRESULT 0x{0:X8}).' -f $hr) }

    $personalize = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -ErrorAction SilentlyContinue
    $dark = if ($Theme -eq 'System') { [bool]($personalize -and $personalize.AppsUseLightTheme -eq 0) } else { $Theme -eq 'Dark' }
    $window = [System.Windows.Markup.XamlReader]::Parse($script:WindowXaml.Replace('<!--THEME-->', (Get-ThemeBrushes $dark)))

    # Note: handlers don't use GetNewClosure(). They run while $window.ShowDialog() executes inside
    # this function, so they see its variables, and $script: assignments reach the script scope.
    $ui = @{ Window = $window }
    foreach ($m in [regex]::Matches($script:WindowXaml, 'x:Name="(\w+)"')) {
        $element = $window.FindName($m.Groups[1].Value)
        if ($element) { $ui[$m.Groups[1].Value] = $element }
    }
    $inputs = [System.Collections.ObjectModel.ObservableCollection[object]]::new()
    $ui.Results = [System.Collections.ObjectModel.ObservableCollection[object]]::new()
    $ui.InputList.ItemsSource = $inputs
    $ui.ResultList.ItemsSource = $ui.Results
    $state = @{ Busy = $false; CloseRequested = $false; DraggingOut = $false; DragStart = $null; PendingSelect = $null }
    $brush = { param($key) $window.FindResource($key) }
    $hwnd = { [System.Windows.Interop.WindowInteropHelper]::new($window).Handle }

    $iconFile = if ($PSScriptRoot) { Join-Path $PSScriptRoot 'MarkItDown.ico' }
    $window.Icon = if ($iconFile -and (Test-Path -LiteralPath $iconFile -PathType Leaf)) {
        [System.Windows.Media.Imaging.BitmapFrame]::Create([Uri]$iconFile)
    } else { & $brush 'AppIcon' }
    $logoFile = if ($PSScriptRoot) { Join-Path $PSScriptRoot $(if ($dark) { 'morrow-utility-reverse.png' } else { 'morrow-utility.png' }) }
    if ($logoFile -and (Test-Path -LiteralPath $logoFile -PathType Leaf)) {
        $ui.BrandLogo.Source = [System.Windows.Media.Imaging.BitmapFrame]::Create([Uri]$logoFile)
        [System.Windows.Media.RenderOptions]::SetBitmapScalingMode($ui.BrandLogo, 'HighQuality')
        $ui.BrandLogo.Visibility = 'Visible'
        $ui.BrandName.Visibility = 'Collapsed'
    }

    # Windows 11: dark title bar to match the theme, and the Mica backdrop (22H2+; older systems keep the solid base color).
    $window.Add_SourceInitialized({
        $handle = & $hwnd
        [void][MarkItDownNative]::UseDarkTitleBar($handle, $dark)
        if ([Environment]::OSVersion.Version.Build -ge 22621 -and [MarkItDownNative]::EnableMica($handle)) {
            [System.Windows.Interop.HwndSource]::FromHwnd($handle).CompositionTarget.BackgroundColor = [System.Windows.Media.Colors]::Transparent
            $window.Background = [System.Windows.Media.Brushes]::Transparent
        }
    })

    #-- Documents list
    $refreshInputs = {
        $count = $inputs.Count
        $ui.DropZone.Visibility = if ($count) { 'Collapsed' } else { 'Visible' }
        $ui.InputCard.Visibility = if ($count) { 'Visible' } else { 'Collapsed' }
        $ui.InputCount.Text = if ($count -eq 1) { '1 item' } else { "$count items" }
        if (-not $state.Busy) {
            $ui.ConvertButton.IsEnabled = $count -gt 0
            $ui.Status.Text = if ($count) { 'Ready to convert.' } else { 'Add documents to get started.' }
        }
    }
    $addPath = {
        param([string]$Path)
        if (-not $Path -or -not (Test-Path -LiteralPath $Path) -or @($inputs | Where-Object { $_.Path -eq $Path }).Count) { return }
        $isFolder = Test-Path -LiteralPath $Path -PathType Container
        $name = Split-Path $Path -Leaf
        $inputs.Add([pscustomobject]@{
            Path = $Path; Name = $(if ($name) { $name } else { $Path }); Location = (Split-Path $Path -Parent)
            Glyph = [string][char]$(if ($isFolder) { 0xE8B7 } else { 0xE8A5 }) })
        & $refreshInputs
    }
    $pickFiles = {
        $dialog = [Microsoft.Win32.OpenFileDialog]::new()
        $dialog.Title = 'Add documents'
        $dialog.Filter = 'Supported documents|' + (($Extensions | ForEach-Object { "*$_" }) -join ';') + '|All files|*.*'
        $dialog.Multiselect = $true
        if ($dialog.ShowDialog($window)) { foreach ($f in $dialog.FileNames) { & $addPath $f } }
    }
    $pickFolders = { foreach ($f in [MarkItDownNative]::PickFolders((& $hwnd), 'Add folders', $true, $null)) { & $addPath $f } }
    $ui.AddFiles.Add_Click($pickFiles); $ui.AddFilesEmpty.Add_Click($pickFiles)
    $ui.AddFolders.Add_Click($pickFolders); $ui.AddFoldersEmpty.Add_Click($pickFolders)
    $ui.ClearInputs.Add_Click({ $inputs.Clear(); & $refreshInputs })
    # The remove button inside each row.
    $ui.InputList.AddHandler([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, [System.Windows.RoutedEventHandler]{
        param($sender, $e)
        [void]$inputs.Remove($e.OriginalSource.DataContext)
        & $refreshInputs
    })
    $ui.InputList.Add_KeyDown({
        if ($_.Key -eq 'Delete') { foreach ($item in @($ui.InputList.SelectedItems)) { [void]$inputs.Remove($item) }; & $refreshInputs }
    })

    # Dropping files anywhere on the window adds them; the drop zone lights up while dragging.
    $canDrop = { param($e) -not $state.Busy -and -not $state.DraggingOut -and $e.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop) }
    $highlight = {
        param([bool]$On)
        $ui.DropOutline.Stroke = & $brush $(if ($On) { 'Accent' } else { 'DashStroke' })
        $ui.DropOutline.StrokeThickness = if ($On) { 2 } else { 1 }
        $ui.InputCard.BorderBrush = & $brush $(if ($On) { 'Accent' } else { 'CardStroke' })
    }
    $window.Add_PreviewDragEnter({ & $highlight (& $canDrop $_) })
    $window.Add_PreviewDragLeave({ & $highlight $false })
    $window.Add_PreviewDragOver({ $_.Effects = if (& $canDrop $_) { 'Copy' } else { 'None' }; $_.Handled = $true })
    $window.Add_PreviewDrop({
        & $highlight $false
        if (& $canDrop $_) { foreach ($p in $_.Data.GetData([System.Windows.DataFormats]::FileDrop)) { & $addPath $p } }
        $_.Handled = $true
    })

    #-- Save location
    foreach ($radio in $ui.ModeTemp, $ui.ModeBeside, $ui.ModeSubfolder, $ui.ModeFolder) {
        $radio.Add_Checked({
            $ui.SaveSummary.Text = $this.Tag
            $ui.DestinationRow.Visibility = if ($ui.ModeFolder.IsChecked) { 'Visible' } else { 'Collapsed' }
        })
    }
    $ui.SaveSummary.Text = $ui.ModeTemp.Tag
    $ui.BrowseDestination.Add_Click({
        $picked = [MarkItDownNative]::PickFolders((& $hwnd), 'Choose where to save Markdown files', $false, $ui.Destination.Text)
        if ($picked) { $ui.Destination.Text = $picked[0] }
    })

    #-- Results: double-click or Enter opens, drag out copies, Show in folder
    $openResult = {
        param($item)
        if (-not $item -or -not (Test-Path -LiteralPath $item.Path)) { return }
        try { Start-Process -FilePath $item.Path -ErrorAction Stop }
        catch { Start-Process notepad.exe -ArgumentList "`"$($item.Path)`"" }   # no app registered for .md
    }
    $ui.ShowInFolder.Add_Click({
        $item = if ($ui.ResultList.SelectedItem) { $ui.ResultList.SelectedItem } else { $ui.Results | Select-Object -First 1 }
        if ($item -and (Test-Path -LiteralPath $item.Path)) { Start-Process explorer.exe -ArgumentList "/select,`"$($item.Path)`"" }
    })
    $ui.ResultList.Add_KeyDown({ if ($_.Key -eq 'Return') { & $openResult $ui.ResultList.SelectedItem; $_.Handled = $true } })
    $ui.ResultList.Add_PreviewMouseLeftButtonDown({
        $container = [System.Windows.Controls.ItemsControl]::ContainerFromElement($ui.ResultList, $_.OriginalSource)
        if (-not $container) { return }
        if ($_.ClickCount -ge 2) { & $openResult $container.DataContext; $_.Handled = $true; return }
        $state.DragStart = $_.GetPosition($ui.ResultList)
        # Keep a multi-selection intact when pressing on one of its items, so all of them can be dragged.
        if ($container.IsSelected -and [System.Windows.Input.Keyboard]::Modifiers -eq 'None') { $state.PendingSelect = $container; $_.Handled = $true }
    })
    $ui.ResultList.Add_PreviewMouseLeftButtonUp({
        if ($state.PendingSelect) { $ui.ResultList.SelectedItems.Clear(); $state.PendingSelect.IsSelected = $true }
        $state.DragStart = $state.PendingSelect = $null
    })
    $ui.ResultList.Add_PreviewMouseMove({
        if (-not $state.DragStart -or $_.LeftButton -ne 'Pressed') { return }
        $delta = $_.GetPosition($ui.ResultList) - $state.DragStart
        if ([Math]::Abs($delta.X) -lt [System.Windows.SystemParameters]::MinimumHorizontalDragDistance -and
            [Math]::Abs($delta.Y) -lt [System.Windows.SystemParameters]::MinimumVerticalDragDistance) { return }
        $state.DragStart = $state.PendingSelect = $null
        $files = [System.Collections.Specialized.StringCollection]::new()
        foreach ($item in $ui.ResultList.SelectedItems) { if (Test-Path -LiteralPath $item.Path -PathType Leaf) { [void]$files.Add($item.Path) } }
        if ($files.Count -eq 0) { return }
        $data = [System.Windows.DataObject]::new()
        $data.SetFileDropList($files)
        $state.DraggingOut = $true
        try { [void][System.Windows.DragDrop]::DoDragDrop($ui.ResultList, $data, 'Copy') } finally { $state.DraggingOut = $false }
    })

    #-- Info bar under "Converted files"
    $showInfo = {
        param([ValidateSet('Success', 'Error', 'Caution')][string]$Kind, [string]$Title, [string]$Message)
        $ui.InfoBar.Background = & $brush "${Kind}Bg"
        $ui.InfoIcon.Foreground = & $brush "${Kind}Fg"
        $ui.InfoIcon.Text = [string][char]@{ Success = 0xE930; Error = 0xEA39; Caution = 0xE7BA }[$Kind]
        $ui.InfoTitle.Text = $Title
        $ui.InfoMessage.Text = $Message
        $ui.InfoBar.Visibility = $ui.ResultsSection.Visibility = 'Visible'
    }

    #-- Convert / Cancel
    $setBusy = {
        param([bool]$Busy)
        $state.Busy = $Busy
        $ui.InputsArea.IsEnabled = $ui.OptionsPanel.IsEnabled = -not $Busy
        $ui.ConvertButton.Content = if ($Busy) { 'Cancel' } else { 'Convert' }
        $ui.ConvertButton.Style = & $brush $(if ($Busy) { [System.Windows.Controls.Button] } else { 'AccentButton' })
        $ui.ConvertButton.IsEnabled = $Busy -or $inputs.Count -gt 0
        if (-not $Busy) { $ui.Progress.Visibility = 'Collapsed' }
    }
    $ui.ConvertButton.Add_Click({
        if ($state.Busy) {
            $script:CancelRequested = $true
            $ui.ConvertButton.IsEnabled = $false
            $ui.Status.Text = 'Canceling...'
            return
        }
        $mode = if ($ui.ModeBeside.IsChecked) { 'Beside' } elseif ($ui.ModeSubfolder.IsChecked) { 'Subfolder' } else { 'Folder' }
        $destination = if ($ui.ModeTemp.IsChecked) { $script:TemporaryOutputRoot } else { $ui.Destination.Text.Trim() }
        if ($ui.ModeFolder.IsChecked -and -not ($destination -and (Test-Path -LiteralPath $destination -PathType Container))) {
            $ui.SaveToggle.IsChecked = $true
            $ui.Status.Text = 'Choose an existing folder to save to.'
            [void]$ui.Destination.Focus()
            $window.UpdateLayout()                # the row may have just become visible
            $ui.DestinationRow.BringIntoView()
            return
        }
        if ($ui.ModeTemp.IsChecked) { New-Item -ItemType Directory -Force -Path $destination | Out-Null }
        $script:CancelRequested = $false
        & $setBusy $true
        $ui.Log.Clear()
        $ui.Results.Clear()
        $ui.ResultsSection.Visibility = $ui.ResultsCard.Visibility = $ui.InfoBar.Visibility = 'Collapsed'
        Set-Status 'Preparing'
        try {
            $r = Invoke-Conversion -Paths @($inputs | ForEach-Object { $_.Path }) -Recurse ([bool]$ui.RecurseToggle.IsChecked) `
                -ForceConvert ([bool]$ui.ForceToggle.IsChecked) -Mode $mode -Destination $destination
            $script:ExitCode = $r.ExitCode
            $parts = @()
            if ($r.Converted) { $parts += "$($r.Converted) converted" }
            if ($r.Skipped) { $parts += "$($r.Skipped) already up to date" }
            if ($r.Failed.Count) { $parts += "$($r.Failed.Count) failed" }
            $summary = $parts -join ', '
            if ($r.Failed.Count) {
                & $showInfo Error "Some files couldn't be converted." "$summary. The activity log below has the details."
                $ui.ActivityToggle.IsChecked = $true
            } elseif ($r.Total -eq 0) {
                & $showInfo Caution 'No supported documents found.' 'The folders you added contain no files this app can convert.'
            } elseif ($r.Converted -eq 0) {
                & $showInfo Success 'Everything is up to date.' "$summary. Turn on Overwrite existing Markdown to convert again."
            } else {
                & $showInfo Success 'Conversion finished.' "$summary."
            }
            $ui.Status.Text = if ($summary) { "Last run: $summary." } else { 'Ready to convert.' }
        } catch [System.OperationCanceledException] {
            Write-Log 'Canceled.'
            $script:ExitCode = 1
            & $showInfo Caution 'Conversion canceled.' $(if ($ui.Results.Count) { 'Files converted before you canceled are listed below.' } else { 'No files were converted.' })
            $ui.Status.Text = 'Canceled.'
        } catch {
            Write-Log "ERROR: $($_.Exception.Message)"
            $script:ExitCode = 1
            & $showInfo Error "Couldn't convert." $_.Exception.Message
            $ui.Status.Text = "Couldn't convert."
        } finally {
            & $setBusy $false
            if ($state.CloseRequested) { $window.Close() }
        }
    })
    # Closing during a conversion cancels it first, then closes.
    $window.Add_Closing({
        if ($state.Busy) {
            $_.Cancel = $true
            $state.CloseRequested = $script:CancelRequested = $true
            $ui.Status.Text = 'Canceling...'
        }
    })

    & $refreshInputs
    $script:Ui = $ui
    # Temporary storage: remove leftovers of earlier sessions (older than 7 days) now,
    # and this session's files when the window closes.
    Get-ChildItem -LiteralPath (Split-Path $script:TemporaryOutputRoot) -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-7) } |
        Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    try {
        [void]$window.ShowDialog()
    } finally {
        $script:Ui = $null
        Remove-Item -LiteralPath $script:TemporaryOutputRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
#endregion

try {
    Initialize-Native
    if (-not $Folders) {
        Start-ConverterGui
    } else {
        $script:ExitCode = (Invoke-Conversion -Paths $Folders -Recurse (-not $NoRecurse) -ForceConvert $Force -Mode Beside).ExitCode
    }
} catch {
    Write-Host "Unexpected error: $($_.Exception.Message)" -ForegroundColor Red
    $script:ExitCode = 1
}
if ($Folders -and -not $NoPause) {
    Write-Host ''
    Read-Host 'Press Enter to close' | Out-Null
}
if ($Host.Name -ne 'Visual Studio Code Host') { exit $script:ExitCode }
