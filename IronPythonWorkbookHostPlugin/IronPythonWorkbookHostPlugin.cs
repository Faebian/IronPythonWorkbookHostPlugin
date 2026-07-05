// PythonWorkbookHostPlugin.cs
// A minimal C# workbook plugin that hosts an IronPython script (.py) and delegates:
// - Initialize(json, host)
// - BuildUI()
// - Run()
// - RequestCancel()
//
// Assumptions (adjust to match your exact UnicornOne interfaces):
//   IWorkbookPlugin: Name, Version, Initialize(string, IWorkbookHost), BuildUI(), OnShown(), OnHidden()
//   IWorkbookController: Run(), RequestCancel()
//   IWorkbookHost: AppendLog(cat, level, msg), AddWidget(Control, string slot), AddMenuButton(text, Action), Theme, MarkComplete(), SetStatus(...)
//
// Dependencies:
//   - IronPython (IronPython, IronPython.StdLib)
//   - Microsoft.Scripting (comes with IronPython)
//
// NuGet packages:
//   IronPython
//   IronPython.StdLib

using IronPython.Hosting;
using Microsoft.Scripting.Hosting;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using UnicornOne.Abstractions.Workbook;
using System.Linq;
using System.Reflection;

namespace IronPythonWorkbookHostPlugin
{
    public sealed class IronPythonWorkbookHostPlugin : IWorkbookPlugin, IWorkbookController, IDisposable
    {
        private IWorkbookHost _host;
        private CancellationTokenSource _cts;

        private ScriptEngine _engine;
        private ScriptScope _scope;

        private dynamic _fnInitialize;
        private dynamic _fnBuildUi;
        private dynamic _fnRun;
        private dynamic _fnRequestCancel;
        private dynamic _fnOnShown;
        private dynamic _fnOnHidden;

        private string _scriptPath;
        private string _name = "PythonWorkbook";
        private string _version = "0.1";

        public string Name => _name;
        public string Version => _version;

        public void Initialize(string jsonConfig, IWorkbookHost host)
        {
            _host = host ?? throw new ArgumentNullException(nameof(host));
            _cts = new CancellationTokenSource();

            // Decide where the .py script lives.
            // You can pass it in jsonConfig, or use a convention.
            // Convention here: <PluginFolder>\Scripts\<Name>.py
            _scriptPath = Path.Combine(
                    AppDomain.CurrentDomain.BaseDirectory,
                    "Plugins",
                    "Workbooks",
                    "Scripts",
                    "Workbook.py");

            //ResolveScriptPath(jsonConfig);

            // Create IronPython engine/scope
            _engine = Python.CreateEngine();
            _scope = _engine.CreateScope();

            // Allow importing stdlib (IronPython.StdLib installs Lib somewhere; add search paths if needed)
            var paths = new List<string>(_engine.GetSearchPaths());

            // Optional: add local script folder
            var scriptDir = Path.GetDirectoryName(_scriptPath);
            if (!string.IsNullOrWhiteSpace(scriptDir) && Directory.Exists(scriptDir))
                paths.Add(scriptDir);

            _engine.SetSearchPaths(paths);

            // Inject host + helpers into python global scope
            _scope.SetVariable("host", _host);
            _scope.SetVariable("plugin", this);

            // Execute script
            if (!File.Exists(_scriptPath))
            {
                _host.AppendLog("Python", "Error", $"Script not found: {_scriptPath}");
                return;
            }

            try
            {
                // Can we check which System.Memory is available?
                //ReportAssembly("System.Memory");
                //ReportAssembly("System.Buffers");
                //ReportAssembly("System.Numerics.Vectors");
                //ReportAssembly("System.Runtime.CompilerServices.Unsafe");

                _engine.ExecuteFile(_scriptPath, _scope);  // System.IO.FileLoadException: 'Could not load file or assembly 'System.Memory, Version=4.0.5.0, Culture=neutral, PublicKeyToken=cc7b13ffcd2ddd51' or one of its dependencies. The located assembly's manifest definition does not match the assembly reference. (Exception from HRESULT: 0x80131040)'



                // Optional metadata from script
                TryGetStringVar("__name__", ref _name);
                TryGetStringVar("__version__", ref _version);

                // Bind optional functions
                _fnInitialize = TryGetFn("initialize");
                _fnBuildUi = TryGetFn("build_ui");
                _fnRun = TryGetFn("run");
                _fnRequestCancel = TryGetFn("request_cancel");
                _fnOnShown = TryGetFn("on_shown");
                _fnOnHidden = TryGetFn("on_hidden");

                // Call initialize(json, host) if present
                if (_fnInitialize != null)
                    _fnInitialize(jsonConfig ?? "", _host);

                _host.AppendLog("Python", "Info", $"Loaded python workbook: {_name} v{_version} ({Path.GetFileName(_scriptPath)})");
            }
            catch (Exception ex)
            {
                _host.AppendLog("Python", "Error", $"Failed to load python script: {ex}");
            }
        }

        private void ReportAssembly(string simpleName)
        {
            try
            {
                var loaded = AppDomain.CurrentDomain
                    .GetAssemblies()
                    .FirstOrDefault(a =>
                        string.Equals(a.GetName().Name, simpleName, StringComparison.OrdinalIgnoreCase));

                if (loaded != null)
                {
                    _host.AppendLog(
                        "Assembly",
                        "Info",
                        $"{simpleName} loaded: {loaded.FullName} | {loaded.Location}");
                }
                else
                {
                    _host.AppendLog(
                        "Assembly",
                        "Warning",
                        $"{simpleName} not currently loaded.");
                }

                string pluginDir = Path.Combine(
                    AppDomain.CurrentDomain.BaseDirectory,
                    "Plugins",
                    "Workbooks");

                string candidate = Path.Combine(pluginDir, simpleName + ".dll");

                if (File.Exists(candidate))
                {
                    var an = AssemblyName.GetAssemblyName(candidate);

                    _host.AppendLog(
                        "Assembly",
                        "Info",
                        $"{simpleName} candidate: {an.FullName} | {candidate}");
                }
                else
                {
                    _host.AppendLog(
                        "Assembly",
                        "Warning",
                        $"{simpleName} candidate missing from {pluginDir}");
                }
            }
            catch (Exception ex)
            {
                _host.AppendLog(
                    "Assembly",
                    "Error",
                    $"{simpleName} check failed: {ex.Message}");
            }
        }

        public void BuildUI()
        {


            // Provide a default simple shell even if script doesn't implement UI
            // so every python workbook is usable.
            var shell = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12) };
            _host.Theme.ApplyBaseStyles(shell);

            var title = new Label
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                Text = $"{Name}",
                Font = new Font("Segoe UI", 11, FontStyle.Bold),
                Padding = new Padding(0, 0, 0, 8),
            };

            var info = new Label
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                Text = $"Script: {Path.GetFileName(_scriptPath)}",
                Padding = new Padding(0, 0, 0, 12),
            };


            _host.AddMenuButton("Run", () => Run());
            _host.AddMenuButton("Cancel", () => RequestCancel());
            _host.AddMenuButton("Script", () => SelectScript());

            // Script can either:
            //  A) return a Control from build_ui(host) and we add it
            //  B) directly call host.AddWidget(...) itself
            if (_fnBuildUi != null)
            {
                try
                {
                    var uiObj = _fnBuildUi(_host);
                    if (uiObj is Control c)
                    {
                        c.Dock = DockStyle.Fill;
                        ApplyThemeRecursive(c, _host.Theme); // 👈 add this
                        shell.Controls.Add(c);
                    }
                }
                catch (Exception ex)
                {
                    _host.AppendLog("Python", "Error", $"build_ui failed: {ex.Message}");
                }
            }

            shell.Controls.Add(info);
            shell.Controls.Add(title);

            _host.AddWidget(shell, "Main");
        }

        private void SelectScript()
        {
            if (_host == null) return;

            void Do()
            {
                using (var dlg = new OpenFileDialog())
                {
                    dlg.Title = "Select Python Workbook Script";
                    dlg.Filter = "Python scripts (*.py)|*.py|All files (*.*)|*.*";
                    dlg.CheckFileExists = true;
                    dlg.CheckPathExists = true;

                    // start in current script folder if possible
                    try
                    {
                        var startDir = Path.GetDirectoryName(_scriptPath);
                        if (!string.IsNullOrWhiteSpace(startDir) && Directory.Exists(startDir))
                            dlg.InitialDirectory = startDir;
                    }
                    catch { }

                    if (dlg.ShowDialog() != DialogResult.OK)
                        return;

                    _scriptPath = dlg.FileName;

                    try
                    {
                        ReloadPythonScript(); // re-exec + rebind funcs
                        _host.AppendLog("Python", "Info", $"Script selected: {Path.GetFileName(_scriptPath)}");

                        // simplest refresh: rebuild UI
                        _host.ResetUI();
                        BuildUI();
                    }
                    catch (Exception ex)
                    {
                        _host.AppendLog("Python", "Error", $"Failed to load selected script: {ex.Message}");
                    }
                }
            }

            // Ensure UI thread
            try
            {
                if (_host is Control c && c.InvokeRequired) c.BeginInvoke((Action)Do);
                else Do();
            }
            catch
            {
                // fallback if host isn't a Control
                Do();
            }
        }

        private void ReloadPythonScript()
        {
            if (string.IsNullOrWhiteSpace(_scriptPath) || !File.Exists(_scriptPath))
                throw new FileNotFoundException("Script not found", _scriptPath);

            // fresh scope is the easiest way to avoid stale globals
            _scope = _engine.CreateScope();

            _scope.SetVariable("host", _host);
            _scope.SetVariable("plugin", this);

            // make sure script folder is in search paths
            var paths = new List<string>(_engine.GetSearchPaths());
            var scriptDir = Path.GetDirectoryName(_scriptPath);
            if (!string.IsNullOrWhiteSpace(scriptDir) && Directory.Exists(scriptDir) && !paths.Contains(scriptDir))
            {
                paths.Add(scriptDir);
                _engine.SetSearchPaths(paths);
            }

            _engine.ExecuteFile(_scriptPath, _scope);

            TryGetStringVar("__name__", ref _name);
            TryGetStringVar("__version__", ref _version);

            _fnInitialize = TryGetFn("initialize");
            _fnBuildUi = TryGetFn("build_ui");
            _fnRun = TryGetFn("run");
            _fnRequestCancel = TryGetFn("request_cancel");
            _fnOnShown = TryGetFn("on_shown");
            _fnOnHidden = TryGetFn("on_hidden");
        }

        private static void ApplyThemeRecursive(Control root, ITheme theme)
            {
                if (root == null || theme == null) return;

                // Apply to this control if relevant
                if (root is DataGridView dgv)
                    ApplyTheme(dgv, theme);

                // Recurse children
                foreach (Control child in root.Controls)
                    ApplyThemeRecursive(child, theme);
            }

        private static void ApplyTheme(DataGridView dgv, ITheme t)
        {
            dgv.EnableHeadersVisualStyles = false;
            dgv.BorderStyle = BorderStyle.None;
            dgv.BackgroundColor = t.Back;
            dgv.GridColor = t.Fore;

            dgv.DefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = t.Back,
                ForeColor = t.Fore,
                SelectionBackColor = t.Accent,
                SelectionForeColor = t.Fore
            };

            dgv.AlternatingRowsDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = t.Back,
                ForeColor = t.Fore
            };

            dgv.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = t.Back,
                ForeColor = t.Fore,
                SelectionBackColor = t.Back,
                SelectionForeColor = t.Fore,
                Alignment = DataGridViewContentAlignment.MiddleLeft
            };

            dgv.RowHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = t.Back,
                ForeColor = t.Fore,
                SelectionBackColor = t.Back,
                SelectionForeColor = t.Fore
            };

            dgv.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            dgv.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
            dgv.RowHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;

            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgv.MultiSelect = false;
        }

        public void OnShown()
            {
                if (_fnOnShown == null) return;
                try { _fnOnShown(); }
                catch (Exception ex) { _host.AppendLog("Python", "Error", $"on_shown failed: {ex.Message}"); }
            }

        public void OnHidden()
        {
            if (_fnOnHidden == null) return;
            try { _fnOnHidden(); }
            catch (Exception ex) { _host.AppendLog("Python", "Error", $"on_hidden failed: {ex.Message}"); }
        }

        public void Run()
        {
            if (_fnRun == null)
            {
                _host.AppendLog("Python", "Warning", "No run() in script.");
                return;
            }

            // Don’t block UI thread
            _ = RunAsync();
        }

        private async Task RunAsync()
        {
            try
            {
                _host.SetStatus("Running python workbook...");
                _host.AppendLog("Python", "Info", "run() starting...");

                // Pass host + CancellationToken to script
                // IronPython sees CancellationToken as a normal .NET object.
                await Task.Run(() =>
                {
                    _fnRun(_host, _cts.Token);
                }, _cts.Token).ConfigureAwait(false);

                _host.AppendLog("Python", "Info", "run() complete.");
                _host.SetStatus("Complete");
                _host.MarkComplete();
            }
            catch (OperationCanceledException)
            {
                _host.AppendLog("Python", "Warning", "Cancelled.");
                _host.SetStatus("Cancelled");
                _host.MarkComplete();
            }
            catch (Exception ex)
            {
                _host.AppendLog("Python", "Error", $"run failed: {ex.Message}");
                _host.SetStatus("Error");
                _host.MarkComplete();
            }
        }

        public void RequestCancel()
        {
            _host.AppendLog("Python", "Warning", "Cancel requested.");
            _host.RequestCancel();
            _cts?.Cancel();

            if (_fnRequestCancel != null)
            {
                try { _fnRequestCancel(); }
                catch (Exception ex) { _host.AppendLog("Python", "Error", $"request_cancel failed: {ex.Message}"); }
            }
        }

        private string ResolveScriptPath(string jsonConfig)
        {
            // Simple convention-first:
            // 1) If jsonConfig contains `"script":"...path..."` use it
            // 2) else <PluginFolder>\Scripts\workbook.py
            //
            // Replace with your real config parser if you like.
            string fromConfig = null;
            try
            {
                if (!string.IsNullOrWhiteSpace(jsonConfig) && jsonConfig.Contains("\"script\""))
                {
                    // tiny hacky extract; use System.Text.Json in real code
                    var key = "\"script\"";
                    var i = jsonConfig.IndexOf(key, StringComparison.OrdinalIgnoreCase);
                    if (i >= 0)
                    {
                        var colon = jsonConfig.IndexOf(':', i);
                        var q1 = jsonConfig.IndexOf('"', colon + 1);
                        var q2 = jsonConfig.IndexOf('"', q1 + 1);
                        if (q1 >= 0 && q2 > q1) fromConfig = jsonConfig.Substring(q1 + 1, q2 - q1 - 1);
                    }
                }
            }
            catch { /* ignore */ }

            if (!string.IsNullOrWhiteSpace(fromConfig))
                return Path.GetFullPath(fromConfig);

            // plugin folder
            var dllDir = AppDomain.CurrentDomain.BaseDirectory; // or Assembly.GetExecutingAssembly().Location
            var scriptsDir = Path.Combine(dllDir, "Scripts");
            Directory.CreateDirectory(scriptsDir);
            return Path.Combine(scriptsDir, "workbook.py");
        }

        private dynamic TryGetFn(string name)
        {
            try
            {
                if (_scope.ContainsVariable(name))
                    return _scope.GetVariable(name);
            }
            catch { }
            return null;
        }

        private void TryGetStringVar(string varName, ref string target)
        {
            try
            {
                if (_scope.ContainsVariable(varName))
                {
                    var v = _scope.GetVariable(varName);
                    if (v != null) target = v.ToString();
                }
            }
            catch { }
        }

        public void Dispose()
        {
            try { _cts?.Cancel(); } catch { }
            _cts?.Dispose();
            _cts = null;

            _scope = null;
            _engine = null;
        }
    }
}
