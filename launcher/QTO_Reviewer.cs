using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace QtoReviewerLauncher
{
    static class Program
    {
        private const string AppTitle = "수량산출서 자동검토 프로그램 (QTO Reviewer)";
        private const string PythonInstallerUrl = "https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe";
        private const string PythonDownloadPage = "https://www.python.org/downloads/";

        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            try { ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072 | SecurityProtocolType.Tls12; } catch { }

            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string runScript = Path.Combine(baseDir, "run_review.py");
            if (!File.Exists(runScript))
            {
                MessageBox.Show(
                    "실행 파일(run_review.py)을 찾을 수 없습니다.\n압축을 푼 폴더 안에 QTO_Reviewer.exe가 함께 있어야 합니다.",
                    AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Error
                );
                return;
            }

            // 0) Portable mode (ZERO Python installation required!):
            //    If bundled runtime\pythonw.exe (or runtime\python.exe) exists next to QTO_Reviewer.exe,
            //    launch immediately with zero popups and zero system checks.
            string bundledPythonw = Path.Combine(baseDir, "runtime", "pythonw.exe");
            string bundledPython = Path.Combine(baseDir, "runtime", "python.exe");
            if (File.Exists(bundledPythonw) || File.Exists(bundledPython))
            {
                string portableExe = File.Exists(bundledPython) ? bundledPython : bundledPythonw;
                LaunchApp(portableExe, baseDir, runScript, args);
                return;
            }

            string pythonExe = FindWorkingPython();
            if (string.IsNullOrEmpty(pythonExe))
            {
                var choice = MessageBox.Show(
                    "이 PC에 Python이 설치되어 있지 않습니다.\n\n" +
                    "■ 설치 항목: Python 3.12 공식 무료 버전 (python.org) + 필수 구성요소\n" +
                    "■ 설치 위치: 현재 사용자 폴더 (관리자 권한 불필요, 언제든 제어판에서 제거 가능)\n" +
                    "■ 소요 시간: 약 1~2분 (최초 1회)\n\n" +
                    "사용자 동의 후에만 설치를 진행합니다.\n" +
                    "지금 설치하고 프로그램을 실행할까요?\n" +
                    "([아니오]를 누르면 아무것도 설치하지 않고 종료합니다.)",
                    AppTitle + " — Python 설치 동의",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2
                );
                if (choice != DialogResult.Yes)
                    return;

                pythonExe = RunSetupWithProgress(baseDir, needPython: true, existingPython: null);
                if (string.IsNullOrEmpty(pythonExe))
                    return;
            }
            else if (!HasRequiredPackages(pythonExe))
            {
                var pkgChoice = MessageBox.Show(
                    "최초 실행을 위해 필수 파이썬 구성요소(openpyxl, lxml, ezdxf, pywebview) 설치가 필요합니다.\n\n" +
                    "지금 설치하고 프로그램을 실행할까요?\n" +
                    "([아니오]를 누르면 아무것도 설치하지 않고 종료합니다.)",
                    AppTitle + " — 필수 구성요소 설치 동의",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button1
                );
                if (pkgChoice != DialogResult.Yes)
                    return;

                pythonExe = RunSetupWithProgress(baseDir, needPython: false, existingPython: pythonExe);
                if (string.IsNullOrEmpty(pythonExe))
                    return;
            }

            LaunchApp(pythonExe, baseDir, runScript, args);
        }

        private static string QuoteWinArg(string a)
        {
            if (string.IsNullOrEmpty(a)) return "\"\"";
            // Properly escape quotes and trailing backslashes for Windows CommandLineToArgvW
            var sb = new System.Text.StringBuilder("\"");
            int bs = 0;
            foreach (char ch in a)
            {
                if (ch == '\\')
                {
                    bs++;
                }
                else if (ch == '"')
                {
                    sb.Append('\\', bs * 2 + 1);
                    sb.Append('"');
                    bs = 0;
                }
                else
                {
                    if (bs > 0) sb.Append('\\', bs);
                    bs = 0;
                    sb.Append(ch);
                }
            }
            if (bs > 0) sb.Append('\\', bs * 2);
            sb.Append('"');
            return sb.ToString();
        }

        private static int ParsePyVersionKey(string s)
        {
            if (string.IsNullOrEmpty(s)) return 0;
            // Extract numeric major/minor from strings like 'Python312', 'pythoncore-3.14-64', '3.12'
            var m = System.Text.RegularExpressions.Regex.Match(s, @"3\.(\d{1,2})");
            if (m.Success)
                return 300 + int.Parse(m.Groups[1].Value);
            var m2 = System.Text.RegularExpressions.Regex.Match(s, @"Python3(\d{1,2})", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (m2.Success)
                return 300 + int.Parse(m2.Groups[1].Value);
            return 0;
        }

        private static void LaunchApp(string pythonExe, string baseDir, string runScript, string[] args)
        {
            string pyDir = Path.GetDirectoryName(pythonExe) ?? "";
            string pythonw = Path.Combine(pyDir, "pythonw.exe");
            string runner = File.Exists(pythonw) ? pythonw : pythonExe;

            string extraArgs = "";
            if (args != null && args.Length > 0)
            {
                var escaped = new List<string>();
                foreach (string a in args)
                {
                    escaped.Add(QuoteWinArg(a));
                }
                extraArgs = " " + string.Join(" ", escaped.ToArray());
            }

            var psi = new ProcessStartInfo
            {
                FileName = runner,
                Arguments = QuoteWinArg(runScript) + extraArgs,
                WorkingDirectory = baseDir,
                UseShellExecute = false,
                CreateNoWindow = true,
            };
            try
            {
                Process.Start(psi);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "프로그램을 시작하지 못했습니다:\n" + ex.Message,
                    AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Error
                );
            }
        }

        private static string FindWorkingPython()
        {
            var candidates = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            Action<string> addCand = (p) =>
            {
                if (string.IsNullOrEmpty(p)) return;
                try
                {
                    string full = Path.GetFullPath(p);
                    if (seen.Add(full) && File.Exists(full))
                    {
                        var fi = new FileInfo(full);
                        // Skip 0-byte Windows Store app execution alias stubs
                        if (fi.Length > 0)
                            candidates.Add(full);
                    }
                }
                catch { }
            };

            // 1) Standard per-user python.org & Python Install Manager locations (newest first)
            string localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            AddPythonGlobs(Path.Combine(localApp, "Programs", "Python"), "Python3*", addCand);
            AddPythonGlobs(Path.Combine(localApp, "Python"), "pythoncore-3*", addCand);

            // 2) System-wide locations
            AddPythonGlobs(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Python3*", addCand);
            AddPythonGlobs(@"C:\", "Python3*", addCand);

            // 3) Windows Registry (HKCU & HKLM)
            AddRegistryPythons(Registry.CurrentUser, addCand);
            AddRegistryPythons(Registry.LocalMachine, addCand);

            // 4) PATH environment variable (excluding WindowsApps stub folder last)
            string pathEnv = Environment.GetEnvironmentVariable("PATH") ?? "";
            foreach (string rawDir in pathEnv.Split(';'))
            {
                string d = rawDir.Trim().Trim('"');
                if (string.IsNullOrEmpty(d)) continue;
                if (d.IndexOf("WindowsApps", StringComparison.OrdinalIgnoreCase) >= 0) continue;
                addCand(Path.Combine(d, "python.exe"));
            }

            foreach (string cand in candidates)
            {
                if (VerifyPython3(cand))
                    return cand;
            }
            return null;
        }

        private static void AddPythonGlobs(string parentDir, string pattern, Action<string> addCand)
        {
            try
            {
                if (!Directory.Exists(parentDir)) return;
                string[] dirs = Directory.GetDirectories(parentDir, pattern);
                Array.Sort(dirs, (a, b) =>
                {
                    int cmp = ParsePyVersionKey(Path.GetFileName(b)).CompareTo(ParsePyVersionKey(Path.GetFileName(a)));
                    return cmp != 0 ? cmp : StringComparer.OrdinalIgnoreCase.Compare(b, a);
                });
                foreach (string d in dirs)
                {
                    addCand(Path.Combine(d, "python.exe"));
                }
            }
            catch { }
        }

        private static void AddRegistryPythons(RegistryKey root, Action<string> addCand)
        {
            try
            {
                using (RegistryKey core = root.OpenSubKey(@"SOFTWARE\Python\PythonCore"))
                {
                    if (core == null) return;
                    string[] vers = core.GetSubKeyNames();
                    Array.Sort(vers, (a, b) =>
                    {
                        int cmp = ParsePyVersionKey(b).CompareTo(ParsePyVersionKey(a));
                        return cmp != 0 ? cmp : StringComparer.OrdinalIgnoreCase.Compare(b, a);
                    });
                    foreach (string v in vers)
                    {
                        using (RegistryKey ip = core.OpenSubKey(v + @"\InstallPath"))
                        {
                            if (ip == null) continue;
                            string exe = ip.GetValue("ExecutablePath") as string;
                            if (!string.IsNullOrEmpty(exe)) addCand(exe);
                            string dir = ip.GetValue(null) as string;
                            if (!string.IsNullOrEmpty(dir)) addCand(Path.Combine(dir, "python.exe"));
                        }
                    }
                }
            }
            catch { }
        }

        private static bool VerifyPython3(string pythonExe)
        {
            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = pythonExe,
                    Arguments = "--version",
                    UseShellExecute = false,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    CreateNoWindow = true,
                };
                using (var p = Process.Start(psi))
                {
                    if (p == null) return false;
                    var outBuf = new System.Text.StringBuilder();
                    p.OutputDataReceived += (s, e) => { if (e.Data != null) lock (outBuf) outBuf.AppendLine(e.Data); };
                    p.ErrorDataReceived += (s, e) => { if (e.Data != null) lock (outBuf) outBuf.AppendLine(e.Data); };
                    p.BeginOutputReadLine();
                    p.BeginErrorReadLine();
                    if (!p.WaitForExit(5000)) { try { p.Kill(); } catch { } return false; }
                    p.WaitForExit();
                    string outStr;
                    lock (outBuf) outStr = outBuf.ToString();
                    return p.ExitCode == 0 && outStr.IndexOf("Python 3.", StringComparison.OrdinalIgnoreCase) >= 0;
                }
            }
            catch
            {
                return false;
            }
        }

        private static bool HasRequiredPackages(string pythonExe)
        {
            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = pythonExe,
                    Arguments = "-c \"import importlib.util, sys; mods=('openpyxl','lxml','ezdxf','webview'); sys.exit(0 if all(importlib.util.find_spec(m) for m in mods) else 1)\"",
                    UseShellExecute = false,
                    CreateNoWindow = true,
                };
                using (var p = Process.Start(psi))
                {
                    if (p == null) return false;
                    if (!p.WaitForExit(10000)) { try { p.Kill(); } catch { } return false; }
                    return p.ExitCode == 0;
                }
            }
            catch
            {
                return false;
            }
        }

        private static string RunSetupWithProgress(string baseDir, bool needPython, string existingPython)
        {
            string resolvedPython = existingPython;
            string errorMessage = null;

            using (var form = new Form())
            {
                form.Text = AppTitle + " — 최초 준비 중";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MaximizeBox = false;
                form.MinimizeBox = false;
                form.ControlBox = false;
                form.Width = 460;
                form.Height = 165;
                form.BackColor = Color.White;

                var lblTitle = new Label
                {
                    Text = needPython ? "Python 및 필수 구성요소를 자동으로 설치하고 있습니다..." : "필수 구성요소를 최초 1회 설치하고 있습니다...",
                    Font = new Font("Malgun Gothic", 10f, FontStyle.Bold),
                    ForeColor = Color.FromArgb(31, 78, 120),
                    Location = new Point(20, 18),
                    AutoSize = true,
                };
                var lblStatus = new Label
                {
                    Text = "잠시만 기다려 주세요 (창을 닫지 마세요)...",
                    Font = new Font("Malgun Gothic", 9f),
                    ForeColor = Color.FromArgb(71, 85, 105),
                    Location = new Point(20, 48),
                    Size = new Size(410, 24),
                };
                var bar = new ProgressBar
                {
                    Style = ProgressBarStyle.Marquee,
                    MarqueeAnimationSpeed = 30,
                    Location = new Point(20, 82),
                    Size = new Size(405, 22),
                };
                form.Controls.Add(lblTitle);
                form.Controls.Add(lblStatus);
                form.Controls.Add(bar);

                Action<string> setStatus = (msg) =>
                {
                    try { form.BeginInvoke((Action)(() => lblStatus.Text = msg)); } catch { }
                };

                form.Shown += (s, e) =>
                {
                    var th = new Thread(() =>
                    {
                        try
                        {
                            if (needPython)
                            {
                                setStatus("1/3. Python 3.12 공식 설치 파일 다운로드 중 (약 26MB)...");
                                bool installed = InstallPythonFromOfficialUrl(setStatus);
                                if (!installed)
                                {
                                    setStatus("1/3. Windows winget으로 Python 설치 시도 중...");
                                    installed = InstallPythonViaWinget();
                                }
                                resolvedPython = FindWorkingPython();
                                if (string.IsNullOrEmpty(resolvedPython))
                                {
                                    errorMessage =
                                        "Python 자동 설치를 완료하지 못했습니다 (오프라인 또는 사내 보안 차단 가능).\n\n" +
                                        "확인 버튼을 누르면 공식 Python 다운로드 페이지가 열립니다.\n" +
                                        "설치 시 아래쪽 'Add python.exe to PATH'를 체크한 뒤 다시 실행해 주세요.";
                                    return;
                                }
                            }

                            string reqFile = Path.Combine(baseDir, "requirements.txt");
                            if (File.Exists(reqFile))
                            {
                                setStatus(needPython ? "3/3. 필수 패키지 설치 중 (약 20~40초 소요)..." : "필수 패키지 설치 중 (약 20~40초 소요)...");
                                RunSilentProcess(resolvedPython, "-m pip install --upgrade pip", 120000);
                                int rc = RunSilentProcess(resolvedPython, "-m pip install -r \"" + reqFile + "\"", 300000);
                                if (rc != 0 && !HasRequiredPackages(resolvedPython))
                                {
                                    errorMessage = "필수 파이썬 패키지 설치에 실패했습니다.\n인터넷 연결 상태를 확인한 뒤 다시 실행해 주세요.";
                                    resolvedPython = null;
                                    return;
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            errorMessage = "자동 설치 중 오류가 발생했습니다:\n" + ex.Message;
                            resolvedPython = null;
                        }
                        finally
                        {
                            try { form.BeginInvoke((Action)(() => form.Close())); } catch { }
                        }
                    });
                    th.IsBackground = true;
                    th.Start();
                };

                form.ShowDialog();
            }

            if (!string.IsNullOrEmpty(errorMessage))
            {
                MessageBox.Show(errorMessage, AppTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                if (needPython && string.IsNullOrEmpty(resolvedPython))
                {
                    try { Process.Start(new ProcessStartInfo(PythonDownloadPage) { UseShellExecute = true }); } catch { }
                }
                return null;
            }
            return resolvedPython;
        }

        private static bool InstallPythonFromOfficialUrl(Action<string> setStatus)
        {
            string tmpInstaller = Path.Combine(Path.GetTempPath(), "qto_python_3_12_installer.exe");
            try
            {
                using (var wc = new WebClient())
                {
                    wc.Headers.Add("User-Agent", "QTO-Reviewer-Launcher/2.3");
                    wc.DownloadFile(PythonInstallerUrl, tmpInstaller);
                }
                if (!File.Exists(tmpInstaller) || new FileInfo(tmpInstaller).Length < 5000000)
                    return false;

                setStatus("2/3. Python 3.12 자동 설치 중 (잠시만 기다려 주세요)...");
                int rc = RunSilentProcess(
                    tmpInstaller,
                    "/quiet InstallAllUsers=0 PrependPath=1 Include_test=0 Include_doc=0 Include_pip=1",
                    300000
                );
                return rc == 0;
            }
            catch
            {
                return false;
            }
            finally
            {
                try { if (File.Exists(tmpInstaller)) File.Delete(tmpInstaller); } catch { }
            }
        }

        private static bool InstallPythonViaWinget()
        {
            try
            {
                int rc = RunSilentProcess(
                    "winget",
                    "install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements",
                    300000
                );
                return rc == 0;
            }
            catch
            {
                return false;
            }
        }

        private static int RunSilentProcess(string fileName, string arguments, int timeoutMs)
        {
            var psi = new ProcessStartInfo
            {
                FileName = fileName,
                Arguments = arguments,
                UseShellExecute = false,
                CreateNoWindow = true,
            };
            using (var p = Process.Start(psi))
            {
                if (p == null) return -1;
                if (!p.WaitForExit(timeoutMs))
                {
                    try { p.Kill(); } catch { }
                    return -2;
                }
                return p.ExitCode;
            }
        }
    }
}
