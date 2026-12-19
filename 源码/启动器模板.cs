// ============================================================================
// FV清理工具箱 - 可执行文件启动器（C# 外壳）
// 开发设计者：jiang mengfan（蒋梦梵）
// 功能：把 PowerShell 主脚本（GZip + Base64）内嵌进 exe；启动时在内存中解压并
//       交由系统自带的 Windows PowerShell 5.1 引擎（STA 线程）执行，无需外部文件。
// 构建：由“构建.ps1”自动填入 ScriptGzBase64 并调用 csc.exe 编译。
// ============================================================================
using System;
using System.IO;
using System.IO.Compression;
using System.Management.Automation;
using System.Management.Automation.Runspaces;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyTitle("FV清理工具箱")]
[assembly: System.Reflection.AssemblyProduct("FV清理工具箱")]
[assembly: System.Reflection.AssemblyDescription("FV清理工具箱 v6.0.0 意式磨砂玻璃界面 - 电脑健康检测、安全清理、网络诊断与接口端口探测")]
[assembly: System.Reflection.AssemblyCompany("jiang mengfan")]
[assembly: System.Reflection.AssemblyCopyright("Copyright (C) jiang mengfan. Licensed under GNU Affero General Public License v3.0 (AGPL-3.0).")]
[assembly: System.Reflection.AssemblyVersion("6.0.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("6.0.0.0")]

static class Program
{
    // 内嵌 PowerShell 主脚本（UTF-8 原文 → GZip 压缩 → Base64），构建时由脚本填入
    const string ScriptGzBase64 = /*__SCRIPT_GZ_B64__*/"";
    // 内嵌完整源代码文本（AGPL-3.0 开源交付），运行时写入资料文件夹的「完整源代码_开源.txt」
    const string FullSourceGzBase64 = /*__FULL_SOURCE_GZ_B64__*/"";

    [STAThread]
    static int Main(string[] args)
    {
        try
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            // 把 exe 路径与命令行参数通过环境变量传递给内嵌脚本
            string exePath = System.Reflection.Assembly.GetExecutingAssembly().Location;
            Environment.SetEnvironmentVariable("FV_EXE_PATH", exePath);
            string argLine = string.Join(" ", args);
            if (!string.IsNullOrEmpty(argLine)) Environment.SetEnvironmentVariable("FV_ARGS", argLine);

            string script = Decompress(ScriptGzBase64);
            string fullSource = "";
            try { if (!string.IsNullOrEmpty(FullSourceGzBase64)) fullSource = Decompress(FullSourceGzBase64); } catch { }
            Runspace rs = RunspaceFactory.CreateRunspace();
            rs.ApartmentState = ApartmentState.STA;
            rs.Open();
            // 把完整源代码文本传入脚本运行空间，供启动时生成「完整源代码_开源.txt」
            if (!string.IsNullOrEmpty(fullSource)) rs.SessionStateProxy.SetVariable("FV_FULL_SOURCE_TEXT", fullSource);
            PowerShell ps = PowerShell.Create();
            ps.Runspace = rs;
            ps.AddScript(script, false);
            var results = ps.Invoke();

            bool hadErrors = ps.HadErrors;
            StringBuilder errText = new StringBuilder();
            foreach (var e in ps.Streams.Error) errText.AppendLine(e.ToString());
            if (hadErrors && errText.Length > 0) WriteTempLog("fv_toolbox_error.log", errText.ToString());

            if (argLine.IndexOf("-SelfTest", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                StringBuilder sb = new StringBuilder();
                foreach (var r in results) { if (r != null) sb.AppendLine(r.ToString()); }
                sb.AppendLine("HadErrors=" + hadErrors);
                if (errText.Length > 0) sb.AppendLine(errText.ToString());
                File.WriteAllText(Path.Combine(Path.GetTempPath(), "fv_toolbox_selftest.txt"), sb.ToString(), new UTF8Encoding(false));
            }
            try { rs.Close(); rs.Dispose(); } catch { }
            return hadErrors ? 2 : 0;
        }
        catch (Exception ex)
        {
            WriteTempLog("fv_toolbox_crash.log", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + ex.ToString());
            try
            {
                MessageBox.Show("程序启动失败：\r\n" + ex.Message, "FV清理工具箱", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch { }
            return 1;
        }
    }

    // 解压内嵌脚本
    static string Decompress(string base64)
    {
        byte[] data = Convert.FromBase64String(base64);
        using (MemoryStream ms = new MemoryStream(data))
        using (GZipStream gz = new GZipStream(ms, CompressionMode.Decompress))
        using (StreamReader sr = new StreamReader(gz, Encoding.UTF8))
        {
            return sr.ReadToEnd();
        }
    }

    // 把启动阶段的错误写到临时目录，便于排查
    static void WriteTempLog(string fileName, string content)
    {
        try
        {
            string path = Path.Combine(Path.GetTempPath(), fileName);
            File.AppendAllText(path, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + content + "\r\n", new UTF8Encoding(false));
        }
        catch { }
    }
}