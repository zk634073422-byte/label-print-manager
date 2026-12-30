using System;
using System.Reflection;
using System.Windows.Forms;

[assembly: AssemblyTitle("标签打印管理系统 V3.0")]
[assembly: AssemblyDescription("标签打印管理系统")]
[assembly: AssemblyProduct("标签打印管理系统")]
[assembly: AssemblyVersion("3.0.0.0")]
[assembly: AssemblyFileVersion("3.0.0.0")]
[assembly: AssemblyInformationalVersion("标签打印管理系统 V3.0")]

namespace LabelTool
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += new System.Threading.ThreadExceptionEventHandler(OnThreadException);
            AppDomain.CurrentDomain.UnhandledException += new UnhandledExceptionEventHandler(OnUnhandledException);

            try
            {
                AppPaths.EnsureDirectories();
            ManagerStore.Initialize();
            Localization.Initialize(ManagerStore.Data.Options.Language);
            Localization.EnableUiTranslation();
            PrintLog.RewriteHeader();
                PrintLog.TrimExisting();
                TrialStatus trial = TrialService.GetStatus();
                if (!trial.Activated && trial.Expired)
                {
                    Localization.ShowMessageBox("试用期已结束（试用至 " + trial.LastTrialDay.ToString("yyyy-MM-dd") +
                                    "）。\r\n请激活后继续使用本系统。",
                        AppInfo.Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    using (ActivationForm f = new ActivationForm())
                    {
                        if (f.ShowDialog() != DialogResult.OK) return;
                    }
                    if (!TrialService.IsUsable()) return;
                }
            }
            catch (Exception ex)
            {
                Localization.ShowMessageBox("无法创建程序数据目录：\r\n" + ex.Message + "\r\n\r\n请把程序放在有写入权限的文件夹中。",
                    AppInfo.Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            try
            {
                Application.Run(new ManagerShellForm());
            }
            catch (Exception ex)
            {
                AppPaths.Log("FATAL: " + ex);
                Localization.ShowMessageBox("程序发生错误：\r\n" + ex.Message, AppInfo.Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        static void OnThreadException(object sender, System.Threading.ThreadExceptionEventArgs e)
        {
            AppPaths.Log("ThreadException: " + e.Exception);
            Localization.ShowMessageBox("操作出错：\r\n" + e.Exception.Message, AppInfo.Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        static void OnUnhandledException(object sender, UnhandledExceptionEventArgs e)
        {
            AppPaths.Log("UnhandledException: " + (e.ExceptionObject == null ? "(null)" : e.ExceptionObject.ToString()));
        }
    }
}
