using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows;
using ExcelMerge.GUI.Commands;
using ExcelMerge.GUI.Settings;

namespace ExcelMerge.GUI
{
    public partial class App : Application
    {
        public ApplicationSetting Setting { get; private set; }
        public CommandLineOption CommandLineOption { get; private set; }

        public event Action OnSettingUpdated;

        [STAThread()]
        public static void Main()
        {
            App app = new App();
            app.InitializeComponent();
            app.Setting = ApplicationSetting.Load();
            app.Setting.EnsureCulture();
            app.UpdateResourceCulture();

            if (app.Setting.Ensure())
                app.Setting.Save();

            app.Run();
        }

        public static App Instance
        {
            get { return (App)Current; }
        }

        protected override void OnStartup(StartupEventArgs e)
        {
            AppDomain.CurrentDomain.UnhandledException += CurrentDomain_UnhandledException;

            base.OnStartup(e);

            var args = Environment.GetCommandLineArgs().Skip(1).ToList();
            if (!args.Any())
                args.Add(CommandType.Diff.ToString());

            CommandLineOption = new CommandLineOption();

            var command = CreateCommand(args.ToArray());
            command.ValidateOption();
            command.Execute();
        }

        private void StoreOption()
        {
            EMEnvironmentValue.Set("SRC", CommandLineOption.SrcPath);
            EMEnvironmentValue.Set("DST", CommandLineOption.DstPath);
        }

        private ICommand CreateCommand(string[] args)
        {
            if (CommandLine.Parser.Default.ParseArguments(args, CommandLineOption))
            {
                StoreOption();
                CommandLineOption.ConvertToFullPath();
                return CommandFactory.Create(CommandLineOption);
            }

            throw new Exceptions.ExcelMergeException(true, $"Invalid argument.\nargument:\n{string.Join(" ", args)}");
        }

        private void CurrentDomain_UnhandledException(object sender, UnhandledExceptionEventArgs e)
        {
            var exception = e.ExceptionObject as Exception;
            if (exception != null)
            {
                bool showDialog = true;
                bool executeExternalCommand = true;
                if (exception is Exceptions.ExcelMergeException)
                    showDialog = (exception as Exceptions.ExcelMergeException).ShowDialog;

                if (showDialog)
                {
                    // 不要把完整堆栈塞进 MessageBox：文本过长会把弹窗撑满全屏，
                    // 按钮被挤出屏幕且难以拖动。详细堆栈仅用于日志/调试，此处只展示摘要。
                    var message = string.Format(GUI.Properties.Resources.Msg_UnhandledError, exception.Message);
                    var result = MessageBox.Show(message, GUI.Properties.Resources.Title_ProgramError, MessageBoxButton.YesNo, MessageBoxImage.Error);
                    executeExternalCommand = result == MessageBoxResult.Yes;
                }

                if (executeExternalCommand)
                    ExecuteExternalCommand();
            }

            Environment.Exit(-1);
        }

        public void ExecuteExternalCommand()
        {
            var command = Setting.ExternalCommands.FirstOrDefault(c => c.Name == CommandLineOption.ExternalCommand);
            if (command == null)
                return;

            command.Execute(CommandLineOption.WaitExternalCommand);
        }

        public void UpdateSetting(ApplicationSetting setting)
        {
            Setting = setting.DeepClone();

            if (OnSettingUpdated == null)
                OnSettingUpdated += () => { };

            OnSettingUpdated();
        }

        public void UpdateRecentFiles(string srcPath, string dstPath)
        {
            var updated = Setting.RecentFileSets.ToList();
            var key = srcPath + "|" + dstPath;
            var index = updated.IndexOf(key);
            if (index >= 0)
            {
                updated.RemoveAt(index);
                updated.Insert(0, key);
            }
            else
            {
                updated.Insert(0, srcPath + "|" + dstPath);
            }

            while (updated.Count > 20)
            {
                updated.RemoveAt(updated.Count - 1);
            }

            Setting.RecentFileSets = new System.Collections.ObjectModel.ObservableCollection<string>(updated);
            Setting.Save();
        }

        public void UpdateResourceCulture()
        {
            if (string.IsNullOrEmpty(Setting.Culture))
                return;

            var culture = CreateCultureOrDefault(Setting.Culture);

            // 默认中文；如果中文卫星程序集缺失/损坏，按需求回退到英文。
            // 其他非回退语言（如日语）缺少资源时也走同一回退，避免界面语言与设置不一致。
            // 回退只影响本次运行的资源解析，不覆盖用户偏好；资源恢复后下次启动会自动用回中文。
            if (!IsFallbackCulture(culture) && !IsCultureResourceAvailable(culture))
                culture = new CultureInfo(ApplicationSetting.FallbackCulture);

            if (GUI.Properties.Resources.Culture != null)
            {
                if (GUI.Properties.Resources.Culture.Name == culture.Name)
                    return;

                MessageBox.Show(GUI.Properties.Resources.Message_Reboot);
            }

            GUI.Properties.Resources.Culture = culture;
        }

        private static CultureInfo CreateCultureOrDefault(string name)
        {
            try
            {
                return new CultureInfo(name);
            }
            catch (CultureNotFoundException)
            {
                return new CultureInfo(ApplicationSetting.FallbackCulture);
            }
        }

        private static bool IsFallbackCulture(CultureInfo culture)
        {
            return string.Equals(
                culture.Name, ApplicationSetting.FallbackCulture, StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsCultureResourceAvailable(CultureInfo culture)
        {
            try
            {
                // tryParents=false：只认该语言自己的卫星程序集，
                // 不把英文中立资源误判成“中文资源可用”。
                return GUI.Properties.Resources.ResourceManager.GetResourceSet(culture, true, false) != null;
            }
            catch
            {
                return false;
            }
        }

        public IEnumerable<string> GetRecentFiles()
        {
            return Setting.RecentFileSets.SelectMany(f => f.Split('|'));
        }

        public IEnumerable<string> GetRecentSrcFiles()
        {
            return Setting.RecentFileSets.Select(f => f.Split('|').ElementAtOrDefault(0));
        }

        public IEnumerable<string> GetRecentDstFiles()
        {
            return Setting.RecentFileSets.Select(f => f.Split('|').ElementAtOrDefault(1));
        }

        public IEnumerable<Tuple<string, string>> GetRecentFileSets()
        {
            return Setting.RecentFileSets.Select(f =>
            {
                var files = f.Split('|');
                return Tuple.Create(files.ElementAtOrDefault(0), files.ElementAtOrDefault(1));
            });
        }

        public bool KeepFileHistory
        {
            get { return CommandLineOption.KeepFileHistory; }
        }
    }
}
