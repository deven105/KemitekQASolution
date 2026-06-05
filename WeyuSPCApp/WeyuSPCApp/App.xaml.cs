using Hardcodet.Wpf.TaskbarNotification;
using Microsoft.Extensions.DependencyInjection;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;
using System.Threading;
using System.Windows;
using WeyuCore_H5;
using WeyuCore_H5.Models.DCMate;
using WeyuCore_H5.Models.JSR;
using WeyuModels;
using WeyuSPCService;


namespace WeyuSPCApp
{
    /// <summary>
    /// App.xaml 的互動邏輯
    /// </summary>
    public partial class App : Application
    {
        private TaskbarIcon _trayIcon;
        private MainWindow _mainWindow;
        public static IServiceProvider ServiceProvider { get; private set; }
        private static Mutex _mutex;
        private const string MutexName = "Global\\WeyuSPCApp";

        protected override void OnStartup(StartupEventArgs e)
        {
            try
            {
                bool createdNew;
                _mutex = new Mutex(true, MutexName, out createdNew);
                if (!createdNew)
                {
                    ShowMessageBox("應用程式已經啟動，無需重複啟動。");
                    Shutdown();
                    return;
                }

                WeyuLogger<MainWindow>.SetLogOutput(new ConsoleLogOutput());

                base.OnStartup(e);
                var services = new ServiceCollection();
                ConfigureServices(services);
                ServiceProvider = services.BuildServiceProvider();
                _mainWindow = new MainWindow();
                _mainWindow.Show(); // 預設顯示

                _trayIcon = (TaskbarIcon)FindResource("TrayIcon");
                _trayIcon.DataContext = new TrayViewModel(_mainWindow);
                InitializeTrayMenu(_trayIcon);
                WeyuLogger<App>.Info("SPCWorker App 註冊");
            }
            catch (Exception ex)
            {
                WeyuLogger<App>.Error("❌ SPCWorker App 註冊失敗", ex);
            }
        }
         private void ConfigureServices(IServiceCollection services)
        {
            services.AddTransient<IDbConnection>(sp => new SqlConnection("WeYuConnection"));
            services.AddTransient<WeyuDBContext>();
            services.AddTransient<DCMateService>();
            services.AddTransient<JSRService>();
            services.AddTransient<FileParseService>();
            services.AddTransient<SpcWorker>(); // 實作主要邏輯
            services.AddTransient<SpcUploader>();  //SpcUploader
        }
        protected override void OnExit(ExitEventArgs e)
        {
            _trayIcon.Dispose();
            _mutex?.ReleaseMutex();
            base.OnExit(e);
        }
        private void InitializeTrayMenu(TaskbarIcon trayIcon)
        {
            trayIcon.TrayRightMouseUp += (s, e) =>
            {
                var contextMenu = trayIcon.ContextMenu;
                if (contextMenu != null)
                {
                    contextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.MousePoint;
                    contextMenu.IsOpen = true;
                }
            };
        }

        private void ShowMessageBox(string message, string title = "提示")
        {
            MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }
}
