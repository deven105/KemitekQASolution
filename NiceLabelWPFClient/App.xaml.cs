using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using Microsoft.Extensions.DependencyInjection;
using WeyuCore_H5;
using WeyuCore_H5.Models.DCMate;
using WeyuCore_H5.Models.JSR;

namespace NiceLabelWPFClient
{
    public partial class App : Application
    {
        public static IServiceProvider ServiceProvider { get; private set; }

        protected override void OnStartup(StartupEventArgs e)
        {
            try
            { 
                base.OnStartup(e);
                // 🔹 記錄應用程式啟動
                WeyuLogger<App>.Info("應用程式啟動");
                var serviceCollection = new ServiceCollection();
                ConfigureServices(serviceCollection);
                ServiceProvider = serviceCollection.BuildServiceProvider();

                var mainWindow = ServiceProvider.GetRequiredService<MainWindow>();
                mainWindow.WindowState = WindowState.Maximized;
                mainWindow.Show();
            }
            catch(Exception ex)
            { 
                WeyuLogger<App>.Error(ex.Message);
                throw;
            }
        }

        private void ConfigureServices(IServiceCollection services)
        {
            services.AddTransient<IDbConnection>(sp => new SqlConnection("WeYuConnection"));
            services.AddTransient<WeyuDBContext>();
            services.AddTransient<JSRService>();
            services.AddTransient<DCMateService>();
            services.AddTransient<MainWindow>();
        }
      

        protected override void OnExit(ExitEventArgs e)
        {
            // 🔹 記錄應用程式關閉
            WeyuLogger<App>.Info("應用程式關閉");
            base.OnExit(e);
        }
        private void Application_Startup(object sender, StartupEventArgs e)
        {
            // 啟動邏輯
        }
    }
    
}
