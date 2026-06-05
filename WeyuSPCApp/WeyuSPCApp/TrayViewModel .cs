using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Input;
using System.Windows;

namespace WeyuSPCApp
{
    public class TrayViewModel
    {
        private readonly Window _mainWindow;

        public ICommand ShowWindowCommand { get; }
        public ICommand ExitCommand { get; }

        public TrayViewModel(Window mainWindow)
        {
            _mainWindow = mainWindow;
            ShowWindowCommand = new RelayCommand(ShowWindow);
            ExitCommand = new RelayCommand(ExitApp);
        }

        private void ShowWindow()
        {
            _mainWindow.Show();
            _mainWindow.WindowState = WindowState.Normal;
            _mainWindow.Activate();
        }

        private void ExitApp()
        {
            // 查找並終止所有 Excel 進程
            var excelProcesses = System.Diagnostics.Process.GetProcessesByName("EXCEL");
            foreach (var process in excelProcesses)
            {
                try
                {
                    process.Kill();
                }
                catch (Exception ex)
                {
                    // 處理可能的例外情況，例如無法終止進程
                    Console.WriteLine($"無法終止 Excel 進程: {ex.Message}");
                }
            }

            Application.Current.Shutdown(); // 這才會觸發 OnExit
        }

    }

}
