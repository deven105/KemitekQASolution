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
            Application.Current.Shutdown(); // 這才會觸發 OnExit
        }
    }

}
