// FileProcessInfoViewModel.cs
using System.ComponentModel;
using System;
using WeyuSPCService;

public class FileProcessInfoViewModel : INotifyPropertyChanged
{
    private readonly FileProcessInfo _fileInfo;
    
    public string FilePath => _fileInfo.FilePath;
    public string FileName => _fileInfo.FileName;
    public string ProcessType => _fileInfo.ProcessType;
    public DateTime StartTime => _fileInfo.StartTime;
    public DateTime EndTime => _fileInfo.EndTime;
    
    private string _status;
    public string Status 
    { 
        get => _status;
        set
        {
            if (_status != value)
            {
                _status = value;
                OnPropertyChanged(nameof(Status));
            }
        }
    }
    
    private string _elapsedTime;
    public string ElapsedTime 
    { 
        get => _elapsedTime;
        set
        {
            if (_elapsedTime != value)
            {
                _elapsedTime = value;
                OnPropertyChanged(nameof(ElapsedTime));
            }
        }
    }
    
    public FileProcessInfoViewModel(FileProcessInfo fileInfo)
    {
        _fileInfo = fileInfo;
        _status = fileInfo.Status;
        _elapsedTime = fileInfo.ElapsedTime;
    }
    
    // 實現 INotifyPropertyChanged 接口
    public event PropertyChangedEventHandler PropertyChanged;
    protected void OnPropertyChanged(string propertyName)
    {
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
    }
}
