using Avalonia.Controls;
using RimExtractorCore;
using MsBox.Avalonia;
using RimExtractorFace.Services;
using RimExtractorFace.Utils;
using RimExtractorFace.ViewModels;

namespace RimExtractorFace.Views;

public partial class MainWindow : Window
{
    private readonly MainWindowViewModel _viewModel;
    private readonly LogPrinter _logPrinter;

    public ILogPrinter LogPrinter => _logPrinter;

    public MainWindow()
    {
        InitializeComponent();
        
        _logPrinter = new LogPrinter(TextBlockLog, LogScrollViewer);
        
        foreach (var cachedMsg in Log.Messages)
        {
            _logPrinter.Append(cachedMsg);
        }
        
        // 1. 서비스 초기화 및 주입
        var dialogService = new DialogService(this);
        var storageService = new StorageService(this);
        var versionService = new UpdateCheckService();
        var extractionService = new ExtractionService();
        var processService = new ExternalProcessService();

        _viewModel = new MainWindowViewModel(
            dialogService,
            storageService,
            versionService,
            extractionService,
            processService);

        DataContext = _viewModel;
    }

    private async void ShowErrorMessageAndClose(string message)
    {
        var box = MessageBoxManager.GetMessageBoxStandard("에러 발생", message);
        await box.ShowAsync();
        Close();
    }
    
    
}