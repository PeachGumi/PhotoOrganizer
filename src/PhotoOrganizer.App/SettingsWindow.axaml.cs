using Avalonia.Controls;

namespace PhotoOrganizer.App;

public sealed partial class SettingsWindow : Window
{
    public SettingsWindow()
    {
        InitializeComponent();
    }

    public SettingsWindow(MainWindowViewModel viewModel) : this()
    {
        DataContext = viewModel;
    }
}
