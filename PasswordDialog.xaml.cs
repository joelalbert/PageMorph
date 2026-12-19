using System.Windows;

namespace PageMorph;

public partial class PasswordDialog : Window
{
    string? _result;

    PasswordDialog(string name, int attempt)
    {
        InitializeComponent();
        Msg.Text = $"“{name}” is password-protected.";
        Err.Text = attempt > 0 ? "That password was incorrect. Try again." : "";
        Loaded += (_, _) => Box.Focus();
    }

    void Ok_Click(object sender, RoutedEventArgs e) { _result = Box.Password; DialogResult = true; }
    void Skip_Click(object sender, RoutedEventArgs e) { _result = null; DialogResult = false; }

    public static string? Ask(Window owner, string name, int attempt)
    {
        var d = new PasswordDialog(name, attempt) { Owner = owner };
        return d.ShowDialog() == true ? d._result : null;
    }
}
