using System;
using System.Windows.Forms;

namespace SVAI;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        ApplicationConfiguration.Initialize();
        Application.Run(new JournalForm());
    }
}