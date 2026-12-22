namespace WinFormsApp2
{
  internal static class Program
  {
    /// <summary>
    ///  The main entry point for the application.
    /// </summary>
    [STAThread]
    static void Main()
    {
      // To customize application configuration such as set high DPI settings or default font,
      //Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("ko-KR");
      //Thread.CurrentThread.CurrentUICulture = new System.Globalization.CultureInfo("ko-KR");
      // see https://aka.ms/applicationconfiguration.
      ApplicationConfiguration.Initialize();
      var args = Environment.GetCommandLineArgs();
      if (args.Length >= 4 && args[1] == "--probe")
      {
        SpillProbe.SpillPivotProbe.Run(args[2], args[3], args.Length >= 5 ? args[4] : null);
        return;
      }
      Application.Run(new Form1());

    }
  }
}