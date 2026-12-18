using System;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;

[assembly: AssemblyTitle("MasterPPT Helper")]
[assembly: AssemblyProduct("MasterPPT Helper")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.8")]

namespace MasterPptHelper
{
    internal static class Program
    {
        [STAThread]
        public static int Main(string[] args)
        {
            if(args.Length>0 && args[0]=="--apply-update") {
                try {return UpdateInstaller.Run(args);} catch(Exception) {return 2;}
            }
            if(args.Length==1 && args[0]=="--update-probe") {
                try {
                    var probe=new Application{ShutdownMode=ShutdownMode.OnExplicitShutdown};
                    var view=new MainWindow(new Preferences(),false);
                    view.Window.Measure(new Size(1024,680));
                    view.Window.Close();probe.Shutdown();
                    return 0;
                } catch(Exception) {return 1;}
            }
            if(args.Length==1 && args[0]=="--licenses") {
                using(var reader=new StreamReader(Assembly.GetExecutingAssembly().GetManifestResourceStream("Pretendard.LICENSE.txt"))) {
                    return new Application().Run(new Window {Title="Pretendard · SIL Open Font License 1.1",
                        Width=720,Height=560,WindowStartupLocation=WindowStartupLocation.CenterScreen,
                        Content=new TextBox {Text=reader.ReadToEnd(),IsReadOnly=true,Padding=new Thickness(16),
                            TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto}});
                }
            }
            LoadLog.Startup("start "+BuildInfo.Description);
            var settings=Preferences.Load();
            bool updating=args.Length==1 && args[0]=="--after-update";
            try {
                var app=new Application();
                var main=new MainWindow(settings);
                main.Window.ContentRendered+=delegate {updating=false;};
                return app.Run(main.Window);
            } catch(Exception ex) {
                if(updating)return 1; // Let the waiting worker restore the previous EXE.
                MessageBox.Show((settings.English ? "Cannot continue. Check the .NET Framework 4.8 installation and restart the helper." :
                    "실행을 계속할 수 없습니다. .NET Framework 4.8 설치 상태를 확인하고 다시 시작하세요.")+
                    "\n\n"+ex.GetBaseException().Message,"MasterPPT Helper",MessageBoxButton.OK,MessageBoxImage.Error);
                return 1;
            }
        }
    }
}
