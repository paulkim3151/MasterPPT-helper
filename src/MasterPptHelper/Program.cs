using System;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;

[assembly: AssemblyTitle("MasterPPT Helper")]
[assembly: AssemblyProduct("MasterPPT Helper")]
[assembly: AssemblyVersion("0.1.0.0")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.8")]

namespace MasterPptHelper
{
    internal static class Program
    {
        [STAThread]
        public static int Main(string[] args)
        {
            if(args.Length==1 && args[0]=="--licenses") {
                using(var reader=new StreamReader(Assembly.GetExecutingAssembly().GetManifestResourceStream("Pretendard.LICENSE.txt"))) {
                    return new Application().Run(new Window {Title="Pretendard · SIL Open Font License 1.1",
                        Width=720,Height=560,WindowStartupLocation=WindowStartupLocation.CenterScreen,
                        Content=new TextBox {Text=reader.ReadToEnd(),IsReadOnly=true,Padding=new Thickness(16),
                            TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto}});
                }
            }
            LoadLog.Startup("start");
            var settings=Preferences.Load();
            try {
                var app=new Application();
                var main=new MainWindow(settings);
                return app.Run(main.Window);
            } catch(Exception ex) {
                MessageBox.Show((settings.English ? "Cannot continue. Check the .NET Framework 4.8 installation and restart the helper." :
                    "실행을 계속할 수 없습니다. .NET Framework 4.8 설치 상태를 확인하고 다시 시작하세요.")+
                    "\n\n"+ex.GetBaseException().Message,"MasterPPT Helper",MessageBoxButton.OK,MessageBoxImage.Error);
                return 1;
            }
        }
    }
}
