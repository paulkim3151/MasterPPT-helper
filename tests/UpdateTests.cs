using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace MasterPptHelper
{
    // Use an isolated cache, preferences and transport even with the real WPF timer running.
    internal sealed partial class MainWindow
    {
        internal MainWindow(Func<Dispatcher,PowerPointBridge> factory,UpdateFeed feed,string dir)
            :this(new Preferences{DisableUpdateChecks=true},true,factory)
        {
            settingsPath=Path.Combine(dir,"settings.json");
            updateDir=dir;
            createFeed=()=>feed;
            new WindowInteropHelper(Window).EnsureHandle();
            updateTimer.Start();
        }
        internal Button CheckButton {get {return check;}}
        internal Button DownloadButton {get {return download;}}
        internal Button InstallButton {get {return install;}}
        internal string UpdateHint {get {return updateHint.Text;}}
        internal ProgressBar SyncBar {get {return syncBar;}}
    }

    internal static partial class Tests
    {
        static void Reject(Action action,string label)
        {
            try { action(); }
            catch(Exception ex) {
                if(!(ex is CryptographicException || ex is InvalidDataException ||
                    ex is OperationCanceledException || ex is InvalidOperationException))throw;
                Check(true,label);return;
            }
            throw new Exception("Not rejected: "+label);
        }
        static void VerifyPackage(string dir)
        {
            var json=Path.Combine(dir,"latest.json");
            var info=new UpdateFeed().Verify(File.ReadAllBytes(json),File.ReadAllBytes(json+".sig"));
            string exe=Path.Combine(dir,UpdateFeed.Asset);
            Check(FileVersionInfo.GetVersionInfo(exe).ProductVersion.Split('+')[0]==info.version,"manifest matches EXE version");
            Check(new FileInfo(exe).Length==info.size && UpdateFeed.Digest(File.ReadAllBytes(exe))==info.sha256,"package digest");
            using(var probe=Process.Start(new ProcessStartInfo(exe,"--update-probe"){UseShellExecute=false}))
                Check(probe.WaitForExit(20000) && probe.ExitCode==0,"headless EXE startup");
        }
        static void UpgradeFixture(string package)
        {
            string id=Guid.NewGuid().ToString("N");
            string dir=Path.Combine(work,"fixture-"+id);
            Directory.CreateDirectory(dir);
            foreach(var item in new[]{UpdateFeed.Asset,"latest.json","latest.json.sig"})
                File.Copy(Path.Combine(package,item),Path.Combine(dir,item));
            string source=Path.Combine(work,"..","release",UpdateFeed.Asset);
            string installed=Path.Combine(dir,"installed.exe");
            File.Copy(source,installed);
            var info=JsonFile.Read<ReleaseInfo>(Path.Combine(dir,"latest.json"));
            Check(AppVersion.Accept(BuildInfo.Version,info.version,true),"fixture is newer");
            foreach(string version in new[]{info.version,"restore"}) {
                using(var worker=Process.Start(new ProcessStartInfo(UpdateInstaller.Self,"--fixture-worker "+id+" "+version){UseShellExecute=false}))
                    Check(worker.WaitForExit(40000) && worker.ExitCode==0,"separate worker "+version);
                string expected=version=="restore"?UpdateFeed.Digest(File.ReadAllBytes(source)):info.sha256;
                Check(UpdateFeed.Digest(File.ReadAllBytes(installed))==expected,"installed EXE "+version);
            }
        }
        static void UpdateTests()
        {
            VerifyUpdateGate();
            var versions=new[]{"0.2.0-dev.44","0.2.0-beta.2","0.2.0-beta.10","0.2.0-rc.1","0.2.0","0.2.1","0.10.0","1.0.0"};
            Check(versions.Reverse().OrderBy(v=>new AppVersion(v)).SequenceEqual(versions),"numeric SemVer precedence");
            Check(!AppVersion.Accept("0.2.0","0.2.0",false) && !AppVersion.Accept("0.2.0","0.1.9",true) &&
                !AppVersion.Accept("0.2.0","0.3.0-dev.1",true) && !AppVersion.Accept("0.2.0","0.3.0-beta.1",false) &&
                AppVersion.Accept("0.2.0","0.3.0-rc.1",true),"stable, preview and downgrade gates");
            Reject(()=>new AppVersion("0.1.0/../../bad"),"invalid version");
            Check(UpdateFeed.Allowed(new Uri("https://release-assets.githubusercontent.com/a")) &&
                !UpdateFeed.Allowed(new Uri("http://github.com/")) &&
                !UpdateFeed.Allowed(new Uri("https://github.com.attacker.invalid/")),"allowed HTTPS hosts only");

            string dir=Path.Combine(work,"update-test-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            byte[] exe=Encoding.UTF8.GetBytes("mock-exe");
            var token=CancellationToken.None;
            const string version="65000.123.1";
            using(var rsa=new RSACryptoServiceProvider(2048)) {
                rsa.PersistKeyInCsp=false;
                var manifest=Encoding.UTF8.GetBytes("{\"version\":\""+version+"\",\"channel\":\"stable\",\"size\":8,\"sha256\":\""+
                    UpdateFeed.Digest(exe)+"\",\"ko\":\"변경 사항\"}");
                var signature=rsa.SignData(manifest,"SHA256");
                int requests=0;
                var feed=new UpdateFeed(rsa.ToXmlString(false),(url,limit,cancel)=>{
                    cancel.ThrowIfCancellationRequested();requests++;
                    if(url.EndsWith(".sig"))return signature;
                    if(url.EndsWith(".json"))return manifest;
                    if(url.Contains("api.github.com/"))return Encoding.UTF8.GetBytes("[{\"tag_name\":\"v65000.123.1\"},{\"tag_name\":\"v1.0.0\"}]");
                    if(url!=UpdateFeed.Repo+"download/v"+version+"/"+UpdateFeed.Asset)throw new Exception("Unexpected download");
                    return exe;
                });
                Check(feed.Check(false,null,dir,token).ko=="변경 사항" && requests==2,"manifest-only request");
                Check(feed.CachedInfo(dir,null,false).version==version && !File.Exists(Path.Combine(dir,UpdateFeed.Asset)),
                    "persist signed announcement without automatic download");
                Check(feed.Check(false,version,dir,token)==null && requests==4,"skip without EXE");
                var candidate=feed.Check(true,null,dir,token);
                feed.Download(candidate,dir,token);
                Check(candidate.version==version && requests==8,"preview API and pinned download");
                ReleaseInfo info;
                Check(feed.Load(dir,version,false,out info).SequenceEqual(exe),"verify again before installation");
                Reject(()=>new UpdateFeed().Verify(manifest,signature),"untrusted signing key");
                signature[0]^=1;
                Reject(()=>feed.Check(false,null,dir,token),"forged signature");
                signature[0]^=1;
                SyncUpdates(Path.Combine(dir,"sync"),rsa.ToXmlString(false),manifest,signature,exe);
                exe[0]^=1;
                Reject(()=>feed.Download(candidate,dir,token),"modified download");
                File.WriteAllBytes(Path.Combine(dir,UpdateFeed.Asset),exe);
                Reject(()=>feed.Load(dir,version,false,out info),"modified cache");
                Reject(()=>feed.Download(candidate,dir,new CancellationToken(true)),"cancel pending download");
            }
            string target=Path.Combine(dir,"test.exe");
            File.WriteAllText(target,"original");
            Reject(()=>UpdateInstaller.Replace(target,dir,exe,_=>true,()=>false,false),"show active before replacement");
            Check(File.ReadAllText(target)=="original","original launcher intact");
            Reject(()=>UpdateInstaller.Replace(target,dir,exe,_=>false,()=>true,false),"startup fails");
            Check(File.ReadAllText(target)=="original","automatic rollback");
            UpdateInstaller.Replace(target,dir,exe,_=>true,()=>true,false);
            Check(File.ReadAllBytes(target).SequenceEqual(exe) &&
                Encoding.UTF8.GetString(UpdateInstaller.Restore(dir,target))=="original","successful install and local restore");
            UpdateInstaller.Replace(target,dir,UpdateInstaller.Restore(dir,target),_=>true,()=>true,false);
            Check(File.ReadAllText(target)=="original" && File.Exists(Path.Combine(dir,"older.dpapi")),"two backup generations");
            foreach(bool en in new[]{false,true}) {
                var main=new MainWindow(new Preferences{English=en},false);
                new WindowInteropHelper(main.Window).EnsureHandle();
                Check(main.Window.Title.Contains(BuildInfo.Version),"window version");
                main.ShowAbout();
                Pump(150);
                var dialog=main.Window.OwnedWindows.Cast<Window>().Single();
                CaptureAbout(dialog,en?"en":"ko");
                dialog.Close();main.Window.Close();
            }
        }
        static void CaptureAbout(Window dialog,string name)
        {
            var root=(FrameworkElement)dialog.Content;
            ((ScrollViewer)root).Background=dialog.Background;
            root.UpdateLayout();
            var image=new RenderTargetBitmap((int)root.ActualWidth,(int)root.ActualHeight,96,96,PixelFormats.Pbgra32);
            image.Render(root);
            var encoder=new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(image));
            using(var output=File.Create(Path.Combine(work,"about-"+name+".png")))encoder.Save(output);
            Check(image.PixelHeight>240,"about layout "+name);
        }
        internal sealed class IdleOffice
        {
            public OneBased Presentations {get;set;}
            public volatile OneBased Shows=new OneBased();
            public OneBased SlideShowWindows {get {return Shows;}}
            public string Version {get {return "16.0";}}
        }
        static void SyncUpdates(string dir,string key,byte[] manifest,byte[] signature,byte[] exe)
        {
            int downloads=0,cancelled=0,checks=0;
            var feed=new UpdateFeed(key,(url,limit,token)=>{
                if(url.EndsWith(".sig"))return signature;
                if(url.EndsWith(".json")) {Interlocked.Increment(ref checks);return manifest;}
                if(Interlocked.Increment(ref downloads)==1 && token.WaitHandle.WaitOne(6000)) {
                    Interlocked.Increment(ref cancelled);
                    token.ThrowIfCancellationRequested();
                }
                return exe;
            });
            var pages=Enumerable.Range(1,24).Select(n=>new {SlideIndex=n,SlideID=300+n,
                Tags=new OneBased(),Shapes=new OneBased()}).ToArray();
            var doc=new {Name="MasterPPT.pptx",FullName=typeof(Tests).Assembly.Location,Saved=0,
                Slides=new OneBased(pages),Windows=new OneBased(),SectionProperties=new OneBased()};
            var view=new ShowView{State=1,Slide=pages[0]};
            var live=new OneBased(new {Presentation=doc,View=view});
            var office=new IdleOffice{Presentations=new OneBased(doc),Shows=live};
            PowerPointBridge bridge=null;
            var v=new MainWindow(d=>bridge=new PowerPointBridge(d,()=>office,(path,token)=>
                pages.Select(p=>new Slide{Id=p.SlideID,Number=p.SlideIndex,Pending=true}).ToList()),feed,dir);
            try {
                var footer=(TextBlock)v.Window.FindName("Connection");
                Await(()=>v.Model.Live.Index==1 && footer.Text.Contains("/24") && footer.Text.Contains("%"),"show before launch, sync progress in footer");
                Click(v,"About");
                var dialog=v.Window.OwnedWindows.Cast<Window>().Single();
                Pump(1100); // Exercise two update timer ticks before any other action.
                Check(dialog.IsVisible,"About stays open during a running show");
                view.Slide=pages[1];
                Await(()=>v.Model.Live.Index==2,"next slide while About is open");
                Check(dialog.IsVisible,"slide change keeps About open");
                view.State=3;
                Await(()=>v.Model.Live.Black,"black screen while About is open");
                Await(()=>v.CheckButton.IsEnabled && v.UpdateHint.Contains("송출") && v.UpdateHint.Contains("/24"),"manual check while presenting");
                v.Window.Dispatcher.BeginInvoke(new Action(()=>v.CheckButton.RaiseEvent(new RoutedEventArgs(Button.ClickEvent))));
                Await(()=>v.DownloadButton.Visibility==Visibility.Visible,"signed announcement while presenting");
                Pump(600);
                Check(!v.DownloadButton.IsEnabled && downloads==0 && !bridge.CanUpdate,"no download or installation on black screen");
                Check(dialog.IsVisible,"black screen keeps the same About window open");
                CaptureAbout(dialog,"show");
                office.Shows=new OneBased();
                Await(()=>downloads==1 && v.UpdateHint.Contains("동기화 중"),"download allowed during sync");
                office.Shows=live;
                Await(()=>cancelled==1 && v.CheckButton.IsEnabled && !v.DownloadButton.IsEnabled,"show cancels download but keeps check available");
                Check(!File.Exists(Path.Combine(dir,UpdateFeed.Asset)),"interrupted download not staged");
                office.Shows=new OneBased();
                Await(()=>v.InstallButton.Visibility==Visibility.Visible && downloads==2,"download resumes after show");
                Check(v.CheckButton.IsEnabled && !v.InstallButton.IsEnabled && !bridge.CanUpdate,"sync permits checking but blocks installation");
                v.Window.Dispatcher.BeginInvoke(new Action(()=>v.CheckButton.RaiseEvent(new RoutedEventArgs(Button.ClickEvent))));
                Await(()=>checks==2 && v.CheckButton.IsEnabled && v.SyncBar.Value>0,"manual query during sync");
                Check(v.SyncBar.Maximum==24 && v.SyncBar.Value<24 && downloads==2,"progress bar uses first pass, verified file reused");
                CaptureAbout(dialog,"sync");
                Await(()=>bridge.CanUpdate && footer.Text.Contains("연결됨") && !footer.Text.Contains("%") &&
                    !v.UpdateHint.Contains("/24") && v.SyncBar.Visibility==Visibility.Collapsed,"sync completion clears progress",10000);
                Check(new SyncProgress(1,1,3,false).Text(true)=="Syncing  1/3  (33%)" &&
                    new SyncProgress(1,1,4,true).Text(false).Contains("슬라이드 구성 확인 중  1/4  (25%)"),"localized progress by phase");
            } finally { v.Window.Close(); }
        }
        static void VerifyUpdateGate()
        {
            var page=new {SlideIndex=1,SlideID=301,Shapes=new OneBased(),Tags=new OneBased()};
            var doc=new {Name="MasterPPT.pptx",FullName=typeof(Tests).Assembly.Location,
                Saved=-1,Slides=new OneBased(page),Windows=new OneBased()};
            var office=new IdleOffice{Presentations=new OneBased(doc)};
            int key=0;
            using(var bridge=new PowerPointBridge(System.Windows.Threading.Dispatcher.CurrentDispatcher,
                ()=>office,(path,token)=>new System.Collections.Generic.List<Slide>{new Slide{Id=301,Number=1}})) {
                bridge.Documents+=list=>{if(list.Count>0)key=list[0].Key;};
                Await(()=>key!=0,"update gate discovers PowerPoint");
                Check(!bridge.CanUpdate,"no permission before a fresh idle poll");
                bridge.Select(key);
                Await(()=>bridge.CanUpdate,"idle after load");
                office.Shows=new OneBased(new {Presentation=new object()});
                Await(()=>bridge.UpdateAvailability==UpdateState.Presenting && !bridge.CanUpdate,"another document is presenting");
                office.Shows=new OneBased(new {Presentation=doc,View=new ShowView{State=3,Slide=page}});
                Pump(350);
                Check(!bridge.CanUpdate,"black screen blocks updates");
                office.Shows=new OneBased();
                Await(()=>bridge.CanUpdate,"idle resumes after show");
            }
        }
    }
}
