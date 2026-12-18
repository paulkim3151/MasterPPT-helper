using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace MasterPptHelper
{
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
                Check(feed.Check(false,null,dir,false,token).ko=="변경 사항" && requests==2,"manifest-only request");
                Check(feed.CachedInfo(dir,null,false).version==version && !File.Exists(Path.Combine(dir,UpdateFeed.Asset)),
                    "persist signed announcement without automatic download");
                Check(feed.Check(false,version,dir,true,token)==null && requests==4,"skip without EXE");
                Check(feed.Check(true,null,dir,true,token).version==version && requests==8,"preview API and pinned download");
                ReleaseInfo info;
                Check(feed.Load(dir,version,false,out info).SequenceEqual(exe),"verify again before installation");
                Reject(()=>new UpdateFeed().Verify(manifest,signature),"untrusted signing key");
                signature[0]^=1;
                Reject(()=>feed.Check(false,null,dir,true,token),"forged signature");
                signature[0]^=1;
                exe[0]^=1;
                Reject(()=>feed.Check(false,null,dir,true,token),"modified download");
                File.WriteAllBytes(Path.Combine(dir,UpdateFeed.Asset),exe);
                Reject(()=>feed.Load(dir,version,false,out info),"modified cache");
                Reject(()=>feed.Check(false,null,dir,true,new CancellationToken(true)),"cancel pending download");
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
                var root=(FrameworkElement)dialog.Content;
                var image=new RenderTargetBitmap((int)root.ActualWidth,(int)root.ActualHeight,96,96,PixelFormats.Pbgra32);
                image.Render(root);
                var encoder=new PngBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(image));
                using(var output=File.Create(Path.Combine(work,en?"about-en.png":"about-ko.png")))encoder.Save(output);
                dialog.Close();main.Window.Close();
                Check(image.PixelHeight>240,"about layout "+(en?"EN":"KO"));
            }
        }
        internal sealed class IdleOffice
        {
            public OneBased Presentations {get;set;}
            public volatile OneBased Shows=new OneBased();
            public OneBased SlideShowWindows {get {return Shows;}}
            public string Version {get {return "16.0";}}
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
                Await(()=>!bridge.CanUpdate,"another document is presenting");
                office.Shows=new OneBased(new {Presentation=doc,View=new ShowView{State=3,Slide=page}});
                Pump(350);
                Check(!bridge.CanUpdate,"black screen blocks updates");
                office.Shows=new OneBased();
                Await(()=>bridge.CanUpdate,"idle resumes after show");
            }
        }
    }
}
