using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;

namespace MasterPptHelper
{
    // The copied helper waits for the UI process. It never starts, stops or saves PowerPoint.
    internal static class UpdateInstaller
    {
        internal static string Self {get {return Assembly.GetExecutingAssembly().Location;}}
        internal static string Store(string target)
        {
            string id=UpdateFeed.Digest(Encoding.UTF8.GetBytes(Path.GetFullPath(target).ToUpperInvariant()));
            return Path.Combine(Path.GetDirectoryName(Preferences.FilePath),"updates",id.Substring(0,24));
        }
        internal static bool Elevated {
            get {return new WindowsPrincipal(WindowsIdentity.GetCurrent()).IsInRole(WindowsBuiltInRole.Administrator);}
        }
        internal static bool NoPowerPoint()
        {
            try {
                var processes=Process.GetProcessesByName("POWERPNT");
                foreach(var p in processes)p.Dispose();
                return processes.Length==0;
            } catch(Exception) {return false;}
        }
        static bool SafeToReplace()
        {
            if(NoPowerPoint())return true;
            try {
                dynamic app=Marshal.GetActiveObject("PowerPoint.Application");
                return (int)app.SlideShowWindows.Count==0;
            } catch(Exception) {return false;}
        }
        internal static void Launch(string version,bool restart)
        {
            if(Elevated)throw new UnauthorizedAccessException();
            // Fail before closing the running UI on a read-only USB drive or protected folder.
            if((File.GetAttributes(Self)&FileAttributes.ReadOnly)!=0)throw new UnauthorizedAccessException();
            using(new FileStream(Self+"."+Guid.NewGuid().ToString("N")+".tmp",FileMode.CreateNew,
                FileAccess.Write,FileShare.None,4096,FileOptions.DeleteOnClose)) {}
            var dir=Store(Self);
            Directory.CreateDirectory(dir);
            var worker=Path.Combine(dir,"worker.exe");
            File.Copy(Self,worker,true);
            string args=string.Format("--apply-update {0} \"{1}\" {2} {3}",Process.GetCurrentProcess().Id,Self,
                version,restart?"restart":"exit");
            using(Process.Start(new ProcessStartInfo(worker,args){UseShellExecute=false,WorkingDirectory=dir})) {}
        }
        static bool Probe(string exe)
        {
            using(var p=Process.Start(new ProcessStartInfo(exe,"--update-probe"){UseShellExecute=false})) {
                if(p.WaitForExit(20000))return p.ExitCode==0;
                // Only the disposable, offline child we started here.
                if(!p.HasExited)p.Kill();
                p.WaitForExit(5000);
                return false;
            }
        }
        static void Start(string path,bool afterUpdate)
        {
            var start=new ProcessStartInfo(path,afterUpdate?"--after-update":""){UseShellExecute=false,WorkingDirectory=Path.GetDirectoryName(path)};
            using(var p=Process.Start(start)) {
                if(afterUpdate && p.WaitForExit(5000) && p.ExitCode!=0)throw new InvalidOperationException("Launch failed");
            }
        }
        internal static byte[] Restore(string dir,string target)
        {
            return ProtectedData.Unprotect(File.ReadAllBytes(Path.Combine(dir,"previous.dpapi")),
                Encoding.UTF8.GetBytes(Path.GetFullPath(target)),DataProtectionScope.CurrentUser);
        }
        internal static void Replace(string target,string dir,byte[] data,Func<string,bool> probe,Func<bool> safe,bool restart)
        {
            // Stage on the target volume, even if the download cache is on another drive.
            string temporary=target+"."+Guid.NewGuid().ToString("N")+".tmp";
            string backup=temporary+".bak";
            string saved=Path.Combine(dir,"previous.dpapi"),older=Path.Combine(dir,"older.dpapi");
            string pending=Path.Combine(dir,"backup.tmp");
            try {
                var old=ProtectedData.Protect(File.ReadAllBytes(target),Encoding.UTF8.GetBytes(Path.GetFullPath(target)),
                    DataProtectionScope.CurrentUser);
                File.WriteAllBytes(pending,old);
                using(var stream=File.Open(temporary,FileMode.CreateNew,FileAccess.Write,FileShare.None)) {
                    stream.Write(data,0,data.Length);stream.Flush(true);
                }
                if(!safe())throw new InvalidOperationException("Show state uncertain");
                File.Replace(temporary,target,backup);
                try {
                    if(!probe(target))throw new InvalidOperationException("Startup check failed");
                    if(File.Exists(saved))File.Replace(pending,saved,older);
                    else File.Move(pending,saved);
                    if(restart)Start(target,true);
                } catch {
                    // Do not delete the raw backup if Windows denies restoration.
                    File.Replace(backup,target,null);
                    throw;
                }
                try {File.Delete(backup);} catch(IOException) {}
            } finally {
                if(File.Exists(temporary))File.Delete(temporary);
                if(File.Exists(pending))File.Delete(pending);
            }
        }
        internal static void Apply(string target,string dir,string version,bool restart,Func<bool> safe)
        {
            using(File.Open(Path.Combine(dir,"install.lock"),FileMode.OpenOrCreate,FileAccess.Write,FileShare.None)) {
                ReleaseInfo info;
                byte[] data=version=="restore"?Restore(dir,target):new UpdateFeed().Load(dir,version,true,out info);
                Replace(target,dir,data,Probe,safe,restart);
            }
        }
        internal static int Run(string[] args)
        {
            if(args.Length!=5 || Elevated)return 2;
            string target=Path.GetFullPath(args[2]),dir=Store(target);
            if(!target.EndsWith(".exe",StringComparison.OrdinalIgnoreCase) ||
               !string.Equals(Self,Path.Combine(dir,"worker.exe"),StringComparison.OrdinalIgnoreCase))return 2;
            bool restart=args[4]=="restart";
            string original=UpdateFeed.Digest(File.ReadAllBytes(Self));
            try {
                try {
                    using(var parent=Process.GetProcessById(int.Parse(args[1]))) {
                        if(!parent.WaitForExit(30000))return 3;
                    }
                } catch(ArgumentException) {} // Parent already exited.
                if(original!=UpdateFeed.Digest(File.ReadAllBytes(target)))return 4;
                Apply(target,dir,args[3],restart,SafeToReplace);
                return 0;
            } catch(Exception ex) {
                try {
                    File.WriteAllText(Path.Combine(dir,"failure.txt"),args[3]);
                    LoadLog.Startup("update failed "+ex.GetType().Name);
                    if(restart && original==UpdateFeed.Digest(File.ReadAllBytes(target)))Start(target,false);
                } catch(Exception) {}
                return 1;
            }
        }
    }
}
