using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32;

namespace MasterPptHelper
{
    // The PowerPoint frame caption is available even while the Office STA is
    // waiting for Presentations. A recent entry alone never selects a file.
    internal sealed class StartupPreview
    {
        public readonly string FileName;
        public readonly List<Slide> Pages;
        readonly long size;
        readonly DateTime modified;

        internal StartupPreview(FileInfo file,List<Slide> pages)
        {
            FileName=file.FullName;size=file.Length;modified=file.LastWriteTimeUtc;
            Pages=pages;
        }
        public bool Matches(string path)
        {
            return string.Equals(FileName,path,StringComparison.OrdinalIgnoreCase);
        }
        public bool Current(string path)
        {
            if(!Matches(path))return false;
            var file=new FileInfo(path);
            return file.Exists && file.Length==size && file.LastWriteTimeUtc==modified;
        }

        delegate bool WindowCallback(IntPtr window,IntPtr data);
        [DllImport("user32.dll")] static extern bool EnumWindows(WindowCallback callback,IntPtr data);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window,out int process);
        [DllImport("user32.dll",CharSet=CharSet.Unicode)]
        static extern int GetClassName(IntPtr window,StringBuilder name,int size);
        [DllImport("user32.dll",CharSet=CharSet.Unicode)]
        static extern int GetWindowText(IntPtr window,StringBuilder title,int size);

        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();

        internal static bool EditorForeground()
        {
            var name=new StringBuilder(64);
            return GetClassName(GetForegroundWindow(),name,name.Capacity)>0 && name.ToString()=="PPTFrameClass";
        }

        static string Caption()
        {
            var ids=new HashSet<int>();
            foreach(var process in Process.GetProcessesByName("POWERPNT"))
                using(process)ids.Add(process.Id);
            if(ids.Count==0)return null;
            var titles=new List<string>();
            var text=new StringBuilder(1024);
            EnumWindows(delegate(IntPtr window,IntPtr unused) {
                int id;
                GetWindowThreadProcessId(window,out id);
                if(ids.Contains(id) && IsWindowVisible(window) &&
                    GetClassName(window,text,text.Capacity)>0 && text.ToString()=="PPTFrameClass") {
                    GetWindowText(window,text,text.Capacity);
                    titles.Add(text.ToString());
                }
                return true;
            },IntPtr.Zero);
            return titles.Count==1 ? titles[0] : null;
        }
        static IEnumerable<string> RecentFiles()
        {
            foreach(string version in new[]{"16.0","15.0","14.0"}) {
                string root=@"Software\Microsoft\Office\"+version+@"\PowerPoint\";
                var keys=new List<string>{root+"File MRU"};
                using(var users=Registry.CurrentUser.OpenSubKey(root+"User MRU"))
                    if(users!=null)foreach(var user in users.GetSubKeyNames())
                        keys.Add(root+@"User MRU\"+user+@"\File MRU");
                foreach(string key in keys)
                    using(var items=Registry.CurrentUser.OpenSubKey(key)) {
                        if(items==null)continue;
                        foreach(var name in items.GetValueNames()) {
                            if(!name.StartsWith("Item ",StringComparison.OrdinalIgnoreCase))continue;
                            var value=items.GetValue(name) as string;
                            if(value!=null)yield return value.Substring(value.LastIndexOf('*')+1);
                        }
                    }
            }
        }
        internal static string Candidate(string caption,IEnumerable<string> recent)
        {
            if(string.IsNullOrEmpty(caption) || caption.IndexOf("MasterPPT",StringComparison.OrdinalIgnoreCase)<0)return null;
            foreach(string suffix in new[]{" - PowerPoint"," - Microsoft PowerPoint"})
                if(caption.EndsWith(suffix,StringComparison.OrdinalIgnoreCase)) {
                    caption=caption.Substring(0,caption.Length-suffix.Length);
                    break;
                }
            string match=null;
            foreach(var path in recent) {
                if(path.Length<4 || !char.IsLetter(path[0]) || path[1]!=':' || path[2]!='\\' ||
                    !path.EndsWith(".pptx",StringComparison.OrdinalIgnoreCase))continue;
                string name=Path.GetFileName(path);
                if(!caption.Equals(name,StringComparison.OrdinalIgnoreCase) &&
                    !caption.Equals(Path.GetFileNameWithoutExtension(name),StringComparison.OrdinalIgnoreCase))continue;
                if(match!=null && !string.Equals(match,path,StringComparison.OrdinalIgnoreCase))return null;
                match=path;
            }
            return match;
        }
        static string Find()
        {
            string path=Candidate(Caption(),RecentFiles());
            if(path==null || new DriveInfo(path.Substring(0,1)).DriveType!=DriveType.Fixed)return null;
            var file=new FileInfo(path);
            return file.Exists && (file.Attributes & (FileAttributes.Offline|FileAttributes.ReparsePoint))==0 ? path : null;
        }
        public static async Task Watch(CancellationToken token,Action<StartupPreview> publish)
        {
            StartupPreview shown=null;
            try {
                for(int i=0;!token.IsCancellationRequested && (i<24 || shown!=null);i++) {
                    string path=Find();
                    if(shown!=null) {
                        if(!shown.Current(path))break;
                    } else if(path!=null) {
                        LoadLog.Startup("preload file");
                        var file=new FileInfo(path);
                        file.Refresh();
                        var pages=PptxReader.Read(path,token);
                        token.ThrowIfCancellationRequested();
                        var result=new StartupPreview(file,pages);
                        if(pages.Count==0 || pages.Any(s=>s.Pending || s.Id<=0) ||
                            pages.Select(s=>s.Id).Distinct().Count()!=pages.Count || !result.Current(Find()))break;
                        shown=result;
                        publish(shown);
                    }
                    await Task.Delay(shown==null?450:1000,token).ConfigureAwait(false);
                }
            } catch(OperationCanceledException) {return;}
            catch(Exception ex) {LoadLog.Startup("preload unavailable "+ex.GetType().Name);}
            if(shown!=null && !token.IsCancellationRequested)publish(null);
        }
    }
}
