using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Threading;

namespace MasterPptHelper
{
    // One instance per load. A late file read or layout callback can only
    // update its own trace. The timer also runs when PowerPoint blocks the STA.
    internal sealed class LoadTrace
    {
        readonly object gate=new object();
        readonly Stopwatch clock=Stopwatch.StartNew();
        readonly Timer heartbeat;
        readonly Action<string> write;
        static int sequence;
        readonly int id=Interlocked.Increment(ref sequence);
        volatile bool active=true;
        string phase="PowerPoint";
        int current,total,errors;
        public volatile string Operation="FullName/Saved";
        public bool Active {get {return active;}}

        public LoadTrace(Action<string> write)
        {
            this.write=write;
            Log("start");
            heartbeat=new Timer(_=>Beat(),null,2000,2000);
        }
        void Log(string message)
        {
            write(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff",CultureInfo.InvariantCulture)+
                " load="+id+" +"+clock.ElapsedMilliseconds+"ms "+message);
        }
        void Beat()
        {
            lock(gate) {
                if(active)Log("waiting phase="+phase+" operation="+Operation+
                    " slides="+current+"/"+total+" errors="+errors);
            }
        }
        public void Note(string message)
        {
            lock(gate) {if(active)Log(message);}
        }
        public void Step(string name,string detail="")
        {
            lock(gate) {
                if(!active)return;
                phase=name;
                Log(name+detail);
            }
        }
        public void Order(int number,int count)
        {
            lock(gate) {
                if(!active)return;
                phase="order";current=number;total=count;
                if(number==count || number%250==0) Log("order "+number+"/"+count);
            }
        }
        public void Error(Exception ex,string operation=null)
        {
            lock(gate) {
                // Exception messages may contain paths or slide text.
                if(active && ++errors<=12)
                    Log("error "+(operation??Operation)+" "+ex.GetType().Name+" 0x"+ex.HResult.ToString("X8"));
            }
        }
        public void End(string result)
        {
            lock(gate) {
                if(!active)return;
                active=false;
                heartbeat.Dispose();
                Log(result+" errors="+errors);
            }
        }
        public string Hint(bool english)
        {
            lock(gate) {
                string label=phase=="file" ? (english?"Reading file":"파일 읽는 중") :
                    phase=="order" ? (english?"Checking slide order  ":"슬라이드 순서 확인 중  ")+current+" / "+total :
                    phase=="sections" ? (english?"Checking sections":"구역 확인 중") :
                    phase=="UI" ? (english?"Preparing cards":"가사 카드 준비 중") :
                    (english?"Checking PowerPoint":"PowerPoint 확인 중");
                return label+"   ·   "+clock.ElapsedMilliseconds/1000+(english?" s":"초");
            }
        }
    }

    // Never wait for disk I/O on the UI or Office thread.
    internal static class LoadLog
    {
        static readonly Stopwatch startup=Stopwatch.StartNew();
        static readonly Queue<string> pending=new Queue<string>();
        static bool writing;
        public static void Startup(string message)
        {
            Write(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff",CultureInfo.InvariantCulture)+
                " startup +"+startup.ElapsedMilliseconds+"ms "+message);
        }
        public static void Write(string line)
        {
            lock(pending) {
                if(pending.Count>=512)return;
                pending.Enqueue(line);
                if(writing)return;
                writing=true;
                ThreadPool.QueueUserWorkItem(_=>Drain());
            }
        }
        static void Drain()
        {
            while(true) {
                string[] lines;
                lock(pending) {
                    if(pending.Count==0) {writing=false;return;}
                    lines=pending.ToArray();pending.Clear();
                }
                try {
                    string dir=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"Logs");
                    Directory.CreateDirectory(dir);
                    string path=Path.Combine(dir,"load.log");
                    if(File.Exists(path) && new FileInfo(path).Length>=1024*1024) {
                        string previous=Path.Combine(dir,"load.previous.log");
                        if(File.Exists(previous))File.Replace(path,previous,null);
                        else File.Move(path,previous);
                    }
                    File.AppendAllLines(path,lines);
                } catch(IOException) { }
                catch(UnauthorizedAccessException) { }
                catch(System.Security.SecurityException) { }
            }
        }
    }
}
