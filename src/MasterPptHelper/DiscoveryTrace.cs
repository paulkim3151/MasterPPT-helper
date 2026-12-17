using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Threading;

namespace MasterPptHelper
{
    // The Office STA may be blocked inside a getter. Only timing and stage
    // information is shared with the log timer and UI, never an Office object.
    internal sealed class DiscoveryTrace : IDisposable
    {
        readonly object gate=new object();
        readonly Stopwatch clock=Stopwatch.StartNew();
        readonly Action<string> write;
        readonly Timer heartbeat;
        readonly List<string> deferred=new List<string>();
        volatile bool active=true;
        bool idle,quiet;
        int attempt,index,count;
        string operation="GetActiveObject";
        long started;
        public bool Active {get {return active;}}

        public DiscoveryTrace(Action<string> write)
        {
            this.write=write;
            heartbeat=new Timer(_=>Beat(),null,Timeout.Infinite,Timeout.Infinite);
        }
        public void Begin()
        {
            lock(gate) {
                if(!active)return;
                attempt++;
                // Don't fill the log with identical polls while no file is open.
                deferred.Clear();
                quiet=idle && attempt>8;
            }
        }
        void Log(string message)
        {
            string line="COM attempt="+attempt+" operation="+operation+
                (index>0?" item="+index+"/"+count:"")+" "+message;
            if(quiet)deferred.Add(line);
            else write(line);
        }
        void Flush()
        {
            quiet=false;
            foreach(string line in deferred)write(line);
            deferred.Clear();
        }
        public void Documents(int found)
        {
            lock(gate) {
                if(!active)return;
                idle=found==0 && attempt>8;
                if(found>0)Flush();
                operation=idle?null:found==0?"Retry":"CheckCandidates";
                index=count=0;
            }
        }
        public T Call<T>(string name,Func<T> read,int item=0,int total=0)
        {
            if(!active)return read();
            lock(gate) {
                if(active) {
                    operation=name;index=item;count=total;
                    started=clock.ElapsedMilliseconds;
                    Log("begin");
                    heartbeat.Change(2000,2000);
                }
            }
            var timer=Stopwatch.StartNew();
            Exception error=null;
            try {return read();}
            catch(Exception ex) {error=ex;throw;}
            finally {
                timer.Stop();
                lock(gate) {
                    if(active) {
                        heartbeat.Change(Timeout.Infinite,Timeout.Infinite);
                        Log("end durationMs="+timer.Elapsed.TotalMilliseconds.ToString("F2",CultureInfo.InvariantCulture)+
                            (error==null?"":" error="+error.GetType().Name+" 0x"+error.HResult.ToString("X8")));
                        operation=idle?null:error!=null?"Retry":"CheckCandidates";
                        index=count=0;
                    }
                }
            }
        }
        void Beat()
        {
            lock(gate) {
                long elapsed=clock.ElapsedMilliseconds-started;
                if(!active || operation==null || operation=="CheckCandidates" || operation=="Retry" || elapsed<1900)return;
                Flush();
                Log("waiting elapsedMs="+elapsed);
            }
        }
        public string Hint(bool en)
        {
            lock(gate) {
                long ms=clock.ElapsedMilliseconds;
                if(!active || operation==null || (idle && ms-started<500))return null;
                string text;
                switch(operation) {
                    case "Retry": text=en?"Waiting for PowerPoint":"PowerPoint 응답 대기 중";break;
                    case "GetActiveObject": text=en?"Connecting to PowerPoint":"PowerPoint 연결 중";break;
                    case "Application.Version": text=en?"Checking PowerPoint version":"PowerPoint 버전 확인 중";break;
                    case "Application.Presentations": text=en?"Reading open presentations":"열린 문서 목록 확인 중";break;
                    case "Presentations.Count": text=en?"Counting open presentations":"열린 문서 수 확인 중";break;
                    case "Presentations.Item": text=en?"Accessing presentation":"문서 정보 확인 중";break;
                    case "Presentation.Name": text=en?"Reading file name":"파일 이름 확인 중";break;
                    case "Presentation.FullName": text=en?"Reading file path":"파일 경로 확인 중";break;
                    case "Presentation.Saved": text=en?"Checking save status":"저장 상태 확인 중";break;
                    case "Presentation.Slides":
                    case "Slides.Count": text=en?"Checking slides":"슬라이드 수 확인 중";break;
                    case "CheckCandidates": text=en?"Identifying MasterPPT":"MasterPPT 판별 중";break;
                    default: text=en?"Checking slide shows":"슬라이드 쇼 확인 중";break;
                }
                return text+(index>0?"  "+index+" / "+count:"")+"   ·   "+ms/1000+(en?" s":"초");
            }
        }
        public void Dispose()
        {
            lock(gate) {
                if(!active)return;
                active=false;
                heartbeat.Dispose();
            }
        }
    }
}
