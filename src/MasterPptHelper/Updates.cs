using System;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;

namespace MasterPptHelper
{
    internal sealed partial class MainWindow
    {
        readonly string updateDir=UpdateInstaller.Store(UpdateInstaller.Self);
        readonly DispatcherTimer updateTimer=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(500)};
        readonly DateTime checkAfter=DateTime.UtcNow.AddSeconds(10);
        DateTime retryAfter,nextProcessCheck;
        bool noOffice,cacheChecked,downloaded,closing,restart;
        string scheduled,updateMessage;
        ReleaseInfo available;
        CancellationTokenSource checkingUpdate;
        Window about;
        TextBlock updateStatus,notes;
        Button check,install,whenClosed,skip,restore;

        bool IdleForUpdate()
        {
            if(bridge==null || closing || Model.Live.On || progress!=null || early!=null || Model.Previewing)return false;
            if(Model.Target!=null)return status=="ready" && bridge.CanUpdate;
            if(DateTime.UtcNow>=nextProcessCheck) {
                noOffice=UpdateInstaller.NoPowerPoint();
                nextProcessCheck=DateTime.UtcNow.AddSeconds(2);
            }
            return noOffice;
        }
        void BindUpdates()
        {
            Click("About",ShowAbout);
            if(bridge==null)return; // Test windows and startup probes never check the network.
            updateTimer.Tick+=delegate {
                if(!IdleForUpdate()) {PauseUpdates();return;}
                UpdateBadge();
                var p=Model.Settings;
                var now=DateTime.UtcNow;
                if(checkingUpdate!=null || scheduled!=null || now<checkAfter || now<retryAfter)return;
                if(!cacheChecked) {
                    cacheChecked=true;
                    string error=Path.Combine(updateDir,"failure.txt");
                    if(File.Exists(error)) {
                        try {
                            p.SkippedVersion=File.ReadAllText(error);
                            File.Delete(error);SaveSettings();
                        } catch(Exception) {}
                        updateMessage=T("업데이트 실패 · 현재 버전을 유지합니다.","Update failed. Current version retained.");
                        Message(updateMessage);retryAfter=now.AddDays(1);return;
                    }
                    if(File.Exists(Path.Combine(updateDir,"latest.json"))) {CheckUpdates(false,true);return;}
                }
                if(!p.DisableUpdateChecks && (p.LastUpdateCheck>now.Ticks || now.Ticks-p.LastUpdateCheck>=TimeSpan.TicksPerDay))
                    CheckUpdates(false,false);
            };
            Window.ContentRendered+=delegate {updateTimer.Start();};
            Window.Closing+=delegate(object sender,System.ComponentModel.CancelEventArgs e) {
                if(scheduled!=null && IdleForUpdate()) {
                    try { UpdateInstaller.Launch(scheduled,restart); }
                    catch(Exception) {
                        updateMessage=T("설치할 수 없습니다. 변경 이력에서 직접 다운로드하세요.",
                            "Cannot install. Download manually from Releases.");
                        if(restart)e.Cancel=true;
                        Message(updateMessage);
                    }
                } else if(restart)e.Cancel=true;
                if(!e.Cancel) {
                    closing=true;updateTimer.Stop();
                    if(checkingUpdate!=null)checkingUpdate.Cancel();
                }
            };
        }
        void PauseUpdates()
        {
            if(checkingUpdate!=null)checkingUpdate.Cancel();
            if(about!=null && Model.Live.On)about.Close();
            UpdateBadge();
        }
        void UpdateBadge()
        {
            bool show=available!=null && !Model.Live.On && (bridge==null || IdleForUpdate());
            var button=Btn("About");
            string label=show?"↑ "+available.version:T("정보","About");
            if((string)button.Content!=label) {
                button.Content=label;Paint("About",show);
                button.ToolTip=T("프로그램 정보 및 업데이트","About and updates");
            }
            if(about==null)return;
            bool idle=IdleForUpdate(),busy=checkingUpdate!=null;
            bool elevated=UpdateInstaller.Elevated;
            bool canInstall=idle && !busy && !elevated;
            bool ready=available!=null && downloaded;
            install.Visibility=whenClosed.Visibility=ready?Visibility.Visible:Visibility.Collapsed;
            skip.Visibility=available==null?Visibility.Collapsed:Visibility.Visible;
            restore.Visibility=File.Exists(Path.Combine(updateDir,"previous.dpapi"))?Visibility.Visible:Visibility.Collapsed;
            check.IsEnabled=idle && !busy && scheduled==null;
            check.Content=available!=null && !downloaded?T("다운로드","Download"):T("업데이트 확인","Check for updates");
            install.IsEnabled=canInstall && ready;
            whenClosed.IsEnabled=scheduled!=null || (canInstall && ready);
            whenClosed.Content=scheduled!=null?T("예약 취소","Cancel schedule"):T("종료 시 설치","Install on exit");
            skip.IsEnabled=!busy && available!=null && scheduled==null;
            restore.IsEnabled=canInstall && scheduled==null;
            updateStatus.Text=!idle?T("로딩·송출 중이거나 쇼 상태를 확인할 수 없습니다.","Loading, presenting or show status unknown."):
                busy?T("업데이트 확인 및 검증 중…","Checking and verifying…"):
                scheduled!=null?T("쇼가 없을 때 종료하면 설치합니다.","Will install on exit if no show is active."):
                elevated?T("설치하려면 일반 권한으로 실행하세요.","Run without elevation to install."):
                updateMessage??T("GitHub Releases에서 새 버전을 확인합니다.","Check GitHub Releases for updates.");
            updateStatus.Foreground=Color(!idle || busy?"#AAB9CB":"#89F3CD");
            notes.Text=available==null?"":string.Format("v{0}   ·   {1}   ·   {2:0.0} MB\n{3}",
                available.version,available.publishedAt,available.size/1000000.0,En?available.en:available.ko);
            notes.Visibility=available==null?Visibility.Collapsed:Visibility.Visible;
        }
        async void CheckUpdates(bool manual,bool cached)
        {
            if(checkingUpdate!=null || scheduled!=null || !IdleForUpdate())return;
            var p=Model.Settings;
            bool preview=p.PreviewUpdates,download=manual || !p.DisableAutoDownload;
            bool verified=download;
            string ignored=manual?null:p.SkippedVersion;
            var source=checkingUpdate=new CancellationTokenSource();
            source.CancelAfter(TimeSpan.FromMinutes(3));
            var token=source.Token;
            UpdateBadge();
            try {
                ReleaseInfo result=await Task.Run(()=>{
                    var feed=new UpdateFeed();
                    if(!cached)return feed.Check(preview,ignored,updateDir,download,token);
                    ReleaseInfo saved;
                    try {
                        feed.Load(updateDir,null,preview,out saved);
                        verified=true;
                    } catch(IOException) {
                        saved=feed.CachedInfo(updateDir,null,preview);
                        verified=false;
                    } catch(InvalidDataException) {
                        saved=feed.CachedInfo(updateDir,null,preview);
                        verified=false;
                    }
                    return saved.version==ignored?null:saved;
                },token);
                if(token.IsCancellationRequested || closing || !IdleForUpdate())return;
                available=result;
                downloaded=available!=null && verified;
                updateMessage=available==null?T("새 버전이 없습니다.","No newer release."):
                    downloaded?T("서명과 파일 검증 완료","Signature and file verified"):T("새 버전이 있습니다.","Update available.");
                if(!cached) {
                    p.LastUpdateCheck=DateTime.UtcNow.Ticks;
                    if(manual)p.SkippedVersion=null;
                    SaveSettings();
                }
            } catch(Exception ex) {
                if(!cached && !closing) {
                    retryAfter=DateTime.UtcNow.AddMinutes(source.IsCancellationRequested?1:60);
                    updateMessage=T("확인 또는 검증 실패 · 다시 시도하세요.","Check or verification failed. Try again.");
                    LoadLog.Startup("update "+ex.GetType().Name);
                }
            } finally {
                checkingUpdate=null;source.Dispose();
                if(!closing)UpdateBadge();
            }
        }
        void Schedule(bool now,bool rollback)
        {
            if(!IdleForUpdate() || checkingUpdate!=null || UpdateInstaller.Elevated ||
                (!rollback && (available==null || !downloaded)))return;
            if(rollback) {
                if(MessageBox.Show(about,T("이전 버전으로 복원하고 다시 시작할까요?","Restore the previous version and restart?"),
                    "MasterPPT Helper",MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes || !IdleForUpdate())return;
                Model.Settings.SkippedVersion=BuildInfo.Version;SaveSettings();
            }
            scheduled=rollback?"restore":available.version;
            if(now) {
                about.Close();restart=true;Window.Close();
                restart=false;scheduled=null;
            } else {UpdateBadge();about.Close();}
        }
        Button AboutAction(Panel row,string text,Action action)
        {
            var b=new Button{Content=text,Margin=new Thickness(0,4,7,4),Padding=new Thickness(10,6,10,6)};
            b.Click+=delegate {action();};row.Children.Add(b);return b;
        }
        void AboutOption(Panel panel,string text,bool value,Action<bool> save)
        {
            var box=new CheckBox{Content=text,IsChecked=value,Foreground=Color("#D8E4F4"),Margin=new Thickness(0,6,0,5)};
            box.Click+=delegate {
                if(checkingUpdate!=null)checkingUpdate.Cancel();
                save(box.IsChecked==true);SaveSettings();UpdateBadge();
            };
            panel.Children.Add(box);
        }
        internal void ShowAbout()
        {
            if(about!=null) {about.Activate();return;}
            var p=Model.Settings;
            var panel=new StackPanel{Margin=new Thickness(22,17,18,17)};
            about=new Window{Owner=Window,Title=T("프로그램 정보 및 업데이트","About and updates"),
                Width=490,SizeToContent=SizeToContent.Height,MaxHeight=Math.Max(300,SystemParameters.WorkArea.Height-45),
                ResizeMode=ResizeMode.NoResize,WindowStartupLocation=WindowStartupLocation.CenterOwner,ShowInTaskbar=false,
                FontFamily=Window.FontFamily,FontSize=14,Background=Color("#18212F"),Foreground=Color("#F4F7FB"),
                Content=new ScrollViewer{Content=panel,VerticalScrollBarVisibility=ScrollBarVisibility.Auto}};
            about.Resources.MergedDictionaries.Add(Window.Resources);
            about.Closed+=delegate {about=null;};
            panel.Children.Add(new TextBlock{Text=Window.Title,FontSize=21,FontWeight=FontWeights.SemiBold});
            panel.Children.Add(new TextBlock{Text=BuildInfo.Channel+"   ·   "+BuildInfo.Commit+"   ·   "+BuildInfo.Built,
                Foreground=Color("#AAB9CB"),FontSize=12,Margin=new Thickness(0,6,0,12)});
            var links=new WrapPanel();panel.Children.Add(links);
            AboutAction(links,T("정보 복사","Copy info"),delegate {
                try {Clipboard.SetText(BuildInfo.Description);}
                catch(Exception) {Message(T("복사 실패","Copy failed"));}
            });
            AboutAction(links,T("변경 이력","Releases"),()=>OpenInfo(UpdateFeed.Repo,""));
            AboutAction(links,T("라이선스","Licenses"),()=>OpenInfo(UpdateInstaller.Self,"--licenses"));
            updateStatus=new TextBlock{TextWrapping=TextWrapping.Wrap,Foreground=Color("#89F3CD"),Margin=new Thickness(0,17,0,9)};
            panel.Children.Add(updateStatus);
            notes=new TextBlock{TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,2,0,10)};
            panel.Children.Add(notes);
            var actions=new WrapPanel();panel.Children.Add(actions);
            check=AboutAction(actions,"",()=>CheckUpdates(true,false));
            install=AboutAction(actions,T("설치 후 재시작","Install and restart"),()=>Schedule(true,false));
            install.Background=Color("#133A33");install.Foreground=Color("#89F3CD");install.BorderBrush=Color("#307363");
            whenClosed=AboutAction(actions,"",delegate {
                if(scheduled!=null) {scheduled=null;UpdateBadge();} else Schedule(false,false);
            });
            skip=AboutAction(actions,T("이 버전 건너뛰기","Skip version"),delegate {
                p.SkippedVersion=available.version;SaveSettings();available=null;
                updateMessage=T("이 버전을 건너뜁니다.","Release skipped.");UpdateBadge();
            });
            restore=AboutAction(actions,T("이전 버전 복원","Restore previous"),()=>Schedule(true,true));
            panel.Children.Add(new Separator{Margin=new Thickness(0,12,0,9)});
            AboutOption(panel,T("하루 한 번 자동 확인","Check daily"),!p.DisableUpdateChecks,v=>p.DisableUpdateChecks=!v);
            AboutOption(panel,T("새 버전 자동 다운로드","Automatically download updates"),!p.DisableAutoDownload,v=>p.DisableAutoDownload=!v);
            AboutOption(panel,T("베타 및 출시 후보 포함","Include beta and release candidates"),p.PreviewUpdates,v=>{
                p.PreviewUpdates=v;p.LastUpdateCheck=0;scheduled=null;available=null;updateMessage=null;
            });
            var close=new WrapPanel{HorizontalAlignment=HorizontalAlignment.Right};panel.Children.Add(close);
            AboutAction(close,T("닫기","Close"),()=>about.Close()).IsCancel=true;
            UpdateBadge();about.Show();
        }
        void OpenInfo(string path,string args)
        {
            try {Process.Start(new ProcessStartInfo(path,args){UseShellExecute=true});}
            catch(Exception) {Message(T("열 수 없습니다.","Could not open."));}
        }
    }
}
