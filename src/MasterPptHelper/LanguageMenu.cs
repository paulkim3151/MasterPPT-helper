using System;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Threading;

namespace MasterPptHelper
{
    internal sealed partial class MainWindow
    {
        bool LanguageMenuOpen {get {return Get<Grid>("LanguageOverlay").Visibility==Visibility.Visible;}}

        void BindLanguageMenu()
        {
            Click("LanguageMenu",delegate {
                var panel=Get<Border>("LanguagePanel");
                var button=Btn("LanguageMenu");
                var root=Get<Grid>("Root");
                var corner=button.TranslatePoint(new Point(button.ActualWidth,button.ActualHeight),root);
                panel.Margin=new Thickness(Math.Max(0,corner.X-panel.Width),Math.Max(0,Math.Min(corner.Y+5,root.ActualHeight-216)),0,0);
                Visible("LanguageOverlay",true);
                language.Focus();
            });
            Get<Border>("LanguageDismiss").MouseDown+=delegate(object sender,System.Windows.Input.MouseButtonEventArgs e) {
                e.Handled=true;CloseLanguageMenu();
            };
            Window.Deactivated+=delegate {if(LanguageMenuOpen)CloseLanguageMenu();};
            Window.SizeChanged+=delegate {if(LanguageMenuOpen)CloseLanguageMenu();};
            language.SelectionChanged+=delegate {ValidateLanguages();};
            secondary.SelectionChanged+=delegate {ValidateLanguages();};
            Btn("SwapLanguages").Click+=delegate {
                var primary=language.SelectedValue;
                language.SelectedValue=secondary.SelectedValue;
                secondary.SelectedValue=primary;
            };
            Btn("CancelLanguages").Click+=delegate {CloseLanguageMenu();};
            Btn("ApplyLanguages").Click+=delegate {ApplyLanguages();};
        }

        void CloseLanguageMenu()
        {
            Visible("LanguageOverlay",false);
            language.SelectedValue=Model.Language;
            secondary.SelectedValue=Model.SecondaryLanguage;
            FocusBoard();
        }

        void RefreshLanguages()
        {
            if(LanguageMenuOpen)CloseLanguageMenu();
            var options=LanguageOption.Build(Model.Deck.Languages,En);
            language.ItemsSource=options;
            var others=options.GetRange(0,options.Count);
            others.Insert(0,LanguageOption.Off(En));
            secondary.ItemsSource=others;
            secondary.IsEnabled=options.Count>1;
            Visible("LanguageMenu",options.Count>0);
            Visible("Language",options.Count>0);
            language.SelectedValue=Model.Language;
            secondary.SelectedValue=Model.SecondaryLanguage;
            UpdateLanguageSummary();
        }

        void UpdateLanguageSummary()
        {
            bool dual=Model.SecondaryLanguage!=0;
            string summary=language.Text+(dual?" + "+secondary.Text:"");
            Txt("LanguageSummary").Text=language.Text;
            Grid.SetColumnSpan(Txt("LanguageSummary"),dual?1:3);
            Visible("LanguagePlus",dual);
            Visible("SecondarySummary",dual);
            Txt("SecondarySummary").Text=secondary.Text;
            AutomationProperties.SetName(Btn("LanguageMenu"),summary);
            Btn("LanguageMenu").ToolTip=summary+"\n"+T(
                "운영 화면에 표시할 가사 언어를 두 개까지 선택합니다.\n송출 중인 PowerPoint 화면에는 영향을 주지 않습니다.",
                "Choose up to two lyric languages for the operator view.\nThis does not change the PowerPoint slide show.");
            ValidateLanguages();
        }

        void ValidateLanguages()
        {
            var first=language.SelectedItem as LanguageOption;
            var second=secondary.SelectedItem as LanguageOption;
            bool valid=first!=null && second!=null && first.Id!=second.Id;
            Btn("ApplyLanguages").IsEnabled=valid;
            Btn("SwapLanguages").IsEnabled=valid && second.Id!=0;
            Txt("LanguageHint").Text=!valid ? T("서로 다른 언어를 선택하세요.","Choose two different languages.") :
                Model.Settings.SecondaryLanguage!=0 && Model.SecondaryLanguage==0 && second.Id==0 ?
                T("이 문서에서는 저장한 두 언어를 함께 표시할 수 없습니다.","The saved pair is unavailable in this presentation.") :
                T("운영 화면에만 적용됩니다.","Only affects the operator view.");
        }

        void ApplyLanguages()
        {
            if(!Btn("ApplyLanguages").IsEnabled)return;
            int first=(int)language.SelectedValue,second=(int)secondary.SelectedValue;
            if(first==Model.Language && second==Model.SecondaryLanguage) {CloseLanguageMenu();return;}
            Model.Settings.Language=first;
            Model.Settings.SecondaryLanguage=second;
            CloseLanguageMenu();
            UpdateLanguageSummary();

            // Keep the same fractional top row when the operator has paused auto-scroll.
            var viewer=FindScroll(board);
            double position=scrollPaused && viewer!=null && viewer.ExtentHeight>0 ?
                viewer.VerticalOffset/viewer.ExtentHeight : -1;
            BuildRows();
            UpdateParts();
            if(position<0)Scroll();
            else {
                int version=scrollVersion;
                Window.Dispatcher.BeginInvoke(new Action(delegate {
                    if(version==scrollVersion && scrollPaused)viewer.ScrollToVerticalOffset(position*viewer.ExtentHeight);
                }),DispatcherPriority.Loaded);
            }
            SaveSettings();
        }
    }
}
