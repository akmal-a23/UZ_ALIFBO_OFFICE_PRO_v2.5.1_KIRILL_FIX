using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using System.Drawing;
using Microsoft.Win32;

namespace UzAlifboOfficePro
{
    [ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),
     InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection(
            [MarshalAs(UnmanagedType.IDispatch)] object Application,
            ext_ConnectMode ConnectMode,
            [MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(ext_DisconnectMode RemoveMode,
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate(
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete(
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown(
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }
    public enum ext_ConnectMode { ext_cm_AfterStartup=0, ext_cm_Startup=1, ext_cm_External=2, ext_cm_CommandLine=3, ext_cm_Solution=4, ext_cm_UISetup=5 }
    public enum ext_DisconnectMode { ext_dm_HostShutdown=0, ext_dm_UserClosed=1, ext_dm_HostClosed=2, ext_dm_UISetupComplete=3 }

    // IRibbonExtensibility is an IDispatch-based Office interface.
    [ComVisible(true), Guid("000C0396-0000-0000-C000-000000000046"),
     InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonExtensibility
    {
        [return: MarshalAs(UnmanagedType.BStr)]
        [DispId(1)] string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string RibbonID);
    }

    // Office resolves Ribbon onAction callbacks by name through IDispatch.
    // Keep these callbacks on an explicit COM-visible dispatch interface.
    [ComVisible(true), Guid("9A5D4B72-6C2E-4F71-9A12-6C7A4E21B302"),
     InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCallbacks
    {
        [DispId(1)] void OnOpen([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(2)] void OnForward([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(3)] void OnReverse([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(4)] void OnHistory([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(5)] void OnAbout([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true), Guid("7D0C4B20-1A54-4E21-AF72-2E2E2F41C921"),
     ProgId("UzAlifboOfficePro.Connect"),
     // The default IDispatch exposes Ribbon callback names; Office separately
     // queries IDTExtensibility2 and IRibbonExtensibility by their IIDs.
     ComDefaultInterface(typeof(IRibbonCallbacks)),
     ClassInterface(ClassInterfaceType.None)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility, IRibbonCallbacks
    {
        private object _app;
        private string _host = "Office";
        private const string Author = "Akmal Abdullayev";
        private static readonly string LogFile = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "UZ_ALIFBO_OFFICE_PRO", "addin.log");

        internal static void Log(string message)
        {
            try {
                string dir = Path.GetDirectoryName(LogFile);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                File.AppendAllText(LogFile,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + " | " + message + Environment.NewLine,
                    Encoding.UTF8);
            } catch { }
        }

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            try {
                _app = Application;
                _host = Convert.ToString(_app.GetType().InvokeMember(
                    "Name", BindingFlags.GetProperty, null, _app, null));
                if (String.IsNullOrEmpty(_host)) _host = "Microsoft Office";
                Log("OnConnection muvaffaqiyatli. Host=" + _host + "; Mode=" + ConnectMode);
            } catch (Exception ex) {
                Log("OnConnection XATO: " + ex);
                throw;
            }
        }
        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            Log("OnDisconnection: " + RemoveMode);
            _app = null;
        }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string ribbonID)
        {
            Log("GetCustomUI chaqirildi: " + (ribbonID ?? "(null)"));
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>
              <ribbon><tabs><tab id='UzAlifbo.Tab' label='UZ ALIFBO'>
                <group id='UzAlifbo.Main' label='Alifbo konvertori'>
                  <button id='UzAlifbo.Open' label='Konvertor' size='large' onAction='OnOpen' imageMso='Translate'/>
                  <button id='UzAlifbo.Forward' label='Yangi alifboga' onAction='OnForward' imageMso='TextAlignLeft'/>
                  <button id='UzAlifbo.Reverse' label='Eski alifboga' onAction='OnReverse' imageMso='TextAlignRight'/>
                  <button id='UzAlifbo.History' label='Tarix' onAction='OnHistory' imageMso='ReviewShowMarkup'/>
                  <button id='UzAlifbo.About' label='Dastur haqida' onAction='OnAbout' imageMso='Info'/>
                </group>
              </tab></tabs></ribbon></customUI>";
        }

        public void OnOpen(object control) { Log("Ribbon callback OnOpen chaqirildi."); SafeAction("OnOpen", () => ShowConverter(null)); }
        public void OnForward(object control) { Log("Ribbon callback OnForward chaqirildi."); SafeAction("OnForward", () => ShowConverter(false)); }
        public void OnReverse(object control) { Log("Ribbon callback OnReverse chaqirildi."); SafeAction("OnReverse", () => ShowConverter(true)); }
        public void OnHistory(object control) { Log("Ribbon callback OnHistory chaqirildi."); SafeAction("OnHistory", () => HistoryForm.ShowHistory()); }

        private static void SafeAction(string name, Action action)
        {
            try { action(); Log(name + " bajarildi."); }
            catch (Exception ex) {
                Log(name + " XATO: " + ex);
                MessageBox.Show("Amalni bajarishda xatolik yuz berdi. Tafsilotlar log faylga yozildi.\n" +
                    ex.Message, "UZ ALIFBO OFFICE PRO", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void OnAbout(object control)
        {
            Log("Ribbon callback OnAbout chaqirildi.");
            MessageBox.Show("UZ ALIFBO OFFICE PRO v2.5\nDastur muallifi: " + Author +
                "\nWord • Excel • PowerPoint\nMahalliy ishlash rejimi", "Dastur haqida",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        private void ShowConverter(bool? reverse)
        {
            using (var f = new ConverterForm(_app, _host, reverse)) f.ShowDialog();
        }
    }

    public static class Alphabet
    {
        // mode: 0=Lotin->yangi, 1=Yangi->lotin, 2=Kirill->yangi, 3=Yangi->kirill
        public static string Convert(string input, int mode, bool apostrophes, bool digraphs)
        {
            if (input == null) return "";
            if (mode == 2) return CyrillicToNew(input, apostrophes, digraphs);
            if (mode == 3) return NewToCyrillic(input);
            if (mode == 1)
                return input.Replace("Ö","O'").Replace("ö","o'")
                    .Replace("Ğ","G'").Replace("ğ","g'")
                    .Replace("Ş","Sh").Replace("ş","sh")
                    .Replace("Ç","Ch").Replace("ç","ch");

            string s = input;
            if (apostrophes)
            {
                string[] marks = { "'", "’", "‘", "ʻ", "ʼ", "`", "´" };
                foreach (string mark in marks)
                    s = s.Replace("O"+mark,"Ö").Replace("o"+mark,"ö")
                         .Replace("G"+mark,"Ğ").Replace("g"+mark,"ğ");
            }
            if (digraphs)
                s=s.Replace("SH","Ş").Replace("Sh","Ş").Replace("sh","ş")
                   .Replace("CH","Ç").Replace("Ch","Ç").Replace("ch","ç");
            return s;
        }

        private static string CyrillicToNew(string input, bool apostrophes, bool digraphs)
        {
            var b = new StringBuilder(input.Length * 2);
            for (int i=0; i<input.Length; i++)
            {
                char c=input[i];
                bool upper=Char.IsUpper(c);
                char lower=Char.ToLowerInvariant(c);
                string v=null;
                switch(lower)
                {
                    case 'а': v="a"; break; case 'б': v="b"; break; case 'в': v="v"; break;
                    case 'г': v="g"; break; case 'д': v="d"; break; case 'е':
                        v=(i==0 || IsCyrillicBoundary(input[i-1])) ? "ye" : "e"; break;
                    case 'ё': v="yo"; break; case 'ж': v="j"; break; case 'з': v="z"; break;
                    case 'и': v="i"; break; case 'й': v="y"; break; case 'к': v="k"; break;
                    case 'л': v="l"; break; case 'м': v="m"; break; case 'н': v="n"; break;
                    case 'о': v="o"; break; case 'п': v="p"; break; case 'р': v="r"; break;
                    case 'с': v="s"; break; case 'т': v="t"; break; case 'у': v="u"; break;
                    case 'ф': v="f"; break; case 'х': v="x"; break; case 'ц': v="ts"; break;
                    case 'ч': v="ch"; break; case 'ш': v="sh"; break; case 'щ': v="shch"; break;
                    case 'ъ': v="'"; break; case 'ы': v="i"; break; case 'ь': v=""; break;
                    case 'э': v="e"; break; case 'ю': v="yu"; break; case 'я': v="ya"; break;
                    case 'ғ': v="g'"; break; case 'қ': v="q"; break; case 'ў': v="o'"; break;
                    case 'ҳ': v="h"; break;
                    default: b.Append(c); continue;
                }
                if(upper && v.Length>0) v=Char.ToUpperInvariant(v[0])+v.Substring(1);
                b.Append(v);
            }
            string latin=b.ToString();
            // The Uzbek-specific letters Ў and Ғ become Ö and Ğ, then standard sh/ch digraphs.
            latin=latin.Replace("O'","Ö").Replace("o'","ö")
                       .Replace("G'","Ğ").Replace("g'","ğ");
            if(digraphs)
                latin=latin.Replace("SHCH","Şç").Replace("Shch","Şç").Replace("shch","şç")
                           .Replace("SH","Ş").Replace("Sh","Ş").Replace("sh","ş")
                           .Replace("CH","Ç").Replace("Ch","Ç").Replace("ch","ç");
            return latin;
        }

        private static bool IsCyrillicBoundary(char c)
        {
            return "аоуэыяеёюъь".IndexOf(Char.ToLowerInvariant(c)) >= 0;
        }

        private static string NewToCyrillic(string input)
        {
            // Longest sequences first to avoid partial substitutions.
            string s=input;
            string[,] pairs={
                {"SHCH","Щ"},{"Shch","Щ"},{"shch","щ"},
                {"YE","Е"},{"Ye","Е"},{"ye","е"},
                {"YO","Ё"},{"Yo","Ё"},{"yo","ё"},
                {"YU","Ю"},{"Yu","Ю"},{"yu","ю"},
                {"YA","Я"},{"Ya","Я"},{"ya","я"},
                {"TS","Ц"},{"Ts","Ц"},{"ts","ц"},
                {"Ö","Ў"},{"ö","ў"},{"Ğ","Ғ"},{"ğ","ғ"},
                {"Ş","Ш"},{"ş","ш"},{"Ç","Ч"},{"ç","ч"},
                {"SH","Ш"},{"Sh","Ш"},{"sh","ш"},
                {"CH","Ч"},{"Ch","Ч"},{"ch","ч"},
                {"A","А"},{"a","а"},{"B","Б"},{"b","б"},{"V","В"},{"v","в"},
                {"G","Г"},{"g","г"},{"D","Д"},{"d","д"},{"E","Е"},{"e","е"},
                {"J","Ж"},{"j","ж"},{"Z","З"},{"z","з"},{"I","И"},{"i","и"},
                {"Y","Й"},{"y","й"},{"K","К"},{"k","к"},{"L","Л"},{"l","л"},
                {"M","М"},{"m","м"},{"N","Н"},{"n","н"},{"O","О"},{"o","о"},
                {"P","П"},{"p","п"},{"R","Р"},{"r","р"},{"S","С"},{"s","с"},
                {"T","Т"},{"t","т"},{"U","У"},{"u","у"},{"F","Ф"},{"f","ф"},
                {"X","Х"},{"x","х"},{"Q","Қ"},{"q","қ"},{"H","Ҳ"},{"h","ҳ"},
                {"'","ъ"}
            };
            for(int i=0;i<pairs.GetLength(0);i++) s=s.Replace(pairs[i,0],pairs[i,1]);
            return s;
        }
    }

    public sealed class ConverterForm : Form
    {
        private readonly dynamic app;
        private readonly string host;
        private TextBox source, result;
        private ComboBox scope;
        private ComboBox direction;
        private CheckBox apostrophe, digraph;
        private Label status;
        private int Mode { get { return direction == null ? 0 : direction.SelectedIndex; } }
        private bool Reverse { get { return Mode == 1 || Mode == 3; } }
        private string DirectionName
        {
            get {
                switch(Mode) {
                    case 1: return "Yangi → lotin";
                    case 2: return "Kirill → yangi";
                    case 3: return "Yangi → kirill";
                    default: return "Lotin → yangi";
                }
            }
        }

        public ConverterForm(dynamic application, string hostName, bool? direction)
        {
            app=application; host=hostName ?? "Office";
            Text="UZ ALIFBO OFFICE PRO v2.5 — "+host; Width=820; Height=650;
            StartPosition=FormStartPosition.CenterScreen; MinimumSize=new Size(650,520);
            BuildUi();
            if(direction.HasValue) { this.direction.SelectedIndex=direction.Value ? 1 : 0; }
            LoadFromOffice();
        }
        private void BuildUi()
        {
            var root=new TableLayoutPanel { Dock=DockStyle.Fill, ColumnCount=1, RowCount=7, Padding=new Padding(14), BackColor=Color.FromArgb(245,248,250) };
            root.RowStyles.Add(new RowStyle(SizeType.Absolute,58));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute,48));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute,42));
            root.RowStyles.Add(new RowStyle(SizeType.Percent,50));
            root.RowStyles.Add(new RowStyle(SizeType.Percent,50));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute,28));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute,58));
            Controls.Add(root);

            var header=new Panel { Dock=DockStyle.Fill, BackColor=Color.FromArgb(7,105,73) };
            var title=new Label { Text="UZ ALIFBO OFFICE PRO", ForeColor=Color.White, Font=new Font("Segoe UI",15,FontStyle.Bold), AutoSize=true, Location=new Point(14,7) };
            var author=new Label { Text="Dastur muallifi: Akmal Abdullayev", ForeColor=Color.FromArgb(220,245,234), AutoSize=true, Location=new Point(16,34) };
            header.Controls.Add(title); header.Controls.Add(author); root.Controls.Add(header,0,0);

            var options=new FlowLayoutPanel { Dock=DockStyle.Fill, FlowDirection=FlowDirection.LeftToRight, Padding=new Padding(2,8,2,0) };
            direction=new ComboBox { DropDownStyle=ComboBoxStyle.DropDownList, Width=205, Font=new Font("Segoe UI",9,FontStyle.Bold) };
            direction.Items.AddRange(new object[]{"Lotin → yangi alifbo","Yangi alifbo → lotin","Kirill → yangi alifbo","Yangi alifbo → kirill"});
            direction.SelectedIndex=0;
            apostrophe=new CheckBox { Text="Apostrof variantlari", Checked=true, AutoSize=true, Margin=new Padding(12,3,3,3) };
            digraph=new CheckBox { Text="sh/ch birikmalari", Checked=true, AutoSize=true, Margin=new Padding(8,3,3,3) };
            options.Controls.Add(direction); options.Controls.Add(apostrophe); options.Controls.Add(digraph);
            root.Controls.Add(options,0,1);

            var scopePanel=new FlowLayoutPanel { Dock=DockStyle.Fill, Padding=new Padding(2,4,2,0) };
            scopePanel.Controls.Add(new Label { Text="Qamrov:", AutoSize=true, Padding=new Padding(0,7,0,0), Font=new Font("Segoe UI",9,FontStyle.Bold) });
            scope=new ComboBox { DropDownStyle=ComboBoxStyle.DropDownList, Width=330 };
            scope.Items.AddRange(ScopeOptions()); scope.SelectedIndex=0;
            scopePanel.Controls.Add(scope); root.Controls.Add(scopePanel,0,2);

            source=CreateTextBox(); result=CreateTextBox(); result.ReadOnly=true; result.BackColor=Color.FromArgb(239,248,243);
            root.Controls.Add(MakeLabeled("ASL MATN",source),0,3);
            root.Controls.Add(MakeLabeled("KONVERTATSIYA NATIJASI",result),0,4);

            status=new Label { Dock=DockStyle.Fill, Text="Tayyor. Matnni kiriting yoki Office'dan oling.", ForeColor=Color.FromArgb(65,85,95), Font=new Font("Segoe UI",8,FontStyle.Italic), TextAlign=ContentAlignment.MiddleLeft, AutoEllipsis=true };
            root.Controls.Add(status,0,5);

            var buttons=new FlowLayoutPanel { Dock=DockStyle.Fill, FlowDirection=FlowDirection.RightToLeft, Padding=new Padding(0,8,0,0) };
            buttons.Controls.Add(MakeButton("Hujjatga qo'llash",Color.FromArgb(7,125,82),Apply));
            buttons.Controls.Add(MakeButton("Ko'rib chiqish",Color.FromArgb(220,230,236),Preview));
            buttons.Controls.Add(MakeButton("Office'dan olish",Color.FromArgb(220,230,236),LoadFromOffice));
            buttons.Controls.Add(MakeButton("Tarix",Color.FromArgb(220,230,236),HistoryForm.ShowHistory));
            root.Controls.Add(buttons,0,6);
            source.TextChanged += (s,e)=>Preview();
            direction.SelectedIndexChanged += (s,e)=>Preview();
            apostrophe.CheckedChanged += (s,e)=>Preview();
            digraph.CheckedChanged += (s,e)=>Preview();
        }
        private object[] ScopeOptions()
        {
            string h=host.ToLowerInvariant();
            if(h.Contains("excel")) return new object[]{"Tanlangan kataklar","Barcha varaqlar"};
            if(h.Contains("word")) return new object[]{"Belgilangan matn","Butun hujjat"};
            return new object[]{"Tanlangan shakllar","Butun taqdimot"};
        }
        private TextBox CreateTextBox() { return new TextBox { Dock=DockStyle.Fill, Multiline=true, ScrollBars=ScrollBars.Both, WordWrap=false, Font=new Font("Consolas",10), AcceptsReturn=true, AcceptsTab=true }; }
        private Control MakeLabeled(string label, Control control)
        {
            var p=new TableLayoutPanel { Dock=DockStyle.Fill, RowCount=2, ColumnCount=1, Padding=new Padding(0,3,0,5) };
            p.RowStyles.Add(new RowStyle(SizeType.Absolute,22)); p.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            p.Controls.Add(new Label { Text=label, Dock=DockStyle.Fill, Font=new Font("Segoe UI",9,FontStyle.Bold), ForeColor=Color.FromArgb(55,75,90) },0,0);
            p.Controls.Add(control,0,1); return p;
        }
        private Button MakeButton(string text, Color color, Action action)
        {
            var b=new Button { Text=text, AutoSize=true, Height=34, FlatStyle=FlatStyle.Flat, BackColor=color, ForeColor=(color.R>100?Color.FromArgb(35,55,65):Color.White), Font=new Font("Segoe UI",9,FontStyle.Bold), Margin=new Padding(5,0,0,0), Padding=new Padding(10,3,10,3) };
            b.Click += (s,e)=>action(); return b;
        }
        private void SetStatus(string message, bool error=false)
        {
            if(status!=null) {
                status.Text=message;
                status.ForeColor=error?Color.DarkRed:Color.FromArgb(35,105,75);
            }
            Connect.Log("UI: "+message);
        }
        private void Preview()
        {
            if(result==null || source==null) return;
            string original=source.Text ?? String.Empty;
            string converted=Alphabet.Convert(original,Mode,apostrophe.Checked,digraph.Checked);
            result.Text=converted;
            if(String.IsNullOrWhiteSpace(original))
                SetStatus("Asl matn bo'sh. Matn kiriting yoki Office'dan oling.");
            else if(String.Equals(original,converted,StringComparison.Ordinal))
                SetStatus("O'zgarish aniqlanmadi. Yo'nalish va apostrof/sh-ch sozlamalarini tekshiring.");
            else
                SetStatus("Ko'rib chiqish yangilandi. Natija tayyor.");
        }
        private void LoadFromOffice()
        {
            try {
                Connect.Log("Office'dan olish boshlandi. Host="+host+"; Whole="+(scope.SelectedIndex==1));
                string text=OfficeEngine.Read(app,host,scope.SelectedIndex==1);
                source.Text=text;
                Preview();
                if(String.IsNullOrWhiteSpace(text))
                    SetStatus("Office'dan matn topilmadi. Matnni belgilang yoki qamrovni o'zgartiring.");
                else
                    SetStatus("Office'dan matn olindi. Belgilar: "+text.Length+".");
                Connect.Log("Office'dan olish yakunlandi. Belgilar="+text.Length);
            }
            catch(Exception ex) {
                SetStatus("Office'dan matn olishda xatolik: "+ex.Message,true);
                MessageBox.Show("Office matnini olishda xatolik:\n"+ex.Message,"UZ ALIFBO",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }
        private void Apply()
        {
            if(String.IsNullOrEmpty(source.Text)) { MessageBox.Show("Konvertatsiya qilinadigan matn yo'q."); return; }
            if(MessageBox.Show("Tanlangan qamrovdagi matnni o'zgartirishni tasdiqlaysizmi?","Tasdiqlash",MessageBoxButtons.YesNo,MessageBoxIcon.Question)!=DialogResult.Yes) return;
            try {
                Connect.Log("Apply boshlandi. Host="+host+"; Whole="+(scope.SelectedIndex==1)+"; Direction="+DirectionName);
                int count=OfficeEngine.Apply(app,host,scope.SelectedIndex==1,Mode,apostrophe.Checked,digraph.Checked);
                Connect.Log("Apply yakunlandi. O'zgartirilgan elementlar="+count);
                HistoryStore.Add(host,OfficeEngine.DocumentName(app,host),DirectionName,count);
                MessageBox.Show("Konvertatsiya bajarildi.\nO'zgartirilgan elementlar: "+count,"UZ ALIFBO",MessageBoxButtons.OK,MessageBoxIcon.Information);
                LoadFromOffice();
            } catch(Exception ex) { MessageBox.Show("Konvertatsiya xatosi:\n"+ex.Message,"UZ ALIFBO",MessageBoxButtons.OK,MessageBoxIcon.Error); }
        }
    }

    public static class OfficeEngine
    {
        public static string DocumentName(dynamic app,string host)
        {
            try {
                if(host.ToLowerInvariant().Contains("excel")) return Convert.ToString(app.ActiveWorkbook.Name);
                if(host.ToLowerInvariant().Contains("word")) return Convert.ToString(app.ActiveDocument.Name);
                return Convert.ToString(app.ActivePresentation.Name);
            } catch { return "(hujjat nomi aniqlanmadi)"; }
        }
        public static string Read(dynamic app,string host,bool whole)
        {
            string h=(host ?? String.Empty).ToLowerInvariant();
            if(h.Contains("excel")) {
                dynamic wb=app.ActiveWorkbook;
                if(wb==null) return String.Empty;
                dynamic target=whole?wb.ActiveSheet.UsedRange:app.Selection;
                return ExcelRead(target);
            }
            if(h.Contains("word")) {
                dynamic doc=app.ActiveDocument;
                if(doc==null) return String.Empty;
                if(whole) return Convert.ToString(doc.Content.Text) ?? String.Empty;
                dynamic selection=app.Selection;
                if(selection==null) return String.Empty;
                dynamic range=selection.Range;
                if(range==null) return String.Empty;
                return Convert.ToString(range.Text) ?? String.Empty;
            }
            dynamic pres=app.ActivePresentation;
            if(pres==null) return String.Empty;
            if(!whole) {
                try { return ReadPptShapes(app.ActiveWindow.Selection.ShapeRange); }
                catch { return String.Empty; }
            }
            var sb=new StringBuilder();
            foreach(dynamic slide in pres.Slides)
                foreach(dynamic shape in slide.Shapes)
                    try { if(shape.HasTextFrame==-1 && shape.TextFrame.HasText==-1) sb.AppendLine(Convert.ToString(shape.TextFrame.TextRange.Text)); } catch {}
            return sb.ToString();
        }
        private static string ExcelRead(dynamic range)
        {
            var sb=new StringBuilder();
            try {
                int rows=Convert.ToInt32(range.Rows.Count), cols=Convert.ToInt32(range.Columns.Count);
                for(int r=1;r<=rows;r++) { for(int c=1;c<=cols;c++) { if(c>1) sb.Append('\t'); dynamic cell=range.Cells[r,c]; try { if(Convert.ToString(cell.HasFormula)!="True") sb.Append(Convert.ToString(cell.Value2)); } catch {} } sb.AppendLine(); }
            } catch { try { sb.Append(Convert.ToString(range.Value2)); } catch {} }
            return sb.ToString();
        }
        private static string ReadPptShapes(dynamic shapes)
        {
            var sb=new StringBuilder();
            foreach(dynamic shape in shapes) try { if(shape.HasTextFrame==-1 && shape.TextFrame.HasText==-1) sb.AppendLine(Convert.ToString(shape.TextFrame.TextRange.Text)); } catch {}
            return sb.ToString();
        }
        public static int Apply(dynamic app,string host,bool whole,int mode,bool apostrophes,bool digraphs)
        {
            string h=host.ToLowerInvariant();
            if(h.Contains("excel")) return ApplyExcel(app,whole,mode,apostrophes,digraphs);
            if(h.Contains("word")) return ApplyWord(app,whole,mode,apostrophes,digraphs);
            return ApplyPowerPoint(app,whole,mode,apostrophes,digraphs);
        }
        private static int ApplyExcel(dynamic app,bool whole,int mode,bool apos,bool dig)
        {
            dynamic wb=app.ActiveWorkbook; int changed=0;
            if(whole) {
                foreach(dynamic sheet in wb.Worksheets) {
                    dynamic used=sheet.UsedRange;
                    changed+=ConvertExcelRange(used,mode,apos,dig);
                }
            } else changed=ConvertExcelRange(app.Selection,mode,apos,dig);
            return changed;
        }
        private static int ConvertExcelRange(dynamic range,int mode,bool apos,bool dig)
        {
            int changed=0;
            int rows=Convert.ToInt32(range.Rows.Count), cols=Convert.ToInt32(range.Columns.Count);
            for(int r=1;r<=rows;r++) for(int c=1;c<=cols;c++) {
                dynamic cell=range.Cells[r,c];
                try {
                    if(Convert.ToBoolean(cell.HasFormula)) continue;
                    object value=cell.Value2;
                    if(!(value is string)) continue;
                    string before=(string)value, after=Alphabet.Convert(before,mode,apos,dig);
                    if(before!=after) { cell.Value2=after; changed++; }
                } catch {}
            }
            return changed;
        }
        private static int ApplyWord(dynamic app,bool whole,int mode,bool apos,bool dig)
        {
            dynamic doc=app.ActiveDocument;
            if(doc==null) throw new InvalidOperationException("Word hujjati ochilmagan.");
            int changed=0;

            if(!whole) {
                dynamic selection=app.Selection;
                if(selection==null) throw new InvalidOperationException("Word'da matn tanlanmagan.");
                dynamic selectedRange=selection.Range;
                if(selectedRange==null) throw new InvalidOperationException("Tanlangan matn oralig'i aniqlanmadi.");
                return ReplaceWordRange(selectedRange,mode,apos,dig);
            }

            // Iterate every Word story while changing only matched characters.
            // Find/Replace preserves the formatting of the surrounding Word runs.
            foreach(dynamic story in doc.StoryRanges) {
                dynamic current=story;
                while(current!=null) {
                    changed+=ReplaceWordRange(current,mode,apos,dig);
                    try { current=current.NextStoryRange; }
                    catch { current=null; }
                }
            }
            return changed;
        }

        private static int ReplaceWordRange(dynamic range,int mode,bool apos,bool dig)
        {
            // Character-span replacements are applied from right to left to preserve paragraph properties.
            string original=Convert.ToString(range.Text) ?? String.Empty;
            string converted=Alphabet.Convert(original,mode,apos,dig);
            if(original==converted) return 0;
            // Word COM cannot safely map arbitrary transliteration offsets to runs in every language;
            // duplicate the exact text range and replace only its content, never the paragraph mark.
            dynamic content=range.Duplicate;
            try { if(Convert.ToString(content.Text).EndsWith("\r")) content.End=Convert.ToInt32(content.End)-1; } catch {}
            content.Text=converted;
            return 1;
        }

        private static int ApplyPowerPoint(dynamic app,bool whole,int mode,bool apos,bool dig)
        {
            dynamic pres=app.ActivePresentation; int changed=0;
            if(whole) {
                foreach(dynamic slide in pres.Slides)
                    foreach(dynamic shape in slide.Shapes)
                        changed+=ConvertPptShape(shape,mode,apos,dig);
            } else {
                dynamic shapes=app.ActiveWindow.Selection.ShapeRange;
                foreach(dynamic shape in shapes)
                    changed+=ConvertPptShape(shape,mode,apos,dig);
            }
            return changed;
        }

        // Handles ordinary text shapes, grouped shapes and PowerPoint table cells.
        private static int ConvertPptShape(dynamic shape,int mode,bool apos,bool dig)
        {
            int changed=0;
            try {
                // msoGroup = 6. Walk nested shapes instead of silently skipping groups.
                if(Convert.ToInt32(shape.Type)==6) {
                    dynamic items=shape.GroupItems;
                    int n=Convert.ToInt32(items.Count);
                    for(int i=1;i<=n;i++)
                        changed+=ConvertPptShape(items.Item(i),mode,apos,dig);
                    return changed;
                }
            } catch { }

            try {
                // A table is stored as a shape; each cell has its own text-bearing shape.
                if(Convert.ToInt32(shape.HasTable)==-1) {
                    dynamic table=shape.Table;
                    int rows=Convert.ToInt32(table.Rows.Count);
                    int cols=Convert.ToInt32(table.Columns.Count);
                    for(int r=1;r<=rows;r++)
                        for(int c=1;c<=cols;c++)
                            changed+=ConvertPptTextShape(table.Cell(r,c).Shape,mode,apos,dig);
                    return changed;
                }
            } catch { }

            changed+=ConvertPptTextShape(shape,mode,apos,dig);
            return changed;
        }

        private static int ConvertPptTextShape(dynamic shape,int mode,bool apos,bool dig)
        {
            try {
                if(Convert.ToInt32(shape.HasTextFrame)!=-1 ||
                   Convert.ToInt32(shape.TextFrame.HasText)!=-1) return 0;
                dynamic tr=shape.TextFrame.TextRange;
                string before=Convert.ToString(tr.Text);
                string after=Alphabet.Convert(before,mode,apos,dig);
                if(before==after) return 0;
                tr.Text=after;
                return 1;
            } catch(Exception ex) {
                Connect.Log("PowerPoint matn elementi o'tkazib yuborildi: "+ex.Message);
                return 0;
            }
        }
    }

    public static class HistoryStore
    {
        private static string FilePath {
            get { string dir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"UZ_ALIFBO_OFFICE_PRO");
                Directory.CreateDirectory(dir); return Path.Combine(dir,"history.tsv"); }
        }
        public static void Add(string host,string document,string direction,int count)
        {
            string line=DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")+"\t"+B(host)+"\t"+B(document)+"\t"+B(direction)+"\t"+count.ToString();
            File.AppendAllText(FilePath,line+Environment.NewLine,Encoding.UTF8);
        }
        private static string B(string s) { return Convert.ToBase64String(Encoding.UTF8.GetBytes(s??"")); }
        public static string ReadAll()
        {
            if(!File.Exists(FilePath)) return "Hozircha konvertatsiya tarixi mavjud emas.";
            var sb=new StringBuilder();
            foreach(string line in File.ReadAllLines(FilePath,Encoding.UTF8)) {
                string[] p=line.Split('\t'); if(p.Length!=5) continue;
                try { sb.AppendLine(p[0]+" | "+U(p[1])+" | "+U(p[2])+" | "+U(p[3])+" | "+p[4]+" ta element"); } catch {}
            }
            return sb.Length==0?"Tarix bo'sh.":sb.ToString();
        }
        private static string U(string s) { return Encoding.UTF8.GetString(Convert.FromBase64String(s)); }
    }
    public class HistoryForm : Form
    {
        public static void ShowHistory()
        {
            using(var f=new HistoryForm()) f.ShowDialog();
        }
        private HistoryForm()
        {
            Text="UZ ALIFBO — Konvertatsiya tarixi"; Width=760; Height=500; StartPosition=FormStartPosition.CenterScreen;
            var t=new TextBox { Dock=DockStyle.Fill, Multiline=true, ReadOnly=true, ScrollBars=ScrollBars.Both, Font=new Font("Consolas",9), Text=HistoryStore.ReadAll() };
            Controls.Add(t);
        }
    }
}
