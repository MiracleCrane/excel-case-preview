using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using Extensibility;
using Office=Microsoft.Office.Core;
using X=Microsoft.Office.Interop.Excel;
[assembly:ComVisible(false)]
[assembly:System.Reflection.AssemblyVersion("1.0.3.0")]
[assembly:System.Reflection.AssemblyTitle("用例预览")]
namespace CaseLens {
    // Excel can temporarily hide panes when windows change. Only a close in the current
    // window is a dismissal. Programmatic hiding (for example a blank row) is transient.
    internal sealed class PanePreference {
        readonly HashSet<int> dismissed = new HashSet<int>();
        public bool Suppressed(int window){return dismissed.Contains(window);}
        public void Visibility(int owner,int active,bool visible,bool updating){
            if(!updating && owner!=0 && owner==active && !visible) dismissed.Add(owner);
        }
        public void Reopen(int window){dismissed.Remove(window);}
        public void Clear(){dismissed.Clear();}
    }
    internal sealed class Asset : IDisposable {
        public MemoryStream Stream;
        public Image Image;
        public bool Animated;
        public Asset(byte[] data,bool gif) {
            if (data.Length < 8 || (gif ? data[0]!=71 || data[1]!=73 || data[2]!=70 : data[0]!=137 || data[1]!=80 || data[2]!=78 || data[3]!=71)) throw new InvalidDataException();
            Stream = new MemoryStream(data,false);
            try {
                Image = Image.FromStream(Stream,false,true);
                Animated=gif && ImageAnimator.CanAnimate(Image);
            } catch {Stream.Dispose();throw;}
        }
        public void Dispose(){ Image.Dispose(); Stream.Dispose(); }
    }

    [ComVisible(true),Guid("5e138f18-9803-414f-9897-0183f29a84ce"),ProgId("CaseLens.EvidencePane"),ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class EvidencePane : UserControl {
        readonly Label title=new Label(),summary=new Label(),count=new Label(),note=new Label();
        readonly TableLayoutPanel stack = new TableLayoutPanel();
        readonly PictureBox picture=new PictureBox();
        readonly Button back=new Button(),next=new Button(),pause=new Button(),expand=new Button();
        readonly Timer timer=new Timer {Interval=4200};
        List<Asset> media=new List<Asset>();
        int index;
        bool play;
        Bitmap still;
        public EvidencePane(){
            AutoScaleMode=AutoScaleMode.None;
            Font=new Font("Microsoft YaHei UI",10f);
            BackColor=Color.White;
            ForeColor=Color.FromArgb(28,55,75);
            stack.Dock=DockStyle.Fill;stack.ColumnCount=1;stack.RowCount=6;stack.Margin=Padding.Empty;
            stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            Controls.Add(stack);
            foreach (float h in new float[]{56,76,30,0,38,30}) stack.RowStyles.Add(h==0?new RowStyle(SizeType.Percent,100):new RowStyle(SizeType.Absolute,h));
            foreach(var lb in new[]{title,summary,count,note}){lb.AutoSize=false;lb.Dock=DockStyle.Fill;lb.TextAlign=ContentAlignment.MiddleLeft;lb.Margin=new Padding(3,0,2,0);}
            title.Font=new Font(Font.FontFamily,12,FontStyle.Bold);
            count.ForeColor=Color.FromArgb(0,100,122);
            count.Font=new Font(Font.FontFamily,9,FontStyle.Bold);
            note.ForeColor=Color.FromArgb(75,93,108);note.Font=new Font(Font.FontFamily,9);
            stack.Controls.Add(title,0,0);stack.Controls.Add(summary,0,1);stack.Controls.Add(count,0,2);
            picture.Dock=DockStyle.Fill;picture.SizeMode=PictureBoxSizeMode.Zoom;picture.BackColor=Color.FromArgb(240,245,249);
            picture.Click+=delegate{Large();};
            stack.Controls.Add(picture,0,3);
            var row=new TableLayoutPanel{ColumnCount=4,RowCount=1,Dock=DockStyle.Fill,Padding=Padding.Empty,Margin=Padding.Empty};
            stack.Controls.Add(row,0,4);stack.Controls.Add(note,0,5);
            var btns=new[]{back,pause,next,expand};var texts=new[]{"上一张","暂停","下一张","放大"};
            for(int i=0;i<4;i++){
                var b=btns[i];b.Text=texts[i];b.Dock=DockStyle.Fill;b.Font=new Font(Font.FontFamily,9);
                b.FlatStyle=FlatStyle.Flat;b.FlatAppearance.BorderSize=0;b.BackColor=Color.FromArgb(228,239,246);
                row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,25));row.Controls.Add(b,i,0);
            }
            back.Click+=delegate{play=false;MoveBy(-1);};
            next.Click+=delegate{play=false;MoveBy(1);};
            pause.Click+=delegate{
                if(media.Count>0 && media[index].Animated){
                    if(still==null){
                        still=new Bitmap(media[index].Image);picture.Image=still;
                    }else{picture.Image=media[index].Image;ClearStill();}
                }else play=!play;
                SyncTimer();
            };
            expand.Click+=delegate{Large();};
            timer.Tick+=delegate{MoveBy(1);};
            VisibleChanged+=delegate{Reflow();SyncTimer();};
            SizeChanged+=delegate{Reflow();};
            title.TextChanged+=delegate{Reflow();};
            summary.TextChanged+=delegate{Reflow();};
        }
        bool layoutBusy;
        int BlockHeight(Label label,int width){
            var bounds=new Size(Math.Max(25,width),int.MaxValue);
            return TextRenderer.MeasureText(label.Text,label.Font,bounds,TextFormatFlags.WordBreak|TextFormatFlags.NoPrefix|TextFormatFlags.TextBoxControl).Height;
        }
        void Reflow(){
            if(layoutBusy||IsDisposed||Disposing||!IsHandleCreated||Width<80||Height<120)return;
            layoutBusy=true;
            stack.SuspendLayout();
            try {
                int line=TextRenderer.MeasureText("实例",Font).Height;
                int pad=Math.Max(8,line*2/3);
                int width=ClientSize.Width-pad*2-12;
                stack.Padding=new Padding(pad);
                stack.RowStyles[0].Height=Math.Max(line*2,BlockHeight(title,width)+pad);
                stack.RowStyles[1].Height=Math.Max(line*2,BlockHeight(summary,width)+pad);
                stack.RowStyles[2].Height=line*2;
                stack.RowStyles[4].Height=line*2+6;
                stack.RowStyles[5].Height=line*2;
                stack.RowStyles[3].SizeType=SizeType.Percent;
                var normal=width>line*13;
                back.Text=normal?"上一张":"上张";next.Text=normal?"下一张":"下张";
                note.Visible=ClientSize.Height>18*line;
                if(!note.Visible)stack.RowStyles[5].Height=0;
                if(ClientSize.Height<16*line)stack.RowStyles[1].Height=0;
            }finally{stack.ResumeLayout();layoutBusy=false;}
        }
        void ClearStill(){if(still!=null){still.Dispose();still=null;}}
        void SyncTimer(){
            if(IsDisposed||Disposing)return;
            timer.Stop();
            bool multi=media.Count>1;
            bool fixedClip=media.Count>0 && media[index].Animated;
            back.Enabled=next.Enabled=multi;expand.Enabled=media.Count>0;
            pause.Enabled=multi||fixedClip;
            pause.Text=fixedClip?(still==null?"暂停":"继续"):(play&&multi?"暂停":"轮播");
            if(Visible && play && multi && !fixedClip)timer.Start();
        }
        void MoveBy(int d){
            if(media.Count==0)return;
            index=(index+d+media.Count)%media.Count;
            if(d==1&&play&&media[0].Animated&&index==0&&media.Count>1)index=1;
            var x=media[index];picture.Image=x.Image;ClearStill();picture.Invalidate();
            picture.Cursor=Cursors.Hand;
            count.Text=(x.Animated?"操作实录":(media.Count==1?"结果截图":"批注截图"))+"    "+(index+1)+" / "+media.Count;
            note.Text="点击画面可放大，按 Esc 返回。";
            SyncTimer();
        }
        void Large(){
            if(media.Count==0)return;
            timer.Stop();
            using(var win=new Form{StartPosition=FormStartPosition.CenterParent,Text=title.Text,WindowState=FormWindowState.Maximized,KeyPreview=true,BackColor=Color.FromArgb(27,39,54)})
            using(var copy=new MemoryStream(media[index].Stream.ToArray(),false))
            using(var image=Image.FromStream(copy)){
                var view=new PictureBox{Dock=DockStyle.Fill,SizeMode=PictureBoxSizeMode.Zoom,Image=image,Cursor=Cursors.Hand};
                win.Controls.Add(view);
                win.KeyDown+=delegate(object s,KeyEventArgs e){if(e.KeyCode==Keys.Escape)win.Close();};
                view.Click+=delegate {win.Close();};win.ShowDialog(this);view.Image=null;
            }
            SyncTimer();
        }
        internal void Display(string header,string result,string detail,List<Asset> items){
            ResetView();title.Text=header;summary.Text=result;
            media=items;index=0;play=true;
            picture.Controls.Clear();
            if(media.Count>0) MoveBy(0);
            else{
                picture.Cursor=Cursors.Default;count.Text="实测记录";
                picture.Controls.Add(new Label{Dock=DockStyle.Fill,Text=detail,TextAlign=ContentAlignment.MiddleLeft,Padding=new Padding(14),Font=Font});
                note.Text="该用例没有录屏。";SyncTimer();
            }
        }
        internal void ResetView(){
            timer.Stop();picture.Image=null;ClearStill();
            foreach(var m in media)m.Dispose();media.Clear();
            while(picture.Controls.Count>0)picture.Controls[0].Dispose();
            title.Text=summary.Text=count.Text=note.Text="";
        }
        protected override void Dispose(bool disposing){
            if(disposing&&!IsDisposed){ResetView(); timer.Dispose();}
            base.Dispose(disposing);
        }
    }
    [ComVisible(true),Guid("9f13cd0d-459e-4686-942d-e3941bd612b7"),ProgId("CaseLens.Preview"),ClassInterface(ClassInterfaceType.None)]
    public sealed class Preview : IDTExtensibility2, Office.ICustomTaskPaneConsumer {

        X.Application app;
        Office.ICTPFactory factory;
        Office.CustomTaskPane pane;
        EvidencePane view;
        int hwnd;
        bool busy;
        string last;
        bool marked;
        // Closing the pane opts out for this Excel window. Moving to another case is not a request to reopen it.
        readonly PanePreference preference = new PanePreference();
        static string Text(object obj){return Convert.ToString(obj,CultureInfo.InvariantCulture)??"";}
        public void OnConnection(object application,ext_ConnectMode mode,object addInInst,ref Array custom) {
            app=(X.Application)application;
            app.WindowActivate+=OnWindow;
            app.WorkbookBeforeClose+=OnClose;
            app.SheetActivate+=OnSheet;
            app.SheetChange+=OnEdited;
            app.SheetSelectionChange+=OnSelection;
            app.SheetBeforeDoubleClick+=OnDoubleClick;
            app.WorkbookOpen+=OnOpen;
            Update(null,null);
        }
        public void CTPFactoryAvailable(Office.ICTPFactory f){factory=f;Update(null,null);}
        public void OnStartupComplete(ref Array custom){Update(null,null);}
        public void OnAddInsUpdate(ref Array custom){}
        public void OnBeginShutdown(ref Array custom){Detach();}
        public void OnDisconnection(ext_DisconnectMode mode,ref Array custom){Detach();}
        void OnWindow(X.Workbook book,X.Window window){last=null;marked=false;Update(null,null);}
        void OnOpen(X.Workbook book){last=null;marked=false;Update(null,null);}
        void OnSheet(object sheet){last=null;marked=false;Update(sheet as X.Worksheet,null);}
        void OnSelection(object sheet,X.Range target){
            if(!marked||busy||preference.Suppressed(hwnd))return;
            if(pane!=null && last!=null && !pane.Visible){
                preference.Visibility(hwnd,app.ActiveWindow.Hwnd,false,busy);
                return;
            }
            Update(sheet as X.Worksheet,target);
        }
        void OnPaneVisibility(Office.CustomTaskPane changed){
            if(busy||hwnd==0||changed!=pane)return;
            try{
                if(!changed.Visible && app.ActiveWindow!=null && app.ActiveWindow.Hwnd==hwnd){
                    preference.Visibility(hwnd,app.ActiveWindow.Hwnd,changed.Visible,busy);
                    last=null;
                    if(view!=null && !view.IsDisposed)view.ResetView();
                }
            }catch(COMException){ /* Excel may already be closing the window. */ }
        }
        void OnDoubleClick(object sheet,X.Range target,ref bool cancel){
            if(busy||cancel||!marked||target==null||target.Column!=2||target.Row<6)return;
            try{
                var ws=sheet as X.Worksheet;
                if(ws==null||Text(ws.Range["B5"].Value2)!="编号"||Text(ws.Range["C5"].Value2)!="测试场景"
                    ||Text(ws.Range["D5"].Value2)!="结论"||Text(target.Value2)==""||Text(ws.Range["C"+target.Row].Value2)=="")return;
                var window=app.ActiveWindow;
                if(window==null)return;
                if(pane!=null && pane.Visible){
                    pane.Visible=false;
                    preference.Visibility(window.Hwnd,window.Hwnd,false,false);
                    cancel=true;
                    return;
                }
                preference.Reopen(window.Hwnd);
                last=null;
                Update(ws,target);
                cancel=pane!=null&&pane.Visible;
            }catch(COMException){ /* Leave the normal Excel action available if the window changed. */ }
        }
        void OnEdited(object sheet,X.Range target){
            if(!marked||busy||pane==null||!pane.Visible)return;
            // Re-evaluate only an edit to the active case or a sort of the displayed table.
            if(target.Column>9)return;
            last=null;Update(app.ActiveSheet as X.Worksheet,null);
        }
        void OnClose(X.Workbook book,ref bool cancel){
            try {
                for(int i=1;i<=book.Windows.Count;i++){
                    int handle=book.Windows[i].Hwnd;
                    preference.Reopen(handle);
                    if(handle==hwnd)ReleasePane();
                }
            }catch(COMException){ReleasePane();}
        }
        void ReleasePane(){
            var old=pane;pane=null;hwnd=0;last=null;
            if(view!=null && !view.IsDisposed)view.ResetView();
            view=null;
            if(old!=null){
                try{old.VisibleStateChange-=OnPaneVisibility;}catch(COMException){}
                try{old.Delete();}catch(COMException){}
            }
        }
        void Detach(){
            if(app!=null){
                try{
                    app.WindowActivate-=OnWindow;
                    app.WorkbookBeforeClose-=OnClose;
                    app.SheetActivate-=OnSheet;
                    app.SheetChange-=OnEdited;
                    app.SheetSelectionChange-=OnSelection;
                    app.SheetBeforeDoubleClick-=OnDoubleClick;
                    app.WorkbookOpen-=OnOpen;
                }catch(COMException){}
            }
            ReleasePane();preference.Clear();factory=null;app=null;
            // Excel can retain the process while the CLR holds RCWs for read-only ranges.
            // Clear subscriptions and allow our short-lived COM proxies to be finalized on disconnect.
            GC.Collect();GC.WaitForPendingFinalizers();GC.Collect();
        }
        static List<Asset> ReadAssets(X.Worksheet lib,string id){
            var result=new List<Asset>();
            try{
                int count=Convert.ToInt32(lib.Range["B2"].Value2);
                if(count==0)return result;
                if(count<0 || count>lib.Rows.Count-3)throw new InvalidDataException();
                object[,] ids=(object[,])lib.Range["A4:B"+(count+3)].Value2;
                int first=-1,last=-1;
                for(int n=1;n<=count;n++)if(Text(ids[n,1])==id){if(first<0)first=n;last=n;}
                if(first<0)return result;
                // Read only the selected case's chunks. No disk access, macros, links or web requests.
                var data=(object[,])lib.Range["A"+(first+3)+":G"+(last+3)].Value2;
                for(int i=1;i<=data.GetLength(0);){
                    string type=Text(data[i,2]), digest=Text(data[i,6]);
                    int order=result.Count+1, parts=Convert.ToInt32(data[i,5]);
                    if((type!="GIF" && type!="PNG")||parts<=0||parts>data.GetLength(0)-i+1)throw new InvalidDataException();
                    var sb=new System.Text.StringBuilder();
                    for(int k=1;k<=parts;k++,i++){
                        string value=Text(data[i,7]);
                        if(Text(data[i,1])!=id||Text(data[i,2])!=type||Convert.ToInt32(data[i,3])!=order||
                           Convert.ToInt32(data[i,4])!=k||Convert.ToInt32(data[i,5])!=parts||Text(data[i,6])!=digest||!value.StartsWith("~"))throw new InvalidDataException();
                        sb.Append(value,1,value.Length-1);
                    }
                    byte[] raw=Convert.FromBase64String(sb.ToString());
                    using(var sha=SHA256.Create()) {
                        if(BitConverter.ToString(sha.ComputeHash(raw)).Replace("-","").ToLowerInvariant()!=digest)throw new InvalidDataException();
                    }
                    result.Add(new Asset(raw,type=="GIF"));
                }
                return result;
            }catch{foreach(var item in result)item.Dispose();throw;}
        }
        void Update(X.Worksheet sheet,X.Range target){
            if(busy || factory==null || app==null)return;
            busy=true;
            try{
                var win=app.ActiveWindow;var wb=app.ActiveWorkbook;
                if(win==null||wb==null){ReleasePane();return;}
                if(hwnd!=0&&hwnd!=win.Hwnd)ReleasePane();
                sheet=sheet??app.ActiveSheet as X.Worksheet;
                if(sheet==null){ReleasePane();return;}
                if(!marked){
                    X.Worksheet mark=null;
                    try{mark=wb.Worksheets["演示资源"] as X.Worksheet;}catch(COMException){ReleasePane();return;}
                    if(mark==null||Text(mark.Range["A2"].Value2)!="CasePreview/1"){ReleasePane();return;}
                    marked=true;
                }
                var titles=(object[,])sheet.Range["B5:D5"].Value2;
                if(Text(titles[1,1])!="编号"||Text(titles[1,2])!="测试场景"||Text(titles[1,3])!="结论"){ReleasePane();return;}
                if(preference.Suppressed(win.Hwnd)){
                    hwnd=win.Hwnd;
                    return;
                }
                var cell=target??app.ActiveCell;if(cell==null)return;
                int r=cell.Row;
                if(r<6){if(pane!=null)return;r=6;}
                var row=(object[,])sheet.Range["B"+r+":I"+r].Value2;
                var id=Text(row[1,1]);var title=Text(row[1,2]);
                if(id==""||title==""){if(view!=null&&!view.IsDisposed)view.ResetView();last=null;if(pane!=null)pane.Visible=false;return;}
                if(id==last&&pane!=null&&pane.Visible)return;
                var lib=(X.Worksheet)wb.Worksheets["演示资源"];
                if(Text(lib.Range["A2"].Value2)!="CasePreview/1"){ReleasePane();return;}
                if(pane==null){
                    pane=factory.CreateCTP("CaseLens.EvidencePane","用例预览",win);
                    pane.VisibleStateChange+=OnPaneVisibility;
                    hwnd=win.Hwnd;
                    view=(EvidencePane)pane.ContentControl;
                    pane.DockPosition=Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                    using(var display=Graphics.FromHwnd(new IntPtr(win.Hwnd))){
                        var dpi=display.DpiX;
                        int px=(int)Math.Round(win.Width*dpi/72.0);
                        pane.Width=(int)Math.Min(dpi*5.9,Math.Max(dpi*2.9,px*0.33));
                    }
                }
                string header=id+"    "+title;
                var result=Text(row[1,3])+"　"+Text(row[1,7]);
                try{view.Display(header,result,Text(row[1,8]),ReadAssets(lib,id));}
                catch(Exception){view.Display(header,result,"此用例的演示材料无法读取，请核对原始归档。",new List<Asset>());}
                if(!pane.Visible)pane.Visible=true;last=id;

            }catch(Exception ex){
                System.Diagnostics.Debug.WriteLine(ex.GetType().Name);
                ReleasePane();
            }finally{busy=false;}
        }
    }
}
