using System;
using System.Linq;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Word=Microsoft.Office.Interop.Word;

namespace AConvert {
 public partial class AddIn {
    NotifyIcon tray;
    Timer connect=new Timer{Interval=1200};
    [STAThread]static void Main(){
        bool first;
        using(var mutex=new System.Threading.Mutex(true,@"Local\AConvert.Word",out first)){
            if(!first)return;
            Application.EnableVisualStyles();
            var host=new AddIn();
            host.Run();
            GC.KeepAlive(host);
        }
    }
    void Run(){
        prefs=Preferences.Load();engine=new Engine(prefs.Custom);
        var menu=new ContextMenuStrip();
        menu.Items.Add("Review conversions",null,(s,e)=>Review());
        menu.Items.Add("AConvert settings",null,(s,e)=>Settings(null));
        menu.Items.Add("Exit",null,(s,e)=>Application.Exit());
        tray=new NotifyIcon{Icon=System.Drawing.SystemIcons.Application,Text="AConvert · waiting for Word",ContextMenuStrip=menu,Visible=true};
        tray.DoubleClick+=(s,e)=>Settings(null);
        timer.Tick+=Tick;
        connect.Tick+=(s,e)=>{
            try {
                if(app!=null){int n=app.Documents.Count;return;}
                app=(Word.Application)Marshal.GetActiveObject("Word.Application");
                app.WindowBeforeRightClick+=RightClick;
                tray.Text="AConvert · connected to Word";
                last=-1;window=0;timer.Start();
            }catch(COMException ex){
                if(ex.ErrorCode==unchecked((int)0x80010001)||ex.ErrorCode==unchecked((int)0x8001010A))return;
                timer.Stop();Hide();app=null;tray.Text="AConvert · waiting for Word";
            }
        };
        connect.Start();
        Application.Run();
        tray.Dispose();timer.Dispose();connect.Dispose();
    }
    void RightClick(Word.Selection sel,ref bool cancel){
        try{
            if(sel.Start==sel.End||(Control.ModifierKeys&Keys.Shift)!=0)return;
            var h=Find(true);
            if(h==null)return;
            Hide();
            var menu=new ContextMenuStrip();
            foreach(var option in Options(h)){
                var u=option;
                var item=new ToolStripMenuItem(h.M.Format(u,prefs.Digits));
                item.DropDownItems.Add("Append",null,(s,e)=>SafeApply(h,u,false));
                item.DropDownItems.Add("Replace",null,(s,e)=>SafeApply(h,u,true));
                menu.Items.Add(item);
            }
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Copy",null,(s,e)=>Clipboard.SetText(h.M.Source));
            menu.Items.Add("Shift + right-click for Word menu").Enabled=false;
            menu.Closed+=(s,e)=>menu.Dispose();
            menu.Show(Cursor.Position);
            cancel=true;
        }catch(Exception){cancel=false;}
    }
    void SafeApply(Hit h,Unit u,bool replace){
        try{Apply(h,u,replace);}catch(Exception err){MessageBox.Show(err.Message,"AConvert");}
    }
 }
}
