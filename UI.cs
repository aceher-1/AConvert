using System;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Win32;
using System.Runtime.InteropServices;

namespace AConvert {
 class Owner:IWin32Window {
    public IntPtr Handle{get;private set;}
    public Owner(int hwnd){Handle=new IntPtr(hwnd);}
 }
 class Bubble:Form {
    protected override void WndProc(ref Message m){
        // Let clicks reach the conversion without taking focus from Word.
        if(m.Msg==0x21){m.Result=new IntPtr(3);return;}
        base.WndProc(ref m);
    }
    protected override bool ShowWithoutActivation{get{return true;}}
    protected override CreateParams CreateParams{get{var p=base.CreateParams;p.ExStyle|=0x08000080;return p;}}
    [DllImport("dwmapi.dll")]static extern int DwmSetWindowAttribute(IntPtr h,int attr,ref int value,int size);
    public event Action Browsed;
    Label Choice(string text,int left,int width,Action click){
        var b=new Label{Text=text,AccessibleName=text,AccessibleRole=AccessibleRole.PushButton,
            AutoSize=false,UseMnemonic=false,Left=left,Top=3,Height=Font.Height+14,
            Width=width,Cursor=Cursors.Hand,TextAlign=ContentAlignment.MiddleCenter};
        b.MouseEnter+=(s,e)=>b.BackColor=BackColor.GetBrightness()<0.5?
            Color.FromArgb(48,78,98):Color.FromArgb(220,235,252);
        b.MouseLeave+=(s,e)=>b.BackColor=BackColor;
        b.Click+=(s,e)=>{try{click();}catch(Exception err){MessageBox.Show(err.Message,"AConvert");}};
        Controls.Add(b);
        return b;
    }
    public Bubble(string[] values,Action<int> accept){
        Text="AConvert suggestions";ShowInTaskbar=false;FormBorderStyle=FormBorderStyle.None;StartPosition=FormStartPosition.Manual;
        Font=new Font("Segoe UI",10);
        bool dark=(int)Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize","AppsUseLightTheme",1)==0;
        BackColor=dark?Color.FromArgb(48,48,48):Color.FromArgb(247,249,252);
        ForeColor=dark?Color.White:Color.FromArgb(22,52,78);
        // Keep the arrows stationary as results change width.
        int width=0;
        foreach(string value in values)width=Math.Max(width,TextRenderer.MeasureText(value,Font).Width+22);
        int count=Math.Min(3,values.Length);
        while(count>1 && width*count>560)count--;
        var cells=new Label[count];
        int first=0;
        Action<int> scroll=step=>{
            first=(first+step+values.Length)%values.Length;
            for(int i=0;i<count;i++){
                string value=values[(first+i)%values.Length];
                cells[i].Text=value;
                cells[i].AccessibleName=value;
            }
            if(step!=0 && Browsed!=null)Browsed();
        };
        int x=4,arrow=Font.Height+12;
        if(values.Length>count){
            Choice("‹",x,arrow,()=>scroll(-1)).AccessibleName="Previous unit";
            x+=arrow;
        }
        for(int i=0;i<count;i++){
            int index=i;
            cells[i]=Choice("",x,width,()=>accept((first+index)%values.Length));
            x+=width;
        }
        if(values.Length>count){
            Choice("›",x,arrow,()=>scroll(1)).AccessibleName="Next unit";
            x+=arrow;
        }
        scroll(0);
        Size=new Size(x+4,Font.Height+20);
    }
    public void AnchorTo(Microsoft.Office.Interop.Word.Window window,Microsoft.Office.Interop.Word.Range caret){
        int x,y,width,height;
        window.GetPoint(out x,out y,out width,out height,caret);
        var area=Screen.FromPoint(new Point(x,y)).WorkingArea;
        Location=new Point(Math.Max(area.Left,Math.Min(area.Right-Width,x-20)),y+height+Height+6>area.Bottom?y-Height-4:y+height+4);
    }
    public void Place(Microsoft.Office.Interop.Word.Window window,Microsoft.Office.Interop.Word.Range caret,int hwnd){
        AnchorTo(window,caret);
        Show(new Owner(hwnd));

        int rounded=2;DwmSetWindowAttribute(Handle,33,ref rounded,4);
    }
 }
 class Preferences {
    const string Path=@"HKEY_CURRENT_USER\Software\AConvert";
    public int Digits=4,Delay=350;
    public bool Enabled=true;
    public string Custom="";
    public static Preferences Load(){
        using(Registry.CurrentUser.CreateSubKey(@"Software\AConvert")){} var p=new Preferences();
        p.Digits=(int)Registry.GetValue(Path,"Digits",4);
        p.Delay=(int)Registry.GetValue(Path,"Delay",350);
        p.Enabled=(int)Registry.GetValue(Path,"Enabled",1)==1;
        p.Custom=(string)Registry.GetValue(Path,"Custom","");
        return p;
    }
    public string Target(Unit from){return (string)Registry.GetValue(Path,from.Name,from.Target);}
    public void Remember(Unit from,Unit to){Registry.SetValue(Path,from.Name,to.Name);}
    public void Edit(){
        using(var f=new Form{Text="AConvert",Font=new Font("Segoe UI",10),StartPosition=FormStartPosition.CenterScreen,ClientSize=new Size(425,365),FormBorderStyle=FormBorderStyle.FixedDialog,MaximizeBox=false,MinimizeBox=false}){
            var on=new CheckBox{Text="Suggest conversions as I type",Checked=Enabled,AutoSize=true,Left=20,Top=18};
            var digits=new NumericUpDown{Minimum=0,Maximum=12,Value=Digits,Left=280,Top=58,Width=118};
            var delay=new NumericUpDown{Minimum=50,Maximum=3000,Increment=50,Value=Delay,Left=280,Top=98,Width=118};
            var custom=new TextBox{Text=Custom,Multiline=true,ScrollBars=ScrollBars.Vertical,Left=20,Top=198,Width=378,Height=95};
            var save=new Button{Text="Save",Top=310,Left=300,Width=98,Height=34};
            var cancel=new Button{Text="Cancel",Top=310,Left=190,Width=98,Height=34,DialogResult=DialogResult.Cancel};
            f.CancelButton=cancel;
            f.Controls.AddRange(new Control[]{on,digits,delay,custom,save,cancel,
                new Label{Text="Maximum decimal places",Left=20,Top=60,AutoSize=true},
                new Label{Text="Suggestion delay (ms)",Left=20,Top=100,AutoSize=true},
                new Label{Text="Custom units, one per line\r\nExample: smoot 1.7018 m",Left=20,Top=145,AutoSize=true}});
            save.Click+=(s,e)=>{
                try{new Engine(custom.Text);}
                catch(Exception){MessageBox.Show("Use a new symbol, positive multiplier and known unit separated by single spaces.","Check custom units");return;}
                Registry.SetValue(Path,"Digits",Digits=(int)digits.Value);
                Registry.SetValue(Path,"Delay",Delay=(int)delay.Value);
                Enabled=on.Checked;Registry.SetValue(Path,"Enabled",Enabled?1:0);
                Registry.SetValue(Path,"Custom",Custom=custom.Text);
                f.Close();
            };
            f.Scale(new SizeF(f.DeviceDpi/96f,f.DeviceDpi/96f));
            f.ShowDialog();
        }
    }
 }
}
