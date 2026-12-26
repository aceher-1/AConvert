using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace AConvert {
 // HWND_MESSAGE receives shell callbacks without creating a desktop window.
 sealed class Tray : NativeWindow, IDisposable {
    const int Callback=0x8001;
    [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
    struct IconData {
        public int Size;
        public IntPtr Window;
        public int Id,Flags,Message;
        public IntPtr Icon;
        [MarshalAs(UnmanagedType.ByValTStr,SizeConst=128)] public string Tip;
        public int State,Mask;
        [MarshalAs(UnmanagedType.ByValTStr,SizeConst=256)] public string Info;
        public int Timeout;
        [MarshalAs(UnmanagedType.ByValTStr,SizeConst=64)] public string Title;
        public int InfoFlags;
        public Guid Guid;
        public IntPtr Balloon;
    }
    [DllImport("shell32.dll",CharSet=CharSet.Unicode)]
    static extern bool Shell_NotifyIcon(int operation,ref IconData data);
    [DllImport("user32.dll")]static extern bool SetForegroundWindow(IntPtr hwnd);
    readonly ContextMenuStrip menu;
    readonly Action settings;
    readonly Timer refresh=new Timer{Interval=15000};
    IconData data;
    public Tray(ContextMenuStrip menu,Action settings){
        this.menu=menu;
        this.settings=settings;
        CreateHandle(new CreateParams{Caption="AConvert notifications",Parent=new IntPtr(-3)});
        data=new IconData{Size=Marshal.SizeOf(typeof(IconData)),Window=Handle,Id=1,Flags=7,
            Message=Callback,Icon=SystemIcons.Application.Handle,Tip="AConvert · waiting for Word"};
        Shell_NotifyIcon(0,ref data);
        // Message-only windows do not receive Explorer's TaskbarCreated broadcast.
        refresh.Tick+=(s,e)=>Update();
        refresh.Start();
    }
    public string Text{set{data.Tip=value;Update();}}
    void Update(){if(!Shell_NotifyIcon(1,ref data))Shell_NotifyIcon(0,ref data);}
    protected override void WndProc(ref Message m){
        if(m.Msg==Callback){
            switch(m.LParam.ToInt32()){
                case 0x203:settings();break; // double click
                case 0x205: // right button up
                    SetForegroundWindow(Handle);
                    menu.Show(Cursor.Position);
                    break;
            }
            return;
        }
        base.WndProc(ref m);
    }
    public void Dispose(){
        refresh.Dispose();
        Shell_NotifyIcon(2,ref data);
        menu.Dispose();
        DestroyHandle();
    }
 }
}
