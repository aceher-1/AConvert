using System;
using System.Linq;
using System.IO;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Extensibility;
using Word=Microsoft.Office.Interop.Word;
using Office=Microsoft.Office.Core;

[assembly:ComVisible(false)]
[assembly:System.Reflection.AssemblyVersion("1.0.0.0")]
namespace AConvert {
 [ComVisible(true),Guid("11E0F36D-A8A3-4253-976D-DB3586CF939C"),ProgId("AConvert.Word"),ClassInterface(ClassInterfaceType.AutoDispatch)]
 public partial class AddIn:IDTExtensibility2,Office.IRibbonExtensibility {
    Word.Application app;
    Timer timer=new Timer{Interval=120};
    Preferences prefs;
    Engine engine;
    Bubble bubble;
    int last=-1,window;
    string previous="";
    DateTime changed,shown;
    bool pending;
    [DllImport("user32.dll")]static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")]static extern short GetAsyncKeyState(int key);
    public void OnConnection(object application,ext_ConnectMode mode,object instance,ref Array custom){
        app=(Word.Application)application;
        prefs=Preferences.Load();
        engine=new Engine(prefs.Custom);
        timer.Tick+=Tick;
        timer.Start();
    }
    public void OnDisconnection(ext_DisconnectMode mode,ref Array custom){timer.Dispose();Hide();app=null;}
    public void OnAddInsUpdate(ref Array custom){}
    public void OnStartupComplete(ref Array custom){}
    public void OnBeginShutdown(ref Array custom){timer.Stop();Hide();}
    public string GetCustomUI(string id){
        return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>
        <ribbon><tabs><tab idMso='TabHome'><group id='acGroup' label='Units'>
        <button id='acSettings' label='AConvert' imageMso='Calculator' size='large' onAction='Settings'/>
        </group></tab></tabs></ribbon>
        <contextMenus><contextMenu idMso='ContextMenuText'><dynamicMenu id='acMenu' label='AConvert' getContent='Menu'/></contextMenu></contextMenus></customUI>";
    }
    void Hide(){if(bubble!=null){bubble.Close();bubble.Dispose();bubble=null;}}
    class Hit {
        public Word.Range Range;
        public string Original,Prefix,Suffix;
        public Measure M;
        public Unit Existing;
        public string Text(Unit u,int digits,bool replace){
            string s=M.Format(u,digits);
            return replace?s:Prefix+s+Suffix;
        }
    }
    Hit Find(bool selection){
        var r=app.Selection.Range;
        if(r.Start!=r.End && !selection)return null;
        bool selected=r.Start!=r.End;
        int caret=r.End;
        if(!selected)r.MoveStart(Word.WdUnits.wdCharacter,-120);
        string raw=r.Text??"";
        string text=raw.TrimEnd(' ','\t','\r','\a');
        string body=Regex.Replace(text,@"\s*[\(\[]\s*[\)\]]?$","");
        var m=engine.Scan(body).LastOrDefault();
        if(m!=null && m.Start>0 && Regex.IsMatch(body.Substring(0,m.Start),@"\d[,.]\s*$"))return null;
        if(m==null||m.Start+m.Source.Length!=body.Length||selected&&body.Substring(0,m.Start).Trim()!="")return null;
        if(!selection && Regex.IsMatch(m.Source,@"\d\s+in$")&&text==body&&raw.EndsWith(" "))return null;
        var tail=r.Duplicate;
        tail.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
        tail.MoveEnd(Word.WdUnits.wdCharacter,80);
        string after=tail.Text??"";
        string bracket=text.Substring(body.Length).Trim();
        bool square=bracket.StartsWith("[");
        string close=square?"]":")";
        int extra=0;
        Unit existing=null;
        if(bracket.Length==1 && after.StartsWith(close))extra=1;
        else if(bracket.Length==1 && after.Length>0 && !char.IsWhiteSpace(after[0]))return null;
        if(bracket.Length==0){
            var pair=Engine.Pair(after);
            if(Engine.Unfinished(after,pair))return null;
            if(pair.Success){
                square=pair.Groups[1].Value=="[";
                close=square?"]":")";
                string inside=pair.Groups[2].Value.Trim();
                if(inside!=""){
                    var check=engine.Scan(inside).FirstOrDefault();
                    if(check==null||check.Source!=inside||check.From.Group!=m.From.Group)return null;
                    existing=check.From;
                    if(!selection&&inside==m.Format(existing,prefs.Digits))return null;
                }
                extra=pair.Length;
            }
        }
        string original=text.Substring(m.Start)+(extra>0?raw.Substring(text.Length)+after.Substring(0,extra):"");
        r.SetRange(caret-raw.Length+m.Start,caret-raw.Length+text.Length+(extra>0?raw.Length-text.Length+extra:0));
        if(r.Text!=original||r.Fields.Count>0||r.OMaths.Count>0)return null;
        return new Hit{M=m,Range=r,Original=original,Prefix=m.Source+(square?" [":" ("),Suffix=close,Existing=existing};
    }
    IEnumerable<Unit> Options(Hit hit){
        string target=prefs.Target(hit.M.From);
        return engine.Choices(hit.M).OrderByDescending(u=>u==hit.Existing).ThenByDescending(u=>u.Name==target).ThenByDescending(u=>u.Name==hit.M.From.Target);
    }
    void Tick(object sender,EventArgs args){
        try {
            if(!prefs.Enabled||app==null)return;
            if(GetForegroundWindow().ToInt64()!=window || app.Documents.Count==0){
                timer.Interval=550;
                Hide();last=-1;
                if(app.Documents.Count>0)window=app.ActiveWindow.Hwnd;
                return;
            }
            timer.Interval=120;
            var r=app.Selection.Range;
            int pos=r.Start;
            if(r.End!=pos){Hide();last=-1;return;}
            if(pos==last && !pending && bubble==null)return;
            r.MoveStart(Word.WdUnits.wdCharacter,-12);
            string key=r.Text??"";
            if(pos!=last||key!=previous){
                Hide();pending=last>=0&&pos>last;
                last=pos;previous=key;changed=DateTime.UtcNow;
            }
            if(bubble!=null){
                bubble.AnchorTo(app.ActiveWindow,app.Selection.Range);
                if(bubble.Bounds.Contains(Cursor.Position))shown=DateTime.UtcNow;
                if((DateTime.UtcNow-shown).TotalSeconds>3||GetAsyncKeyState(27)<0)Hide();
                return;
            }
            if(!pending||(DateTime.UtcNow-changed).TotalMilliseconds<(Regex.IsMatch(key,@"[([]$")?0:prefs.Delay))return;
            pending=false;
            Hit h=Find(false);
            if(h==null)return;
            var options=Options(h).ToList();
            bubble=new Bubble(options.Select(u=>h.M.Format(u,prefs.Digits)).ToArray(),i=>{
                if(app.Selection.Start==pos&&app.Selection.End==pos&&h.Range.Document==app.ActiveDocument)Apply(h,options[i],false);
                Hide();
            });
            bubble.Browsed+=()=>shown=DateTime.UtcNow;
            shown=DateTime.UtcNow;
            bubble.Place(app.ActiveWindow,app.Selection.Range,window);
        }catch(Exception){Hide();pending=false;}
    }
    void Apply(Hit h,Unit u,bool replace){
        if(h==null||h.Range.Text!=h.Original||app.ActiveDocument.ReadOnly)return;
        string result=h.Text(u,prefs.Digits,replace);
        var r=h.Range;
        if(!replace){
            r.Start+=h.M.Source.Length;
            result=result.Substring(h.M.Source.Length);
        }
        r.Text=result;
        r.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
        r.Select();
        last=r.Start;pending=false;
        prefs.Remember(h.M.From,u);
    }
    Hit menuHit;
    public string Menu(Office.IRibbonControl control){
        string xml="<menu xmlns='http://schemas.microsoft.com/office/2009/07/customui'>";
        try{
            menuHit=Find(true);
            if(menuHit!=null){
                int i=0;
                foreach(var u in Options(menuHit)){
                    string label=System.Security.SecurityElement.Escape(menuHit.M.Format(u,prefs.Digits));
                    xml+="<menu id='u"+i+"' label='"+label+"'><button id='a"+i+"' label='Append' onAction='Convert'/><button id='r"+i+"' label='Replace' onAction='Convert'/></menu>";
                    i++;
                }
            }
        }catch(Exception){menuHit=null;}
        if(menuHit==null)xml+="<button id='hint' label='Select a measurement' enabled='false'/>";
        return xml+"</menu>";
    }
    public void Convert(Office.IRibbonControl c){
        try{Apply(menuHit,Options(menuHit).ElementAt(int.Parse(c.Id.Substring(1))),c.Id.StartsWith("r"));}
        catch(Exception e){MessageBox.Show(e.Message,"AConvert");}
    }

    public void Settings(Office.IRibbonControl control){
        timer.Stop();Hide();
        try{prefs.Edit();engine=new Engine(prefs.Custom);last=-1;}
        finally{timer.Start();}
    }
 }
}
