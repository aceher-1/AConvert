using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Drawing;
using Word=Microsoft.Office.Interop.Word;

namespace AConvert {
 public partial class AddIn {
    class Edit {
        public int Start;
        public string Before,After;
        public override string ToString(){return Before+"   →   "+After;}
    }
    void Review(){
        timer.Stop();Hide();
        try {
            if(app==null||app.Documents.Count==0){MessageBox.Show("Open a Word document first.","AConvert");return;}
            var doc=app.ActiveDocument;
            Word.Range scope=app.Selection.Range;
            bool selected=scope.Start!=scope.End;
            if(!selected)scope=doc.Content;
            string text=scope.Text??"";
            int start=scope.Start;
            var following=scope.Duplicate;
            following.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            following.MoveEnd(Word.WdUnits.wdCharacter,90);
            string context=text+(following.Text??"");
            using(var f=new Form{Text=selected?"Review selection":"Review document body",ClientSize=new Size(620,440),Font=new Font("Segoe UI",10),StartPosition=FormStartPosition.CenterScreen}){
                var mode=new ComboBox{Left=18,Top=18,Width=390,DropDownStyle=ComboBoxStyle.DropDownList};
                mode.Items.AddRange(new[]{"Check existing conversions and precision","Append preferred conversions","Replace with preferred units","Standardize unit symbols and spacing"});
                var list=new CheckedListBox{Left=18,Top=62,Width=580,Height=300,CheckOnClick=true,HorizontalScrollbar=true};
                var all=new Button{Left=430,Top=15,Width=168,Height=35,Text="Select all"};
                var apply=new Button{Left=430,Top=382,Width=168,Height=36,Text="Apply checked"};
                var summary=new Label{Left=18,Top=390,Width=410,Height=35};
                f.Controls.AddRange(new Control[]{mode,list,all,apply,summary});
                mode.SelectedIndexChanged+=(s,e)=>{
                    list.Items.Clear();
                    int skip=0;
                    foreach(var m in engine.Scan(text)){
                        if(m.Start<skip)continue;
                        string before=m.Source,after="";
                        int end=m.Start+before.Length;
                        string tail=context.Substring(end,Math.Min(90,context.Length-end));
                        var pair=Engine.Pair(tail);
                        if(Engine.Unfinished(tail,pair)||end+pair.Length>text.Length)continue;
                        if(pair.Success){
                            skip=end+pair.Length;
                            if(mode.SelectedIndex!=0)continue;
                            string inside=pair.Groups[2].Value.Trim();
                            var inner=engine.Scan(inside).FirstOrDefault();
                            if(inner==null||inner.Source!=inside||inner.From.Group!=m.From.Group)continue;
                            after=before+" "+pair.Groups[1].Value+m.Format(inner.From,prefs.Digits)+pair.Value.Last();
                            before+=pair.Value;
                        }else{
                            if(mode.SelectedIndex==0)continue;
                            var target=Options(new Hit{M=m}).First();
                            after=m.Format(target,prefs.Digits);
                            if(mode.SelectedIndex==1)after=before+" ("+after+")";
                            if(mode.SelectedIndex==3){
                                if(m.Values.Count!=1)continue;
                                var part=Regex.Match(before,@"^([+-]?"+Engine.Number+@")\s*(\S+)$");
                                if(!part.Success||!engine.Units.ContainsKey(part.Groups[2].Value))continue;
                                after=part.Groups[1].Value+" "+m.From.Name;
                            }
                        }
                        if(before!=after)list.Items.Add(new Edit{Start=start+m.Start,Before=before,After=after});
                    }
                    summary.Text=list.Items.Count+" proposed changes";
                };
                mode.SelectedIndex=0;
                all.Click+=(s,e)=>{bool check=list.CheckedItems.Count!=list.Items.Count;for(int i=0;i<list.Items.Count;i++)list.SetItemChecked(i,check);};
                apply.Click+=(s,e)=>{
                    if(list.CheckedItems.Count==0)return;
                    if(scope.Text!=text||doc.ReadOnly){MessageBox.Show("Document changed or is read-only. Reopen review.");f.Close();return;}
                    int done=0;
                    app.UndoRecord.StartCustomRecord("AConvert review");
                    try{
                        foreach(var edit in list.CheckedItems.Cast<Edit>().Reverse()){
                            var r=scope.Duplicate;
                            r.SetRange(edit.Start,edit.Start+edit.Before.Length);
                            if(r.Text!=edit.Before||r.Fields.Count!=0||r.OMaths.Count!=0)continue;
                            if(mode.SelectedIndex==1){
                                r.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                                r.Text=edit.After.Substring(edit.Before.Length);
                            }else r.Text=edit.After;
                            done++;
                        }
                    }catch(Exception err){MessageBox.Show(err.Message,"Review interrupted");}
                    finally{app.UndoRecord.EndCustomRecord();}
                    MessageBox.Show(done+" of "+list.CheckedItems.Count+" changes applied.","AConvert");
                    f.Close();
                };
                f.Scale(new SizeF(f.DeviceDpi/96f,f.DeviceDpi/96f));
                f.ShowDialog();
            }
        }catch(Exception e){MessageBox.Show(e.Message,"AConvert");}
        finally{last=-1;if(app!=null)timer.Start();}
    }
 }
}
