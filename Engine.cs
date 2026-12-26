using System;
using System.Linq;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Globalization;
using System.IO;

namespace AConvert {
 public class Unit {
    public string Group, Name, Target;
    public double Scale, Offset;
 }
 public class Measure {
    public string Source;
    public int Start;
    public Unit From;
    public List<double> Values=new List<double>();
    public string Separator="";
    public string Format(Unit to,int digits) {
        if(to.Group!=From.Group) throw new ArgumentException();
        var result=Values.Select((v,i)=>{
            double n=(v*From.Scale+(i>0 && Separator==" ± "?0:From.Offset-to.Offset))/to.Scale;
            if(double.IsInfinity(n)||double.IsNaN(n)) throw new OverflowException();
            if(From.Group=="temperature" && Math.Abs(n)<1e-12)n=0;
            double rounded=Math.Round(n,digits,MidpointRounding.AwayFromZero);
            return (rounded==0 && n!=0 || Math.Abs(n)>=1e12 ?
                n.ToString("E"+digits,CultureInfo.InvariantCulture) : rounded.ToString("0."+new string('#',digits),CultureInfo.InvariantCulture));
        });
        return string.Join(Separator,result)+" "+to.Name;
    }
 }
 public class Engine {
    public Dictionary<string,Unit> Units=new Dictionary<string,Unit>();
    public IEnumerable<Unit> Choices(Measure m) {return Units.Values.Distinct().Where(u=>u.Group==m.From.Group && u!=m.From)
        .OrderBy(u=>Math.Abs(Math.Log(u.Scale)-Math.Log(m.From.Scale)));}
    // A failed match with an opener means the user is still composing a pair.
    public static Match Pair(string tail){
        return Regex.Match(tail,@"^[^\S\r\n]*([(\[])([^()\[\]\r\n]*)[)\]]");
    }
    public static bool Unfinished(string tail,Match pair){
        if(!pair.Success)return Regex.IsMatch(tail,@"^[^\S\r\n]*[(\[]");
        return pair.Value.Last()!=(pair.Groups[1].Value=="("?')':']');
    }
    Regex parser;
    internal const string Number=@"(?:\d+ \d+/\d+|\d+/\d+|\d*[½¼¾⅛⅜⅝⅞]|(?:\d+(?:\.\d+)?|\.\d+)(?:[Ee][+-]?\d+)?)";
    static double Parse(string s) {
        double sign=s.StartsWith("-")?-1:1;
        s=s.TrimStart('-','+');
        int f="½¼¾⅛⅜⅝⅞".IndexOf(s.Last());
        if(f>=0)return sign*(double.Parse("0"+s.Substring(0,s.Length-1))+new[]{4,2,6,1,3,5,7}[f]/8.0);
        if(!s.Contains("/"))return sign*double.Parse(s,CultureInfo.InvariantCulture);
        var parts=s.Split(' ','/');
        return sign*((parts.Length==3?double.Parse(parts[0]):0)+double.Parse(parts[parts.Length-2])/double.Parse(parts.Last()));
    }
    void Add(string row) {
        var a=row.Split('|');
        var u=new Unit{Group=a[0],Name=a[1],Scale=double.Parse(a[2],CultureInfo.InvariantCulture),Target=a[3]};
        if(u.Name=="°F")u.Offset=-32*u.Scale;
        if(u.Name=="K")u.Offset=-273.15;
        if(!(u.Scale>0)||double.IsInfinity(u.Scale)||!Regex.IsMatch(u.Name,@"^\S{1,24}$")) throw new FormatException(row);
        Units.Add(u.Name,u);
        if(a.Length>4)foreach(var alias in a[4].Split(' ')) Units.Add(alias,u);
    }
    public Engine(string custom="") {
        using(var reader=new StreamReader(typeof(Engine).Assembly.GetManifestResourceStream("Units.txt")))
        foreach(string line in reader.ReadToEnd().Split(new[]{'\r','\n'},StringSplitOptions.RemoveEmptyEntries))
            if(!line.StartsWith("#")) Add(line);
        foreach(string name in new[]{"m","cm","mm","km","ft","in","yd","mi"})
        foreach(int power in new[]{2,3}) {
            string suffix=power==2?"²":"³";
            Add((power==2?"area":"volume")+"|"+name+suffix+"|"+Math.Pow(Units[name].Scale,power).ToString("R",CultureInfo.InvariantCulture)+"|"+Units[name].Target+suffix+"|"+name+power+" "+name+"^"+power);
        }
        foreach(string name in new[]{"A","V","F","Ω","Hz","H"}) {
            var prefixes=new[]{"p","n","µ","m","","k","M","G"};
            for(int i=0;i<prefixes.Length;i++){
                string p=prefixes[i];
                var aliases=new List<string>();
                if(p=="µ")aliases.Add("u"+name);
                if(name=="Ω")aliases.Add(p+"ohm");
                Add(name+"|"+p+name+"|1e"+((i-4)*3)+"|"+prefixes[i==4?(name=="Ω"||name=="Hz"?5:3):i>4?4:i+1]+name+(aliases.Count==0?"":"|"+string.Join(" ",aliases)));
            }
        }
        foreach(string end in new[]{"B","b","B/s","bps"}) {
            var dec=new[]{"","k","M","G","T"};
            var bin=new[]{"","Ki","Mi","Gi","Ti"};
            for(int i=0;i<5;i++)foreach(bool binary in new[]{false,true}){
                if(i==0&&binary)continue;
                string symbol=(binary?bin:dec)[i]+end;
                string target=i==0?(end=="B"?"b":end=="b"?"B":end=="bps"?"B/s":"bps"):
                  end=="bps"&&!binary?dec[i]+"B/s":(binary?dec:bin)[i]+end;
                Add((end.Length==1?"data":"rate")+"|"+symbol+"|"+(Math.Pow(binary?1024:1000,i)*(end.StartsWith("B")?8:1)).ToString("R",CultureInfo.InvariantCulture)+"|"+target+
                    (symbol=="B"?"|bytes byte":symbol=="b"?"|bit bits":symbol=="kB"?"|KB":symbol=="GB"?"|gigabytes gigabyte":""));
            }
        }
        foreach(string line in custom.Split(new[]{'\r','\n'},StringSplitOptions.RemoveEmptyEntries)){
            var a=line.Split(' ');
            var u=Units[a[2]];
            Add(u.Group+"|"+a[0]+"|"+(double.Parse(a[1],CultureInfo.InvariantCulture)*u.Scale).ToString("R",CultureInfo.InvariantCulture)+"|"+u.Name);
            if(u.Group=="temperature"||a.Length!=3)throw new FormatException();
        }
        string unit="(?<u>"+string.Join("|",Units.Keys.OrderByDescending(k=>k.Length).Select(Regex.Escape))+@")(?![\p{L}/²³^])";
        string value="(?<n>"+Number+")";
        parser=new Regex(@"(?<![\w.,/+−-])(?<n>[+-]?"+Number+@")(?:[ \t]*(?<sep>±|×|x|–|-)[ \t]*"+value+@")*[ \t]*"+unit+@"(?:[ \t]*(?<op>[+-]?)[ \t]*"+value+@"[ \t]*"+unit+")*",RegexOptions.Compiled,TimeSpan.FromMilliseconds(150));
    }
    public IEnumerable<Measure> Scan(string text) {
        foreach(Match match in parser.Matches(text)){
            Measure m=null;
            try{m=Read(match);}catch(OverflowException){}
            if(m!=null)yield return m;
        }
    }
    Measure Read(Match match) {
        var units=match.Groups["u"].Captures.Cast<Capture>().Select(c=>Units[c.Value]).ToArray();
        Unit first=units[0];
        var nums=match.Groups["n"].Captures.Cast<Capture>().Select(c=>Parse(c.Value)).ToList();
        if(nums.Any(n=>double.IsInfinity(n)||double.IsNaN(n)))return null;
        var m=new Measure{Source=match.Value,Start=match.Index,From=first,Values=nums};
        if(units.Length>1) {
            if(first.Group=="temperature"||units.Length!=nums.Count||units.Any(u=>u.Group!=first.Group))return null;
            double total=nums[0];
            for(int i=1;i<units.Length;i++){
                string op=match.Groups["op"].Captures[i-1].Value;
                total+=(op=="-"||op==""&&nums[0]<0?-1:1)*nums[i]*units[i].Scale/first.Scale;
            }
            m.Values=new List<double>{total};
        } else if(nums.Count>1){
            var seps=match.Groups["sep"].Captures.Cast<Capture>().Select(c=>c.Value).Distinct().ToArray();
            if(seps.Length!=1)return null;
            m.Separator=seps[0]=="±"?" ± ":seps[0]=="x"||seps[0]=="×"?" × ":"–";
        }
        return m;
    }
 }
}
