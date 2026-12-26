using System;
using System.Linq;
using AConvert;
class Checks {
 static Engine e=new Engine("smoot 1.7018 m");
 static void Check(string input,string unit,string expected){
  string actual=e.Scan(input).Single().Format(e.Units[unit],4);
  if(expected!=actual)throw new Exception(input+" got "+actual+" expected "+expected);
 }
 static void Main(){
  foreach(var u in e.Units.Values)if(e.Units[u.Target].Group!=u.Group)throw new Exception(u.Name);
  foreach(string tail in new[]{" ["," (","\t[241.2 min"," (241.2 min]","\u00a0["})
    if(!Engine.Unfinished(tail,Engine.Pair(tail)))throw new Exception("Unsafe append after 4.02 hr"+tail);
  foreach(string tail in new[]{" (241.2 min)"," [241.2 min]"," ago","\r["})
    if(Engine.Unfinished(tail,Engine.Pair(tail)))throw new Exception("Unexpected skip "+tail);
  var minutes=e.Scan("1440 minutes").Single();
  var nearby=e.Choices(minutes).Take(3).Select(u=>u.Name).ToArray();
  if(!new[]{"s","h","d"}.All(nearby.Contains))throw new Exception("Missing common minute conversions");
  Check("1440 minutes","d","1 d");
  Check("90 min","h","1.5 h");
  Check("2 hours","min","120 min");
  Check("24 inches","cm","60.96 cm");
  Check("5'11\"","cm","180.34 cm");
  Check("2 1/2 in","mm","63.5 mm");
  Check("5½ ft","cm","167.64 cm");
  Check("32 ± 9 °F","°C","0 ± 5 °C");
  Check("12 × 24 in","cm","30.48 × 60.96 cm");
  Check("5 ft + 12 cm","m","1.644 m");
  Check("4.7e-6 F","µF","4.7 µF");
  Check("1 GiB","GB","1.0737 GB");
  Check("80 Mbps","MB/s","10 MB/s");
  Check("-40 °F","°C","-40 °C");
  Check("3 lb 4 oz","lb","3.25 lb");
  Check("1 ft²","in²","144 in²");
  Check("1 smoot","m","1.7018 m");
  Check("10–15 kg","lb","22.0462–33.0693 lb");
  if(e.Scan("4 ft + 1 kg").Any()||e.Scan("3 m/something").Any())throw new Exception("invalid match");
  Console.WriteLine("Conversion checks passed");
 }
}
