using System;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

public class Selection {
    public static int[] Range(int count,int first,int last){
        if(first<1 || last>count || first>last)
            throw new ArgumentException("Choose a range from 1 to "+count+" with From no higher than To.");
        return Enumerable.Range(first-1,last-first+1).ToArray();
    }
}

public class PlotRun {
    public int Verified {get;private set;}
    public int Furthest {get;private set;}
    object workbook,document;
    public void Bind(object book, object drawing){
        if(!Object.ReferenceEquals(workbook,book) || !Object.ReferenceEquals(document,drawing)){
            workbook=book;document=drawing;Verified=Furthest=0;
        }
    }
    public void Start(){Verified=0;}
    public void Record(Lot lot){
        if(lot.Status!="Plotted")return;
        Verified++;
        Furthest=Math.Max(Furthest,lot.Number);
    }
    public static List<Lot> Queue(IEnumerable<Lot> rows,int start,int limit){
        return rows.Where(l=>l.Number>=start && (l.Status=="Ready" || l.Status=="Plotted")).Take(limit).ToList();
    }
    public static List<Lot> Skipped(IEnumerable<Lot> rows){
        return rows.Where(l=>l.Status=="Skipped").ToList();
    }
}

public class Lot {
    public int Number {get;set;}
    public string Sheet {get;set;}
    public string Id {get;set;}
    public bool Timberland {get;private set;}
    public int Corners {get;set;}
    public string Status {get;set;}
    public string Details {get;set;}
    public List<string> Pairs=new List<string>();
    public List<double[]> XY=new List<double[]>();
    public string Command() {
        if(Status!="Ready" || Pairs.Count!=Corners) throw new Exception("Lot is not ready.");
        return "TRY\r"+Id+"\r"+String.Join("\r",Pairs)+"\rC\r";
    }
    public Lot Set(string status,string details) {Status=status; Details=details;return this;}
    static string Str(object o) {
        if(o is int && (int)o< -2000000000) return "#ERROR";
        return Convert.ToString(o,CultureInfo.InvariantCulture).Trim();
    }
    static readonly Regex numeric=new Regex(@"\A[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)\z");
    static bool Value(string s,out double x){
        x=0;
        return numeric.IsMatch(s) && double.TryParse(s,NumberStyles.AllowDecimalPoint|NumberStyles.AllowLeadingSign,CultureInfo.InvariantCulture,out x) && !Double.IsInfinity(x);
    }
    public static string Column(int n){
        string result="";
        while(n>0){n--; result=(char)('A'+n%26)+result;n/=26;}
        return result;
    }
    // Coordinates and row numbers are 1-based, as in Excel.
    public Lot Read(Func<int,int,object> cell,int rows,int cols) {
        Timberland=Regex.IsMatch(Str(cell(8,3)),@"\Atimber\s*land\z",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
        Id=Str(cell(7,3));
        int expected;
        if(!int.TryParse(Str(cell(25,3)),out expected) || expected<3 || expected>rows)
            return Set("Skipped","Invalid corner count at C25");
        Corners=expected;
        int header=0,col=0;
        for(int r=1;r<=rows;r++) for(int c=1;c<=cols;c++){
            var text=cell(r,c) as string;
            if(text!=null && text.Trim().Equals("For Plotting",StringComparison.OrdinalIgnoreCase)){
                if(header!=0) return Set("Skipped","Multiple For Plotting headers");
                header=r;col=c;
            }
        }
        if(header==0) return Set("Skipped","Missing For Plotting header");
        int start=header+1;
        while(start<=rows && Str(cell(start,col))=="") start++;
        string addr=Column(col);
        if(!Regex.IsMatch(Id,@"\A[0-9]+\z")) return Set("Skipped","Missing or nonnumeric lot ID at C7");
        if(start>rows || Str(cell(start,col))!=Id) return Set("Skipped","Expected lot "+Id+" at "+addr+start+" matching C7");
        var issues=new List<string>();
        var unique=new HashSet<Tuple<double,double>>();
        for(int j=1;j<=expected;j++){
            int row=start+j;
            var parts=(row<=rows?Str(cell(row,col)):"").Split(',').Select(s=>s.Trim()).ToArray();
            string at="Station "+j+" ("+addr+row+") ";
            double x,y;
            if(parts.Length!=2 || parts.All(String.IsNullOrEmpty)) issues.Add(at+"missing or invalid pair");
            else if(!Value(parts[0],out x)) issues.Add(at+"missing or invalid Easting");
            else if(!Value(parts[1],out y)) issues.Add(at+"missing or invalid Northing");
            else if(!unique.Add(Tuple.Create(x,y))) issues.Add(at+"repeated point");
            else { Pairs.Add(String.Join(",",parts)); XY.Add(new[]{x,y}); }
        }
        for(int row=start+expected+1;row<=rows;row++){
            var extra=Str(cell(row,col));
            if(extra!="" && !extra.Equals("C",StringComparison.OrdinalIgnoreCase)){
                issues.Add("Unexpected data at "+addr+row);break;
            }
        }
        return issues.Count>0?Set("Skipped",String.Join(" | ",issues)):Set("Ready",addr+(start+1)+":"+addr+(start+expected));
    }
    public void Edge(double[] a,double[] b,HashSet<int> found){
        for(int i=0;i<XY.Count;i++){
            var p=XY[i]; var q=XY[(i+1)%XY.Count];
            if((Near(p,a)&&Near(q,b))||(Near(p,b)&&Near(q,a))) {found.Add(i);return;}
        }
    }
    static bool Near(double[] a,double[] b){return Math.Abs(a[0]-b[0])<.001 && Math.Abs(a[1]-b[1])<.001;}
    public string Csv(){
        return String.Join(",",new[]{Number.ToString(),Sheet,Id,Corners.ToString(),Status,Details}.Select(s=>{
            s=s??"";
            if(Regex.IsMatch(s,@"^\s*[=+\-@]")) s="'"+s;
            return "\""+s.Replace("\"","\"\"")+"\"";
        }));
    }
}
