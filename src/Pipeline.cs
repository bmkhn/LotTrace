using System;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

public class Selection {
    public static HashSet<int> Exclusions(string input,int count){
        var result=new HashSet<int>();
        if(String.IsNullOrWhiteSpace(input))return result;
        foreach(var token in input.Split(',')){
            var parts=token.Split('-');
            int a,b;
            if(parts.Length>2 || !int.TryParse(parts[0],out a) || !int.TryParse(parts.Last(),out b)
                || a<1 || a>b || b>count)
                throw new ArgumentException("Exclude by worksheet number from 1 to "+count+". Example: 1, 3-5");
            for(int i=a;i<=b;i++)result.Add(i);
        }
        return result;
    }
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
    public static List<Lot> Queue(IEnumerable<Lot> rows,int start,int limit,ISet<int> selected=null,bool includeErrors=false){
        return rows.Where(l=>selected==null ? l.Allowed(includeErrors) && l.Number>=start : l.Selectable && selected.Contains(l.Number))
            .Take(limit).ToList();
    }
    public static List<Lot> Filter(List<Lot> rows,string tab){
        return tab=="All"?rows:rows.Where(l=>l.DisplayStatus==tab || (tab=="Error" && l.Status=="Unverified")).ToList();
    }
}

public class Lot {
    public int Number {get;set;}
    public string Sheet {get;set;}
    public string Id {get;set;}
    public bool Timberland {get;private set;}
    public int Corners {get;set;}
    public string Status {get;set;}
    public bool Excluded;
    public string RemarkCell;
    public bool ManualOnly;
    public bool Allowed(bool includeErrors){return includeErrors?Selectable:Eligible;}
    public bool Selectable {get{return Eligible || (!Excluded && ManualOnly && (Status=="Error" || Status=="Plotted"));}}
    public bool Eligible {get{return !ManualOnly && !Excluded && (Status=="Ready" || Status=="Plotted");}}
    public string DisplayStatus {get{return ManualOnly && Status=="Plotted"?"Error":Excluded && Status=="Ready"?"Excluded":Status;}}
    public string DisplayDetails {get{return (Excluded?"Excluded from plotting | ":"")+(ManualOnly?"Requires explicitly selected rows or Include error remarks. "+(Status=="Plotted"?"Plotted | ":""):"")+Details;}}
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
        Validate(cell,rows,cols);
        if(RemarkCell!=null){
            ManualOnly=Status=="Ready";
            Set("Error","Remarks "+RemarkCell+" marked error | "+Details);
        }
        return this;
    }
    Lot Validate(Func<int,int,object> cell,int rows,int cols){
        Timberland=Regex.IsMatch(Str(cell(8,3)),@"\Atimber\s*land\z",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
        Id=Str(cell(7,3));
        int expected;
        string cornerCount=Str(cell(25,3));
        bool validCount=int.TryParse(cornerCount,out expected);
        Corners=expected;
        int header=0,col=0;
        bool duplicate=false;
        for(int r=1;r<=rows;r++) for(int c=1;c<=cols;c++){
            var text=cell(r,c) as string;
            if(text==null)continue;
            text=text.Trim().TrimEnd(':').TrimEnd();
            if(text.Equals("Remarks",StringComparison.OrdinalIgnoreCase)){
                for(int k=r+1;k<=rows;k++){
                    var remark=Str(cell(k,c));
                    if(Regex.IsMatch(remark,@"\berrors?\b",RegexOptions.IgnoreCase|RegexOptions.CultureInvariant))
                        RemarkCell=Column(c)+k;
                }
            }
            if(text.Equals("For Plotting",StringComparison.OrdinalIgnoreCase)){
                if(header!=0)duplicate=true;
                header=r;col=c;
            }
        }
        if(duplicate)return Set("Error","Multiple For Plotting headers");
        if(cornerCount=="" || (validCount && expected>=0 && expected<3))
            return Set("Incomplete","Missing or insufficient corner count at C25");
        if(expected<3)return Set("Error","Invalid corner count at C25");
        if(expected>rows)return Set("Incomplete","Not enough rows for "+expected+" corners at C25");
        if(header==0) return Set("Incomplete","Missing For Plotting header");
        int start=header+1;
        while(start<=rows && Str(cell(start,col))=="") start++;
        string addr=Column(col);
        if(Id=="")return Set("Incomplete","Missing lot ID at C7");
        if(!Regex.IsMatch(Id,@"\A[0-9]+\z")) return Set("Error","Missing or nonnumeric lot ID at C7");
        if(start>rows)return Set("Incomplete","Missing plotting data below "+addr+header);
        if(Str(cell(start,col))!=Id) return Set("Error","Expected lot "+Id+" at "+addr+start+" matching C7");
        var issues=new List<string>();
        bool missing=false;
        var unique=new HashSet<Tuple<double,double>>();
        for(int j=1;j<=expected;j++){
            int row=start+j;
            var parts=(row<=rows?Str(cell(row,col)):"").Split(',').Select(s=>s.Trim()).ToArray();
            if(parts.Any(String.IsNullOrEmpty) || parts.Length==1 && (parts[0].Equals("C",StringComparison.OrdinalIgnoreCase) || numeric.IsMatch(parts[0])))missing=true;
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
        return issues.Count>0?Set(missing?"Incomplete":"Error",String.Join(" | ",issues)):Set("Ready",addr+(start+1)+":"+addr+(start+expected));
    }
    public void Edge(double[] a,double[] b,HashSet<int> found){
        for(int i=0;i<XY.Count;i++){
            var p=XY[i]; var q=XY[(i+1)%XY.Count];
            if((Near(p,a)&&Near(q,b))||(Near(p,b)&&Near(q,a))) {found.Add(i);return;}
        }
    }
    static bool Near(double[] a,double[] b){return Math.Abs(a[0]-b[0])<.001 && Math.Abs(a[1]-b[1])<.001;}
    public string Csv(){
        return String.Join(",",new[]{Number.ToString(),Sheet,Id,Corners.ToString(),DisplayStatus,DisplayDetails}.Select(s=>{
            s=s??"";
            if(Regex.IsMatch(s,@"^\s*[=+\-@]")) s="'"+s;
            return "\""+s.Replace("\"","\"\"")+"\"";
        }));
    }
}
