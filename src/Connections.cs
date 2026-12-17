using System;
using System.Linq;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using System.Diagnostics;

class Book {
    public object Handle;
    public string Path;
    public override string ToString(){ return Path; }
}
class ExcelSource {
    dynamic excel;
    public const string Filter="Excel workbooks (*.xlsx, *.xls, *.xlsm)|*.xlsx;*.xls;*.xlsm";
    public static bool Supports(string path){
        return new[]{".xlsx",".xls",".xlsm"}.Contains(System.IO.Path.GetExtension(path),StringComparer.OrdinalIgnoreCase);
    }
    public List<Book> Refresh(string open){
        try {excel=Marshal.GetActiveObject("Excel.Application");}
        catch(COMException e){
            if(e.HResult!=unchecked((int)0x800401E3)) throw;
            if(open==null) throw new Exception("No Excel session found. Browse for a workbook or open Excel and refresh.");
            excel=Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application",true));
            excel.Visible=true;
        }
        var list=Books();
        if(open!=null && !list.Any(b=>String.Equals(b.Path,open,StringComparison.OrdinalIgnoreCase))){
            if(!System.IO.File.Exists(open) || !Supports(open))
                throw new Exception("Select an existing .xls, .xlsx or .xlsm workbook.");
            int security=excel.AutomationSecurity;
            try {
                excel.AutomationSecurity=3;
                excel.Workbooks.Open(open,0,true);
                excel.Visible=true;
            } finally {excel.AutomationSecurity=security;}
            list=Books();
        }
        return list;
    }
    List<Book> Books(){
        var list=new List<Book>();
        foreach(dynamic wb in excel.Workbooks)
            if(Supports((string)wb.FullName) && wb.Windows.Count>0 && wb.Windows[1].Visible) list.Add(new Book{Handle=wb,Path=wb.FullName});
        return list;
    }
    public static string[] Names(Book b,Action<int,int> progress){
        dynamic sheets=((dynamic)b.Handle).Worksheets;
        int count=sheets.Count;
        string[] names=new string[count];
        int i=0;
        foreach(dynamic sheet in sheets){
            names[i++]=sheet.Name;
            if(i%100==0) progress(i,count);
        }
        if(i!=count) throw new Exception("Worksheets changed. Refresh the workbook.");
        return names;
    }
    public static Lot Read(Book b,int index,string name){
        var lot=new Lot{Number=index+1,Sheet=name};
        dynamic wb=b.Handle;
        if(wb.Application.CalculationState!=0) throw new Exception("Excel calculations pending. Recalculate and scan again.");
        dynamic sheet=wb.Worksheets[index+1];
        if(sheet.Name!=name) throw new Exception("Sheet order changed. Refresh the workbook.");
        dynamic used=sheet.UsedRange;
        int rows=Math.Max(25,(int)used.Row+(int)used.Rows.Count-1);
        int cols=Math.Max(3,(int)used.Column+(int)used.Columns.Count-1);
        if((long)rows*cols>2000000) return lot.Set("Skipped","Used range exceeds 2 million cells. Check excess formatting.");
        object[,] data=sheet.Range["A1",Lot.Column(cols)+rows].Value2;
        return lot.Read((r,c)=>data[r,c],rows,cols);
    }
}

class CadBusyException:Exception {
    public CadBusyException():base("AutoCAD is busy. Return to the command prompt."){}
}

partial class Cad {
    public static bool Busy(Exception e){
        return e is CadBusyException || (e is COMException &&
            (e.HResult==unchecked((int)0x80010001) || e.HResult==unchecked((int)0x8001010A)));
    }
    public static bool CanRetry(Exception e,Lot attempt){
        // SendCommand may have run even if the caller received an error.
        return Busy(e) && (attempt==null || attempt.Status=="Ready");
    }
    dynamic app,doc;
    int count;
    public readonly HashSet<string> Submitted=new HashSet<string>();
    public bool Attached {get;private set;}
    public string Target {get;private set;}
    public string Version {get;private set;}
    internal static IEnumerable<string> ProgIds(IEnumerable<string> registered){
        return registered.Where(k=>System.Text.RegularExpressions.Regex.IsMatch(k,
            @"^AutoCAD\.Application\.\d+(\.\d+)?$",System.Text.RegularExpressions.RegexOptions.IgnoreCase))
            .OrderByDescending(k=>k,StringComparer.OrdinalIgnoreCase).Concat(new[]{"AutoCAD.Application"});
    }
    public string Connect(Func<string[],int> choose){
        Attached=false;Target=null;
        var seen=new List<object>();
        foreach(string id in ProgIds(Microsoft.Win32.Registry.ClassesRoot.GetSubKeyNames())){
            try {
                object next=Marshal.GetActiveObject(id);
                if(!seen.Any(o=>Object.ReferenceEquals(o,next)))seen.Add(next);
            }catch(COMException){}
        }
        if(seen.Count==0)throw new Exception("Cannot reach AutoCAD. Open a drawing and connect again.");
        if(seen.Count>1){
            var labels=seen.Select(o=>{
                dynamic a=o;
                return "AutoCAD "+a.Version+"   /   "+a.ActiveDocument.Name;
            }).Cast<string>().ToArray();
            int index=choose(labels);
            if(index<0)throw new Exception("Select an AutoCAD session to connect.");
            return Attach(seen[index]);
        }
        return Attach(seen[0]);
    }
    internal string Attach(object instance){
        dynamic next=instance;
        Version=Convert.ToString(next.Version);
        Attached=true;
        Target=null;
        dynamic active=next.ActiveDocument;
        string path=active.FullName;
        Target=String.IsNullOrEmpty(path)?active.Name:path;
        app=next;doc=active;
        BeginRun();
        return Target;
    }
    public object Document {get{return (object)doc;}}
    public int ObjectCount {get{return count;}}
    public void BeginRun(){
        if(!Idle()) throw new CadBusyException();
        count=doc.ModelSpace.Count;
        Check();
        Submitted.Clear();
    }
    bool Idle(){
        if(!Object.ReferenceEquals((object)doc,(object)app.ActiveDocument)) throw new Exception("Active drawing changed.");
        return app.GetAcadState().IsQuiescent && Convert.ToInt32(doc.GetVariable("CMDACTIVE"))==0 &&
            String.IsNullOrWhiteSpace((string)doc.GetVariable("CMDNAMES"));
    }
    void Check(){
        if(!Idle()) throw new CadBusyException();
        if(Convert.ToInt32(doc.GetVariable("TILEMODE"))!=1 || Convert.ToInt32(doc.GetVariable("WORLDUCS"))!=1)
            throw new Exception("Use the Model tab and World UCS.");
        if(doc.ModelSpace.Count!=count) throw new Exception("Object count changed. Inspect the drawing before continuing.");
    }
    public void Plot(Lot lot,Func<bool> stopping=null,PlotOptions options=null){
        if(Submitted.Contains(lot.Id)){lot.Set("Skipped","Duplicate in this run");return;}
        string command=lot.Command();
        Check();
        if(stopping!=null && stopping())return;
        Submitted.Add(lot.Id);
        lot.Set("Unverified","Inspect AutoCAD F2 history before retrying");
        doc.SendCommand(command);
        var timer=Stopwatch.StartNew();
        int last=-1;
        long since=0;
        while(timer.ElapsedMilliseconds<30000){
            Thread.Sleep(250);
            Batch batch;
            try {
                if(!Idle()){last=-1;continue;}
                dynamic space=doc.ModelSpace;
                int n=space.Count;
                if(n<=count){last=-1;continue;}
                if(n!=last){last=n;since=timer.ElapsedMilliseconds;continue;}
                if(timer.ElapsedMilliseconds-since<1500) continue;
                batch=ReadBatch(lot,n);
                if(!Idle() || space.Count!=n){last=-1;continue;}
                batch.Validate(lot);
            } catch(COMException e){
                if(!Busy(e)) throw;
                last=-1;
                continue;
            }
            // Never replay a mutating operation on an ambiguous COM response.
            FinishLot(lot,batch,options??new PlotOptions());
            return;
        }
        throw new Exception("No stable result 30 seconds after SendCommand returned. Inspect F2.");
    }
}
