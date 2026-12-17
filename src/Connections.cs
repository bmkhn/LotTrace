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

class Cad {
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
    public string Connect(){
        Attached=false;Target=null;
        dynamic next;
        try {next=Marshal.GetActiveObject("AutoCAD.Application.24");}
        catch(COMException) {throw new Exception("Cannot reach AutoCAD 2021. Open it and retry.");}
        return Attach((object)next);
    }
    internal string Attach(object instance){
        dynamic next=instance;
        string version=next.Version;
        if(!version.StartsWith("24.0") && !version.StartsWith("R24.0")) throw new Exception("AutoCAD 2021 required.");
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
    public void Plot(Lot lot,Func<bool> stopping=null){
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
            try {
                if(!Idle()){last=-1;continue;}
                dynamic space=doc.ModelSpace;
                int n=space.Count;
                if(n<=count){last=-1;continue;}
                if(n!=last){last=n;since=timer.ElapsedMilliseconds;continue;}
                if(timer.ElapsedMilliseconds-since<1500) continue;
                var edges=new HashSet<int>();
                for(int i=count;i<n;i++){
                    dynamic entity=space.Item(i);
                    string kind=entity.ObjectName;
                    if(kind=="AcDbLine") lot.Edge((double[])entity.StartPoint,(double[])entity.EndPoint,edges);
                    else if(kind=="AcDbPolyline" || kind=="AcDb2dPolyline" || kind=="AcDb3dPolyline"){
                        int step=kind=="AcDbPolyline"?2:3;
                        double[] p=entity.Coordinates;
                        bool closed=entity.Closed;
                        for(int j=0;j<p.Length;j+=step){
                            int k=(j+step)%p.Length;
                            if(k==0 && !closed) break;
                            if(step==2 && Math.Abs((double)entity.GetBulge(j/step))>1e-9) continue;
                            lot.Edge(new[]{p[j],p[j+1]},new[]{p[k],p[k+1]},edges);
                        }
                    }
                }
                if(!Idle() || space.Count!=n){last=-1;continue;}
                if(edges.Count!=lot.Corners) throw new Exception("Matched "+edges.Count+" of "+lot.Corners+" edges. Inspect AutoCAD.");
                lot.Set("Plotted",edges.Count+" XY boundaries verified");
                count=n;
                try {
                    for(int retry=0;;retry++){
                        try {
                            if(!Idle())throw new CadBusyException();
                            app.ZoomExtents();
                            break;
                        }catch(Exception busy){
                            if(!Busy(busy) || retry>=4)throw;
                            Thread.Sleep(200);
                        }
                    }
                }
                catch(Exception e){
                    lot.Details+=". Zoom Extents failed.";
                    throw new Exception("Lot "+lot.Id+" verified, but Zoom Extents failed. "+e.Message);
                }
                return;
            } catch(COMException e){
                if(!Busy(e)) throw;
                last=-1;
            }
        }
        throw new Exception("No stable result 30 seconds after SendCommand returned. Inspect F2.");
    }
}
