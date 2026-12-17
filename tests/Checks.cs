using System;
using System.Linq;

using System.Collections.Generic;

partial class MainWindow {
    public class TestRange {
        public object[,] Value2;
        public TestRange this[string first,string last]{get{return this;}}
    }
    public void TestRecovery(object[,] data){
        var fake=new Checks.Fake{BusyAfterFirst=true};
        cad.Attach(fake);
        var sheets=new Dictionary<int,object>();
        for(int i=81;i<=82;i++){
            var cells=(object[,])data.Clone();
            cells[7,3]=cells[41,42]=(200+i).ToString();
            sheets[i]=new {Name="Sheet"+i,Range=new TestRange{Value2=cells},
                UsedRange=new {Row=1,Column=1,Rows=new {Count=48},Columns=new {Count=45}}};
        }
        source=new Book{Handle=new {Application=new {CalculationState=0},Worksheets=sheets}};
        names=Enumerable.Range(1,82).Select(i=>"Sheet"+i).ToArray();
        SelectSheets();
        for(int i=81;i<=82;i++)lots.Add(ExcelSource.Read(source,i-1,names[i-1]));
        readyToPlot=scanned=true;
        var work=ProcessQueue(true,lots.ToList(),2);
        var clock=System.Diagnostics.Stopwatch.StartNew();
        bool resumed=false;
        while(!work.IsCompleted && clock.ElapsedMilliseconds<12000){
            System.Windows.Forms.Application.DoEvents();
            if(paused && !resumed){
                if(!scanned || startAt.Value!=82 || run.Verified!=1 || fake.Commands.Count!=1 || pause.Text!="Resume")
                    throw new Exception("Incorrect pause at sheet 82");
                fake.IsQuiescent=true;resumed=true;
                TogglePause();
            }
            System.Threading.Thread.Sleep(10);
        }
        if(!work.IsCompleted || !resumed || !scanned || run.Verified!=2 || fake.Commands.Count!=2 ||
            !fake.Commands[1].StartsWith("TRY\r282\r"))throw new Exception("Recovery failed: "+status.Text);
        work.GetAwaiter().GetResult();
        Console.WriteLine("PASS busy after 81, Resume at 82, no rescan or duplicate");
    }
}
class Checks {
    public class Fake {
        public string Version="24.0s",FullName="Test.dwg";
        public Fake ActiveDocument {get{return this;}}
        public bool IsQuiescent=true;
        public Fake GetAcadState(){return this;}
        public object GetVariable(string name){if(name=="CMDNAMES")return "";return name=="CMDACTIVE"?0:1;}
        public class Objects {
            readonly List<object> items=new List<object>();
            public void RemoveFirstLot(){items.RemoveRange(0,4);}
            public void Add(object item){items.Add(item);}
            public object Item(int i){return items[i];}
            public int Count {get{return items.Count;}}
        }
        public Objects ModelSpace=new Objects();
        public List<string> Commands=new List<string>();
        public bool Missing;
        public int ZoomCount;
        public bool BusyAfterFirst;
        public void ZoomExtents(){ZoomCount++;if(BusyAfterFirst && ZoomCount==1)IsQuiescent=false;}
        public void SendCommand(string command){
            Commands.Add(command);
            var p=command.Split('\r').Skip(2).Take(4).Select(s=>s.Split(',').Select(n=>double.Parse(n,System.Globalization.CultureInfo.InvariantCulture)).ToArray()).ToArray();
            for(int i=0;i<(Missing?3:4);i++)ModelSpace.Add(new {ObjectName="AcDbLine",StartPoint=p[i],EndPoint=p[(i+1)%4]});
        }
    }
    static void Assert(bool ok,string label){
        if(!ok)throw new Exception(label);
        Console.WriteLine("PASS "+label);
    }
    static Lot Read(object[,] data){
        return new Lot().Read((r,c)=>data[r,c],data.GetLength(0)-1,data.GetLength(1)-1);
    }
    static object[,] Sample(){
        var data=new object[49,46];
        data[7,3]=data[41,42]="101";
        data[25,3]=4;
        data[38,42]="For Plotting";
        data[42,42]="100.25,100";
        data[43,42]="110,130";
        data[44,42]="140,135";
        data[45,42]="130,105";
        data[46,42]="c";
        return data;
    }
    [STAThread] static int Main(){
        try {
            Assert(Selection.Range(10000,1,10000).Length==10000,"all 10000 worksheets");
            Assert(Selection.Range(10000,9999,10000).SequenceEqual(new[]{9998,9999}),"inclusive range");
            Assert(Selection.Range(2,2,2).Single()==1,"single sheet");
            foreach(var bad in new[]{new[]{0,1},new[]{2,1},new[]{1,3}}){
                bool rejected=false;
                try{Selection.Range(2,bad[0],bad[1]);}catch(ArgumentException){rejected=true;}
                Assert(rejected,"invalid range rejected");
            }
            Assert(ExcelSource.Supports("survey.xls") && ExcelSource.Supports("test.XLSM") &&
                ExcelSource.Supports("data.xlsx") && !ExcelSource.Supports("data.xls.exe"),"Excel formats");
            var occupied=new Fake();occupied.ModelSpace.Add(new object());
            var probe=new Cad();
            probe.Attach(occupied);
            Assert(probe.ObjectCount==1 && probe.Attached && probe.Target=="Test.dwg","existing model space accepted");
            var rows=Enumerable.Range(1,100).Select(i=>new Lot{Number=i,Status=i<=50?"Plotted":"Ready"}).ToList();
            rows[54].Status="Skipped";
            var run=new PlotRun();
            run.Bind(rows,occupied);
            foreach(var l in rows.Take(50))run.Record(l);
            Assert(run.Verified==50 && run.Furthest==50,"first 50 plots");
            run.Start();
            var correction=PlotRun.Queue(rows,42,1).Single();
            run.Record(correction);
            Assert(correction.Number==42 && run.Verified==1 && run.Furthest==50,"single correction retains continuation");
            Assert(PlotRun.Queue(rows,run.Furthest+1,10).First().Number==51 && PlotRun.Queue(rows,51,10).Last().Number==61,"continue at 51, ten valid lots");
            Assert(PlotRun.Skipped(rows).Single().Number==55,"separate skipped view");
            Assert(PlotRun.Queue(rows,1,int.MaxValue).Count==99,"all includes previous plots");
            var waiting=new Fake{IsQuiescent=false};
            bool blocked=false;
            try{probe.Attach(waiting);}catch(Exception ex){blocked=ex.Message.Contains("busy");}
            Assert(blocked && probe.Attached,"connected but busy");
            var data=Sample();
            var missing=Sample();
            missing[42,42]=",100";missing[45,42]=",";
            var incomplete=Read(missing);
            Assert(incomplete.Status=="Skipped" && incomplete.Details.Contains("AP42") && incomplete.Csv().Contains("AP45"),"incomplete lot and CSV details");
            var valid=Read(data);
            using(var window=new MainWindow())window.TestRecovery(data);
            var busy=new System.Runtime.InteropServices.COMException("busy",unchecked((int)0x8001010A));
            Assert(Cad.CanRetry(busy,valid) && !Cad.CanRetry(busy,Read(data).Set("Unverified","")) &&
                !Cad.CanRetry(busy,Read(data).Set("Plotted","")),"only retry before submission");
            Assert(valid.Command()=="TRY\r101\r100.25,100\r110,130\r140,135\r130,105\rC\r","exact TRY command");
            var damaged=(object[,])data.Clone();
            damaged[43,42]="3,5\rC";
            Assert(Read(damaged).Status=="Skipped","embedded command rejected");
            damaged[43,42]=null;
            Assert(Read(damaged).Status=="Skipped","missing station");
            var cad=new Cad();var fake=new Fake();
            cad.Attach(fake);
            cad.Plot(valid,()=>true);
            Assert(valid.Status=="Ready" && fake.Commands.Count==0,"stop before submission");
            cad.Plot(valid);cad.Plot(Read(data));
            Assert(valid.Status=="Plotted" && fake.Commands.Count==1,"duplicate blocked");
            Assert(fake.ZoomCount==1,"one zoom per successful plot");
            fake.ModelSpace.RemoveFirstLot();
            cad.BeginRun();cad.Plot(Read(data));
            Assert(fake.Commands.Count==2 && fake.ZoomCount==2,"new run accepts corrected lot after manual deletion");
            data[7,3]=data[41,42]="102";
            data[42,42]="99.5,100";
            var next=Read(data);cad.Plot(next);
            Assert(fake.Commands.Count==3 && fake.ZoomCount==3 && next.Status=="Plotted","second lot on same drawing");
            data[7,3]=data[41,42]="103";fake.Missing=true;
            var failed=Read(data);
            bool stopped=false;
            try{cad.Plot(failed);}catch(Exception e){stopped=e.Message.Contains("3 of 4");}
            Assert(stopped && failed.Status=="Unverified","previous edges cannot mask missing edge");
            using(var form=new MainWindow())Assert(form.Controls.Count>20,"form initialization");
            return 0;
        }catch(Exception e){Console.WriteLine(e);return 1;}
    }
}
