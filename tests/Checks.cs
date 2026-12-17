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
            public void RemoveFirstLot(){items.RemoveRange(0,3);}
            public void Remove(Entity e){items.Remove(e);}
            public void Add(object item){items.Add(item);}
            public object Item(int i){return items[i];}
            public int Count {get{return items.Count;}}
        }
        public Objects ModelSpace=new Objects();
        public List<string> Commands=new List<string>();
        public bool Missing;
        public class ColorValue {public int ColorIndex=256;}
        public class Entity {
            public string Handle, ObjectName, Layer="Lots";
            public double[] StartPoint, EndPoint, Coordinates;
            public ColorValue TrueColor=new ColorValue();
            public bool Closed=true;
            public double GetBulge(int i){return 0;}
        }
        public class Group {
            public object[] Members;
            public int Count{get{return Members.Length;}}
            public Action Completed;
            public void AppendItems(object[] members){Members=members;Completed();}
        }
        public class GroupList {
            public readonly Dictionary<string,Group> Entries=new Dictionary<string,Group>();
            public Action Completed;
            public Group Add(string name){
                var group=new Group{Completed=Completed};
                Entries.Add(name,group);
                return group;
            }
        }
        public GroupList Groups=new GroupList();
        public Fake(){Groups.Completed=delegate{if(BusyAfterFirst && Commands.Count==1)IsQuiescent=false;};}
        int serial;
        public int JoinCount;
        public bool Prejoined;
        public bool MixedLayers;
        List<Entity> sides=new List<Entity>();
        Entity New(string type){
            var entity=new Entity{Handle=(++serial).ToString("X"),ObjectName=type};
            ModelSpace.Add(entity);return entity;
        }
        void Merge(){
            foreach(var side in sides)ModelSpace.Remove(side);
            New("AcDbPolyline").Coordinates=sides.SelectMany(e=>e.StartPoint).ToArray();
        }
        public bool BusyAfterFirst;
        public void SendCommand(string command){
            if(command.Contains("_.JOIN")){
                if(sides.Count!=4 || sides.Any(e=>!command.Contains("(handent \""+e.Handle+"\")")) ||
                    command.Split(new[]{"handent"},StringSplitOptions.None).Length!=5)
                    throw new Exception("Wrong JOIN selection");
                JoinCount++;Merge();return;
            }
            sides.Clear();
            Commands.Add(command);
            var p=command.Split('\r').Skip(2).Take(4).Select(s=>s.Split(',').Select(n=>double.Parse(n,System.Globalization.CultureInfo.InvariantCulture)).ToArray()).ToArray();
            for(int i=0;i<(Missing?3:4);i++){
                var edge=New("AcDbLine");
                edge.StartPoint=p[i];edge.EndPoint=p[(i+1)%4];sides.Add(edge);
            }
            New("AcDbText").Layer="Labels";
            if(MixedLayers)sides[0].Layer="Other";
            var tick=New("AcDbLine");tick.StartPoint=new[]{1.0,2.0};tick.EndPoint=new[]{1.0,3.0};
            if(Prejoined)Merge();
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
            Assert(Cad.ProgIds(new[]{"AutoCAD.Application.23","AutoCAD.Application.26.1","AutoCAD.Application.X"}).SequenceEqual(new[]{"AutoCAD.Application.26.1","AutoCAD.Application.23","AutoCAD.Application"}),"versioned registrations and generic fallback");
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
            foreach(var label in new[]{"Timberland"," TIMBER LAND ","timberland","TimberLand"}){
                var timber=Sample();timber[8,3]=label;Assert(Read(timber).Timberland,label);
            }
            data[8,3]="Timberland Holdings";
            Assert(!Read(data).Timberland && !valid.Timberland,"names and blanks remain unchanged");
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
            Assert(fake.JoinCount==1 && fake.Groups.Entries.Single().Value.Count==3,"JOIN then group boundary, label and marker");
            Assert(fake.ModelSpace.Count==3,"recount after JOIN");
            fake.ModelSpace.RemoveFirstLot();
            cad.BeginRun();cad.Plot(Read(data));
            Assert(fake.Commands.Count==2 && fake.JoinCount==2,"new run accepts corrected lot after manual deletion");
            data[7,3]=data[41,42]="102";
            data[42,42]="99.5,100";
            data[8,3]="TIMBER LAND";
            var next=Read(data);cad.Plot(next,null,new PlotOptions{TimberColor=3});
            Assert(((Fake.Entity)fake.ModelSpace.Item(5)).TrueColor.ColorIndex==3 &&
                Enumerable.Range(0,5).All(i=>((Fake.Entity)fake.ModelSpace.Item(i)).TrueColor.ColorIndex==256),"only new timber boundary gets green");
            Assert(fake.Groups.Entries.Values.All(g=>g.Count==3) && fake.Groups.Entries.Count==3,"each lot receives its own group");
            Assert(fake.Commands.Count==3 && fake.JoinCount==3 && next.Status=="Plotted","second lot on same drawing");
            data[7,3]=data[41,42]="103";fake.Missing=true;
            var failed=Read(data);
            bool stopped=false;
            try{cad.Plot(failed);}catch(Exception e){stopped=e.Message.Contains("3 of 4");}
            Assert(stopped && failed.Status=="Unverified","previous edges cannot mask missing edge");
            var ungrouped=new Fake{Version="26.1"};
            cad.Attach(ungrouped);
            cad.Plot(Read(data),null,new PlotOptions{Group=false,TimberColor=6});
            Assert(ungrouped.JoinCount==0 && ungrouped.Groups.Entries.Count==0 &&
                Enumerable.Range(0,4).All(i=>((Fake.Entity)ungrouped.ModelSpace.Item(i)).TrueColor.ColorIndex==6),
                "other version, independent coloring without grouping");
            var closed=new Fake{Prejoined=true,Version="23.0"};
            cad.Attach(closed);cad.Plot(Read(data));
            Assert(closed.JoinCount==0 && closed.Groups.Entries.Single().Value.Count==3 &&
                ((Fake.Entity)closed.ModelSpace.Item(2)).TrueColor.ColorIndex==256,"prejoined outline, highlighting off");
            var mixed=new Fake{MixedLayers=true};
            cad.Attach(mixed);
            var unsafeLot=Read(data);
            bool preserved=false;
            try{cad.Plot(unsafeLot);}catch(Exception e){preserved=e.Message.Contains("layers differ");}
            Assert(preserved && unsafeLot.Status=="Unverified" && mixed.JoinCount==0 &&
                mixed.Groups.Entries.Count==0 && mixed.Commands.Count==1,"stop before joining different layers");
            using(var form=new MainWindow())Assert(form.Controls.Count>20,"form initialization");
            return 0;
        }catch(Exception e){Console.WriteLine(e);return 1;}
    }
}
