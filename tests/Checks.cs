using System;
using System.Linq;

using System.Collections.Generic;

partial class MainWindow {
    public class TestRange {
        public object[,] Value2;
        public TestRange this[string first,string last]{get{return this;}}
    }
    public void TestSelection(){
        CheckIdle(4999);
        if(suggested!=null)throw new Exception("Early guidance");
        CheckIdle(5000);
        if(suggested!=openBook || highlightErrors.Enabled)throw new Exception("Initial guidance");
        if(!pulseOn)throw new Exception("Initial highlight");
        CheckIdle(6000);
        if(pulseOn || suggested!=openBook)throw new Exception("Pulse off");
        CheckIdle(7000);
        if(!pulseOn)throw new Exception("Pulse on");
        ResetHint();
        if(pulseOn)throw new Exception("Pulse still running");
        CheckIdle(5000);
        if(suggested!=openBook)throw new Exception("Repeated guidance");
        Info("Check drawing",true);CheckIdle(5000);
        if(suggested!=null)throw new Exception("Urgent message covered");
        Info("Ready");
        foreach(int width in new[]{1080,1350,1080}){
            ClientSize=new System.Drawing.Size(width,642);
            if(grid.Left<324 || grid.Bottom>=scan.Top || scan.Right>=plot.Left ||
                plot.Right>=pause.Left || pause.Right>=stop.Left || stop.Right>width ||
                incompleteTab.Right>=export.Left || bar.Right>=summary.Left ||
                highlightErrors.Bottom>ClientSize.Height)throw new Exception("Layout overlap");
        }
        Console.WriteLine("PASS sidebar and action layout at minimum and expanded widths");
        var scopeLabel=Controls.OfType<System.Windows.Forms.Label>().Single(l=>l.Text=="Plot scope");
        if(scopeLabel.Right>=batch.Left || exclude.Right>=excludeRows.Left || !excludeRows.Bounds.Contains(excludeRows.Left,exclude.Top))
            throw new Exception("Plot scope or exclusions overlap");
        names=new[]{"One","Two","Three","Four"};
        SelectSheets();
        Suggest();
        if(suggested!=scan)throw new Exception("Scan guidance");
        Lock(true);Suggest();
        if(suggested!=null)throw new Exception("Busy guidance");
        Lock(false);
        for(int n=1;n<=4;n++)lots.Add(new Lot{Number=n,Status=n==2?"Error":n==3?"Incomplete":"Ready"});
        scanned=true;
        Totals();Lock(false);Suggest();
        if(suggested!=connect)throw new Exception("Connection guidance");
        readyToPlot=true;
        Totals();Lock(false);
        Suggest();
        if(suggested!=plot)throw new Exception("Plot guidance");
        Console.WriteLine("PASS idle timing, repetition, priority and all four steps");
        grid.ClearSelection();batch.SelectedIndex=5;
        if(plot.Enabled)throw new Exception("Unexpected initial selection");
        grid.Rows[0].Selected=true;grid.Rows[3].Selected=true;
        exclude.Text="4";
        if(!plot.Enabled || !lots[3].Excluded || !plot.Text.Contains("(1)"))throw new Exception("Selected mode count");
        exclude.Text="9";
        if(plot.Enabled || scan.Enabled)throw new Exception("Invalid exclusion did not block");
        exclude.Clear();ShowRows("Error");
        if(plot.Enabled || visibleRows.Single().Number!=2)throw new Exception("Error tab");
        lots[1].ManualOnly=true;
        grid.Rows[0].Selected=true;
        if(!plot.Enabled)throw new Exception("Selected error not enabled");
        batch.SelectedIndex=4;
        if(plot.Enabled)throw new Exception("Automatic error enabled");
        includeErrors.Checked=true;
        if(!highlightErrors.Enabled || highlightErrors.Left<=includeErrors.Left)throw new Exception("Nested highlight");
        highlightErrors.Checked=true;
        Lock(true);
        if(highlightErrors.Enabled)throw new Exception("Busy highlight");
        Lock(false);
        if(!plot.Enabled)throw new Exception("All scope override not enabled");
        includeErrors.Checked=false;
        if(highlightErrors.Enabled || highlightErrors.Checked)throw new Exception("Highlight reset");
        if(plot.Enabled)throw new Exception("Override not cleared");
        ShowRows("Ready");
        if(visibleRows.Count!=2 || !plot.Enabled)throw new Exception("Ready tab");
        ShowRows("Incomplete");
        if(visibleRows.Single().Number!=3)throw new Exception("Incomplete tab");
        var sample=new object[49,46];sample[8,3]="TIMBER LAND";
        lots.Add(new Lot().Read((r,c)=>sample[r,c],48,45));
        Totals();ShowRows("Ready");
        if(timber.Text!="Highlight timberland (1)" || highlightErrors.Checked)throw new Exception("Highlight defaults");
        ClearScan();
        if(timber.Text!="Highlight timberland (0)")throw new Exception("Counter reset");
        Console.WriteLine("PASS timberland count across filters and reset");
        Console.WriteLine("PASS selected rows, exclusion controls and review tabs");
    }
    public void TestRecovery(object[,] data){
        var fake=new Checks.Fake();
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
            if(run.Verified==1 && !resumed)fake.IsQuiescent=false;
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
        var changed=((TestRange)((dynamic)sheets[81]).Range).Value2;
        changed[38,22]="Remarks";
        changed[42,22]="ERROR";
        var review=ProcessQueue(true,lots.Take(1).ToList(),1);
        while(!review.IsCompleted && clock.ElapsedMilliseconds<15000){
            System.Windows.Forms.Application.DoEvents();
            System.Threading.Thread.Sleep(10);
        }
        if(!review.IsCompleted || lots[0].Status!="Error" || fake.Commands.Count!=2)
            throw new Exception("Late error remark was not skipped");
        review.GetAwaiter().GetResult();
        Console.WriteLine("PASS error added after scan prevents submission");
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
            public void RemoveFirstLot(){items.RemoveRange(0,6);}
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
        int serial;
        public bool SingleOutline;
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
        public void SendCommand(string command){
            if(!command.StartsWith("TRY\r"))throw new Exception("Unexpected command: "+command);
            sides.Clear();
            Commands.Add(command);
            var p=command.Split('\r').Skip(2).TakeWhile(v=>v!="C").Select(s=>s.Split(',').Select(n=>double.Parse(n,System.Globalization.CultureInfo.InvariantCulture)).ToArray()).ToArray();
            for(int i=0;i<(Missing?p.Length-1:p.Length);i++){
                var edge=New("AcDbLine");
                edge.StartPoint=p[i];edge.EndPoint=p[(i+1)%p.Length];sides.Add(edge);
            }
            New("AcDbText").Layer="Labels";
            if(MixedLayers)sides[0].Layer="Other";
            var tick=New("AcDbLine");tick.StartPoint=new[]{1.0,2.0};tick.EndPoint=new[]{1.0,3.0};
            if(SingleOutline)Merge();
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
            rows[54].Status="Incomplete";
            var run=new PlotRun();
            run.Bind(rows,occupied);
            foreach(var l in rows.Take(50))run.Record(l);
            Assert(run.Verified==50 && run.Furthest==50,"first 50 plots");
            run.Start();
            var correction=PlotRun.Queue(rows,42,1).Single();
            run.Record(correction);
            Assert(correction.Number==42 && run.Verified==1 && run.Furthest==50,"single correction retains continuation");
            Assert(PlotRun.Queue(rows,run.Furthest+1,10).First().Number==51 && PlotRun.Queue(rows,51,10).Last().Number==61,"continue at 51, ten valid lots");
            Assert(PlotRun.Filter(rows,"Incomplete").Single().Number==55,"incomplete view");
            Assert(PlotRun.Queue(rows,1,int.MaxValue).Count==99,"all includes previous plots");
            var excluded=Selection.Exclusions("1, 3-5, 4, 80",100);
            Assert(excluded.SetEquals(new[]{1,3,4,5,80}),"exclude sheets and ranges");
            bool invalid=false;
            try{Selection.Exclusions("0-3",100);}catch(ArgumentException){invalid=true;}
            Assert(invalid,"invalid exclusions blocked");
            foreach(var row in rows)row.Excluded=excluded.Contains(row.Number);
            rows[56].Status="Error";
            Assert(PlotRun.Queue(rows,1,2).Select(l=>l.Number).SequenceEqual(new[]{2,6}),"skip exclusions before limit");
            Assert(PlotRun.Queue(rows,80,int.MaxValue,new HashSet<int>{7,3,55,57,2,80}).Select(l=>l.Number)
                .SequenceEqual(new[]{2,7}),"selected respects exclusions and validation, ignores start");
            Assert(PlotRun.Queue(rows,1,10,new HashSet<int>()).Count==0,"empty selection never plots all");
            Assert(PlotRun.Filter(rows,"Error").Single().Number==57 && rows[0].Csv().Contains("Excluded"),"review list and excluded CSV");
            Assert(Cad.ProgIds(new[]{"AutoCAD.Application.23","AutoCAD.Application.26.1","AutoCAD.Application.X"}).SequenceEqual(new[]{"AutoCAD.Application.26.1","AutoCAD.Application.23","AutoCAD.Application"}),"versioned registrations and generic fallback");
            var waiting=new Fake{IsQuiescent=false};
            bool blocked=false;
            try{probe.Attach(waiting);}catch(Exception ex){blocked=ex.Message.Contains("busy");}
            Assert(blocked && probe.Attached,"connected but busy");
            var data=Sample();
            var missing=Sample();
            missing[42,42]=",100";missing[45,42]=",";
            var incomplete=Read(missing);
            Assert(incomplete.Status=="Incomplete" && incomplete.Details.Contains("AP42") && incomplete.Csv().Contains("AP45"),"incomplete lot and CSV details");
            var remarks=Sample();
            remarks[38,22]=" REMARKS ";
            remarks[46,22]="Boundary ERROR found";
            Assert(Read(remarks).Status=="Error" && Read(remarks).Details.Contains("V46"),"remarks error anywhere below header");
            var both=(object[,])remarks.Clone();both[8,3]="Timberland";
            var approved=Read(both);approved.Set("Ready",approved.Details);
            var target=new Fake();var painter=new Cad();painter.Attach(target);
            painter.Plot(approved,null,new PlotOptions{HighlightErrors=true,TimberColor=3});
            Assert(Enumerable.Range(0,6).All(i=>((Fake.Entity)target.ModelSpace.Item(i)).TrueColor.ColorIndex==(i<4?1:256)),"red overrides green on flagged boundaries only");
            var flagged=Read(remarks);flagged.Number=2;
            var one=new[]{flagged};
            Assert(!PlotRun.Queue(one,1,10).Any() && !PlotRun.Queue(one,1,10,new HashSet<int>{1}).Any(),"no implicit error submission");
            Assert(PlotRun.Queue(one,1,10,new HashSet<int>{2}).Single()==flagged && flagged.DisplayDetails.Contains("explicitly selected"),"explicit error selection");
            foreach(int size in new[]{1,10,50,100,int.MaxValue})
                Assert(PlotRun.Queue(one,1,size,null,true).Single()==flagged,"include remarks scope "+size);
            Assert(!PlotRun.Queue(one,3,10,null,true).Any(),"include respects start");
            Assert(!PlotRun.Queue(one,1,10,new HashSet<int>(),true).Any(),"include respects selected rows");
            flagged.Set("Plotted","Verified");
            Assert(!flagged.Eligible && flagged.DisplayStatus=="Error","manual plot remains restricted");
            flagged.Excluded=true;
            Assert(!flagged.Selectable && !PlotRun.Queue(one,1,10,null,true).Any(),"exclusions override manual selection");
            remarks[43,42]=null;
            Assert(!Read(remarks).Selectable,"invalid flagged geometry blocked");
            Assert(Read(remarks).Status=="Error","remarks error takes priority");
            remarks[46,22]="";remarks[46,23]="error";
            Assert(Read(remarks).Status=="Incomplete","only inspect remarks column");
            var noCount=Sample();noCount[25,3]=null;
            Assert(Read(noCount).Status=="Incomplete","missing corner count");
            using(var view=new MainWindow())view.TestSelection();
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
            Assert(Read(damaged).Status=="Error","embedded command rejected");
            damaged[43,42]=null;
            Assert(Read(damaged).Status=="Incomplete","missing station");
            var cad=new Cad();var fake=new Fake();
            cad.Attach(fake);
            cad.Plot(valid,()=>true);
            Assert(valid.Status=="Ready" && fake.Commands.Count==0,"stop before submission");
            cad.Plot(valid);cad.Plot(Read(data));
            Assert(valid.Status=="Plotted" && fake.Commands.Count==1,"duplicate blocked");
            Assert(fake.ModelSpace.Count==6 && Enumerable.Range(0,6).All(i=>((Fake.Entity)fake.ModelSpace.Item(i)).Handle==(i+1).ToString("X")),"boundary and annotation handles unchanged");
            fake.ModelSpace.RemoveFirstLot();
            cad.BeginRun();cad.Plot(Read(data));
            Assert(fake.Commands.Count==2,"new run accepts corrected lot after manual deletion");
            data[7,3]=data[41,42]="102";
            data[42,42]="99.5,100";
            data[8,3]="TIMBER LAND";
            var next=Read(data);cad.Plot(next,null,new PlotOptions{TimberColor=3});
            Assert(Enumerable.Range(0,12).All(i=>((Fake.Entity)fake.ModelSpace.Item(i)).TrueColor.ColorIndex==(i>=6 && i<10?3:256)),"only new timber sides turn green");
            Assert(fake.Commands.Count==3 && next.Status=="Plotted","second lot on same drawing");
            data[7,3]=data[41,42]="103";fake.Missing=true;
            var failed=Read(data);
            bool stopped=false;
            try{cad.Plot(failed);}catch(Exception e){stopped=e.Message.Contains("3 of 4");}
            Assert(stopped && failed.Status=="Unverified","previous edges cannot mask missing edge");
            var separate=new Fake{Version="26.1"};
            cad.Attach(separate);
            cad.Plot(Read(data),null,new PlotOptions{TimberColor=6});
            Assert(separate.ModelSpace.Count==6 &&
                Enumerable.Range(0,4).All(i=>((Fake.Entity)separate.ModelSpace.Item(i)).TrueColor.ColorIndex==6),
                "other version, independent coloring without merging");
            var closed=new Fake{SingleOutline=true,Version="23.0"};
            cad.Attach(closed);cad.Plot(Read(data));
            Assert(closed.ModelSpace.Count==3 &&
                ((Fake.Entity)closed.ModelSpace.Item(2)).TrueColor.ColorIndex==256,"existing outline, highlighting off");
            var five=Sample();
            five[25,3]=5;five[46,42]="116,98";five[47,42]="C";
            var pentagon=new Fake();
            cad.Attach(pentagon);
            var fiveLot=Read(five);
            cad.Plot(fiveLot);
            Assert(pentagon.Commands.Count==1 && fiveLot.Status=="Plotted" && pentagon.ModelSpace.Count==7,"five sides and annotations preserved");
            var mixed=new Fake{MixedLayers=true};
            cad.Attach(mixed);cad.Plot(Read(data));
            Assert(((Fake.Entity)mixed.ModelSpace.Item(0)).Layer=="Other" && mixed.Commands.Count==1,"original boundary layers preserved");
            using(var form=new MainWindow())Assert(form.Controls.Count>20,"form initialization");
            return 0;
        }catch(Exception e){Console.WriteLine(e);return 1;}
    }
}
