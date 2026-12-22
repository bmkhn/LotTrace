using System;
using System.Windows.Forms;
using System.Drawing;
using System.Linq;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Threading.Tasks;
using System.Globalization;

[assembly:System.Reflection.AssemblyTitle("LotTrace")]
[assembly:System.Reflection.AssemblyProduct("LotTrace")]
[assembly:System.Reflection.AssemblyDescription("LotTrace for Excel and AutoCAD")]
[assembly:System.Reflection.AssemblyVersion("0.8.1.0")]
[assembly:System.Reflection.AssemblyInformationalVersion("0.8.1-beta")]

partial class MainWindow:Form {
    readonly Color ink=Color.FromArgb(19,34,57), blue=Color.FromArgb(0,99,85),
        panel=Color.FromArgb(244,247,250), field=Color.White, line=Color.FromArgb(213,221,229),
        amber=Color.FromArgb(158,65,22), mint=Color.FromArgb(0,115,75);
    readonly Font heading=new Font("Segoe UI",12,FontStyle.Bold);
    ComboBox books,mode,batch,colors;
    CheckBox timber,includeErrors,highlightErrors;
    TextBox exclude;
    Button excludeRows;
    HashSet<int> exclusions=new HashSet<int>();
    bool exclusionValid=true;
    bool SelectedMode {get{return batch.Text=="Selected";}}
    bool listing;
    Button connect;
    string ConnectedText {get{return "Connected  /  AutoCAD "+cad.Version;}}
    NumericUpDown first,last,startAt;
    Button after,readyTab,errorTab,incompleteTab,allTab;
    List<Lot> visibleRows=new List<Lot>();
    readonly PlotRun run=new PlotRun();
    string tab="All";
    volatile bool cancel;
    Button scan,plot,export,pause,stop;
    Label selection,status,summary,drawing,cadState;
    Meter bar;
    DataGridView grid;
    readonly List<Control> inputs=new List<Control>();
    readonly ExcelSource excel=new ExcelSource();
    readonly Cad cad=new Cad();
    string[] names=new string[0];
    int[] chosen=new int[0];
    List<Lot> lots=new List<Lot>();
    Book source;
    bool busy,paused,scanned,readyToPlot,running;
    [STAThread] static void Main(){
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new MainWindow());
    }
    T Add<T>(T control,int x,int y,int w,int h,bool input=false) where T:Control {
        control.SetBounds(x,y,w,h);
        Controls.Add(control);
        if(input) inputs.Add(control);
        return control;
    }
    Label TextAt(string s,int x,int y,int w,bool bold=false){
        return Add(new Label{Text=s,AutoEllipsis=true,TextAlign=ContentAlignment.MiddleLeft,
            Font=bold?new Font(Font,FontStyle.Bold):Font},x,y,w,25);
    }
    Button Btn(string s,int x,int y,int w,EventHandler handler,bool primary=false,bool input=true){
        var b=Add(new Button{Text=s,FlatStyle=FlatStyle.Flat,BackColor=primary?blue:field,
            ForeColor=primary?Color.White:ink,Cursor=Cursors.Hand},x,y,w,33,input);
        b.FlatAppearance.BorderColor=primary?blue:Color.FromArgb(177,190,203);
        b.FlatAppearance.MouseOverBackColor=primary?Color.FromArgb(0,80,68):Color.FromArgb(229,241,240);
        b.EnabledChanged+=delegate {b.BackColor=b.Enabled?(primary?blue:field):panel;};
        b.Click+=handler; return b;
    }
    ComboBox Drop(int x,int y,int w,params string[] items){
        var box=Add(new ComboBox{FlatStyle=FlatStyle.Flat,BackColor=field,ForeColor=ink,DropDownStyle=ComboBoxStyle.DropDownList},x,y,w,29,true);
        box.DrawMode=DrawMode.OwnerDrawFixed;
        box.ItemHeight=21;
        box.DrawItem+=(s,e)=>{
            bool highlight=(e.State & DrawItemState.Selected)!=0 && (e.State & DrawItemState.ComboBoxEdit)==0;
            using(var brush=new SolidBrush(highlight?Color.FromArgb(214,239,235):field))e.Graphics.FillRectangle(brush,e.Bounds);
            var bounds=e.Bounds;bounds.X+=5;bounds.Width-=8;
            string value=e.Index>=0?box.Items[e.Index].ToString():(box.SelectedItem==null?"":box.SelectedItem.ToString());
            if(box==colors && e.Index>=0){
                using(var swatch=new SolidBrush(new[]{Color.Green,Color.Red,Color.Gold,Color.Cyan,Color.Blue,Color.Magenta}[e.Index]))
                    e.Graphics.FillRectangle(swatch,bounds.X+2,bounds.Y+4,27,14);
                if((e.State & DrawItemState.ComboBoxEdit)!=0)return;
                bounds.X+=33;bounds.Width-=33;
            }
            TextRenderer.DrawText(e.Graphics,value,Font,bounds,ink,
                TextFormatFlags.VerticalCenter|TextFormatFlags.SingleLine|TextFormatFlags.PathEllipsis|TextFormatFlags.NoPrefix);
        };
        box.Items.AddRange(items);
        if(items.Length>0) box.SelectedIndex=0;
        return box;
    }
    NumericUpDown PositionBox(int x){
        return Add(new NumericUpDown{Minimum=1,Maximum=1,Value=1,BackColor=field,ForeColor=ink,
            BorderStyle=BorderStyle.FixedSingle,TextAlign=HorizontalAlignment.Center},x,209,89,27,true);
    }
    void Band(int y,int h,Color color){
        var band=Add(new Panel{BackColor=color},0,y,ClientSize.Width,h);
        band.Anchor=AnchorStyles.Top|AnchorStyles.Left|AnchorStyles.Right;
        band.SendToBack();
    }
    protected override void OnPaint(PaintEventArgs e){
        base.OnPaint(e);
        var g=e.Graphics;
        g.SmoothingMode=System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        var p=new[]{new Point(26,17),new Point(50,13),new Point(45,33),new Point(21,37)};
        using(var pen=new Pen(Color.FromArgb(0,166,255),3))g.DrawPolygon(pen,p);
        for(int i=0;i<p.Length;i++)g.FillRectangle(i==2?Brushes.Gold:Brushes.MidnightBlue,p[i].X-3,p[i].Y-3,6,6);
    }
    internal MainWindow(){
        Text="LotTrace   |   v0.8.1 Beta";
        Icon=System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        DoubleBuffered=true;
        Font=new Font("Segoe UI",10); ForeColor=ink;
        BackColor=field;
        ClientSize=new Size(1080,642);
        MinimumSize=Size; StartPosition=FormStartPosition.CenterScreen;
        var brand=TextAt("LotTrace",64,9,112,true);brand.Height=36;brand.Font=new Font("Segoe UI",16,FontStyle.Bold);
        TextAt("v0.8.1 Beta",180,14,88).TextAlign=ContentAlignment.MiddleLeft;
        TextAt("Workbook",18,65,200,true).Font=heading;
        books=Drop(18,96,288);
        TextAt("Exclude sheets",18,246,100);
        exclude=Add(new TextBox{BackColor=field,ForeColor=ink,MaxLength=0},120,246,65,26,true);
        exclude.TextChanged+=delegate{ApplyExclusions();};
        books.DropDown+=delegate{RefreshDropdown();};
        books.SelectedIndexChanged+=async delegate{if(!busy && !listing) await LoadBook();};
        openBook=Btn("Open workbook...",18,132,170,async delegate{
            using(var d=new OpenFileDialog{Filter=ExcelSource.Filter})
                if(d.ShowDialog(this)==DialogResult.OK) await RefreshBooks(d.FileName);
        });
        TextAt("Worksheets",18,174,95);
        mode=Drop(120,173,186,"All worksheets","Range");
        TextAt("From",18,209,46); first=PositionBox(66);
        TextAt("To",171,209,32);last=PositionBox(217);
        selection=TextAt("Select a workbook to begin.",18,277,288);
        mode.SelectedIndexChanged+=delegate{SelectSheets();};
        first.ValueChanged+=delegate{SelectSheets();};
        last.ValueChanged+=delegate{SelectSheets();};
        TextAt("Drawing",18,317,240,true).Font=heading;
        cadState=TextAt("Not connected",18,345,288,true);
        drawing=TextAt("Uses the active AutoCAD tab",18,371,288);
        drawing.ForeColor=Color.SlateGray;
        connect=Btn("Connect to AutoCAD",18,400,197,async delegate{
            readyToPlot=false; Lock(true);cadState.Text="Checking...";
            try {
                var previous=cad.Document;
                drawing.Text=await Task.Run(()=>cad.Connect(ChooseSession));
                if(!Object.ReferenceEquals(previous,cad.Document))foreach(var row in lots.Where(l=>l.Status=="Plotted"))row.Set(row.ManualOnly?"Error":"Ready","Drawing changed");
                connect.Text="Reconnect";readyToPlot=true;cadState.Text=ConnectedText;cadState.ForeColor=mint;
                run.Bind(source==null?null:source.Handle,cad.Document);
                Totals();Info("Model space contains "+cad.ObjectCount+" objects. Existing geometry will remain in place.");
            }catch(Exception e){
                cadState.Text=cad.Attached?"Connected  /  Plotting blocked":"Connection not confirmed";
                cadState.ForeColor=amber;drawing.Text=cad.Target??"Check AutoCAD";
                Info(e.Message,true);
            }finally {Lock(false);}
        });
        TextAt("Plot settings",18,445,210,true).Font=heading;
        scan=Btn("Scan && validate",346,526,171,async delegate{await Run(false);});
        TextAt("Start at sheet",18,482,95);
        startAt=PositionBox(121);startAt.Top=482;startAt.Width=73;
        after=Btn("After last",202,478,104,delegate{
            var next=PlotRun.Queue(lots,run.Furthest+1,1,null,includeErrors.Checked).FirstOrDefault();
            if(next==null){Info("No valid worksheets remain in this selection.");return;}
            startAt.Value=next.Number;
            Info("Selected sheet #"+next.Number+" (lot "+next.Id+"). "+(readyToPlot?"Click Start plotting.":"Connect to AutoCAD first."));
        });
        TextAt("Plot scope",18,519,95);
        batch=Drop(120,518,186,"1","10","50","100","All","Selected");
        batch.SelectedIndex=4;
        plot=Btn("Start plotting",532,526,221,async delegate{await Run(true);},true);
        pause=Btn("Pause",768,526,137,delegate{TogglePause();},false,false);
        stop=Btn("Stop",920,526,138,delegate{cancel=true;paused=false;pause.Enabled=stop.Enabled=false;Info("Ending the run after current work...");},false,false);
        excludeRows=Btn("Exclude",192,242,114,delegate{
            var chosenRows=Highlighted();
            if(chosenRows.Count==0){Info("Select rows with Ctrl or Shift first.");return;}
            var updated=new HashSet<int>(exclusions);
            if(chosenRows.IsSubsetOf(updated))updated.ExceptWith(chosenRows);
            else updated.UnionWith(chosenRows);
            exclude.Text=String.Join(", ",updated.OrderBy(i=>i));
        });
        timber=Add(new CheckBox{Text="Highlight timberland",BackColor=panel},18,552,219,29,true);
        includeErrors=Add(new CheckBox{Text="Include error remarks",BackColor=timber.BackColor},18,581,285,29,true);
        includeErrors.CheckedChanged+=delegate{
            UpdateActions();
            SyncErrorOption();
            Info(includeErrors.Checked?"Valid lots flagged in Remarks are eligible in every plot scope. Review the confirmation before plotting.":"Remarks errors require explicit selection in Selected mode.");
        };
        highlightErrors=Add(new CheckBox{Text="Highlight errors",BackColor=timber.BackColor},46,610,149,29,true);
        highlightErrors.CheckedChanged+=delegate{
            if(highlightErrors.Checked)Info("Included Remarks errors use red boundaries, including timberland lots. This setting does not enable plotting.");
        };
        colors=Drop(241,552,65,"Green","Red","Yellow","Cyan","Blue","Magenta");
        colors.DropDownWidth=145;
        timber.CheckedChanged+=delegate{colors.Enabled=!busy && timber.Checked;};
        export=Btn("Export CSV",882,72,176,delegate{Export();});
        export.Anchor=AnchorStyles.Top|AnchorStyles.Right;
        allTab=Btn("All lots",346,71,106,delegate{ShowRows("All");},true,false);
        readyTab=Btn("Ready",454,71,122,delegate{ShowRows("Ready");},false,false);
        errorTab=Btn("Error",578,71,108,delegate{ShowRows("Error");},false,false);
        incompleteTab=Btn("Incomplete",688,71,164,delegate{ShowRows("Incomplete");},false,false);
        summary=TextAt("",702,570,356,true);
        grid=Add(new DataGridView{ReadOnly=true,AllowUserToAddRows=false,AllowUserToDeleteRows=false,
            RowHeadersVisible=false,BackgroundColor=field,BorderStyle=BorderStyle.None,
            MultiSelect=true,SelectionMode=DataGridViewSelectionMode.FullRowSelect,AutoGenerateColumns=false,VirtualMode=true,
            AllowUserToResizeRows=false},346,121,712,386);
        grid.Anchor=AnchorStyles.Top|AnchorStyles.Bottom|AnchorStyles.Left|AnchorStyles.Right;
        grid.EnableHeadersVisualStyles=false;
        grid.ColumnHeadersHeight=37;
        grid.ColumnHeadersDefaultCellStyle.BackColor=panel;
        grid.ColumnHeadersDefaultCellStyle.ForeColor=ink;
        grid.DefaultCellStyle.BackColor=field;
        grid.DefaultCellStyle.ForeColor=ink;
        grid.DefaultCellStyle.SelectionBackColor=Color.FromArgb(218,240,237);
        grid.DefaultCellStyle.SelectionForeColor=ink;
        grid.GridColor=line;
        grid.AlternatingRowsDefaultCellStyle.BackColor=Color.FromArgb(250,251,253);
        grid.RowTemplate.Height=38;
        foreach(var title in new[]{"#","Worksheet","Lot","Corners","Status","Details"})
            grid.Columns.Add(new DataGridViewTextBoxColumn{HeaderText=title,Width=new[]{52,125,84,85,129,220}[grid.Columns.Count],SortMode=DataGridViewColumnSortMode.NotSortable});
        grid.Columns[5].AutoSizeMode=DataGridViewAutoSizeColumnMode.Fill;
        batch.SelectedIndexChanged+=delegate{
            if(SelectedMode)Info("Ctrl-click individual rows or Shift-click a range. Selected ignores Start at sheet.");
            Lock(busy);
        };
        grid.SelectionChanged+=delegate{if(!busy)UpdateActions();};
        grid.CellDoubleClick+=(s,e)=>{
            if(busy || !scanned || e.RowIndex<0 || e.RowIndex>=visibleRows.Count)return;
            var row=visibleRows[e.RowIndex];
            if(!row.Allowed(includeErrors.Checked)){Info(row.DisplayDetails);return;}
            startAt.Value=row.Number;batch.SelectedIndex=0;
            Info("Selected only lot "+row.Id+" on worksheet "+row.Number+". Click Start plotting to confirm.");
        };
        grid.CellValueNeeded+=(s,e)=>{
            if(e.RowIndex>=visibleRows.Count)return;
            var l=visibleRows[e.RowIndex];e.Value=new object[]{l.Number,l.Sheet,l.Id,l.Corners,l.DisplayStatus,l.DisplayDetails}[e.ColumnIndex];
        };
        grid.CellPainting+=PaintStatus;
        bar=Add(new Meter{Maximum=1000},346,574,340,18);
        status=Add(new Label{Text="Choose an open workbook from the list or open a file. Double-click a valid row to select a single lot.",BackColor=field,Padding=new Padding(0,1,0,0)},346,599,712,43);
        bar.Anchor=status.Anchor=AnchorStyles.Left|AnchorStyles.Right|AnchorStyles.Bottom;
        FormClosing+=(s,e)=>{if(busy){e.Cancel=true;Info("Wait for the operation to finish before closing. Stop takes effect between lots.");}};
        StyleLayout();
        SetupHints();
        SelectSheets();
    }
    void TogglePause(){
        paused=!paused;pause.Text=paused?"Resume":"Pause";
        Info(paused?"Pausing after current work.":"Resuming...");
    }
    void Info(string message,bool urgent=false){ResetHint();holdMessage=urgent;status.Text=message;}
    HashSet<int> Highlighted(){
        return new HashSet<int>(grid.SelectedRows.Cast<DataGridViewRow>()
            .Where(row=>row.Index>=0 && row.Index<visibleRows.Count).Select(row=>visibleRows[row.Index].Number));
    }
    void ApplyExclusions(){
        try{
            exclusions=Selection.Exclusions(exclude.Text,names.Length);
            exclusionValid=true;exclude.ForeColor=ink;
            foreach(var row in lots)row.Excluded=exclusions.Contains(row.Number);
            Totals();UpdateActions();
            Info(exclusions.Count+" worksheet(s) excluded. Edit the Exclude sheets field to change the list.");
        }catch(ArgumentException e){
            exclusionValid=false;exclude.ForeColor=amber;UpdateActions();Info(e.Message,true);
        }
    }
    void UpdateActions(){
        var highlighted=Highlighted();
        excludeRows.Text=highlighted.Count>0 && highlighted.IsSubsetOf(exclusions)?"Include":"Exclude";
        excludeRows.Enabled=!busy && scanned && exclusionValid && highlighted.Count>0 && tab=="All";
        scan.Enabled=!busy && exclusionValid && chosen.Length>0;
        startAt.Enabled=!busy && !SelectedMode && chosen.Length>0;
        after.Enabled=!busy && !SelectedMode && scanned && exclusionValid && tab=="All" && run.Furthest>0 &&
            run.Furthest+1>=startAt.Minimum && run.Furthest<startAt.Maximum;
        plot.Enabled=!busy && readyToPlot && scanned && exclusionValid &&
            (SelectedMode ? visibleRows.Any(l=>l.Selectable && highlighted.Contains(l.Number)) :
                visibleRows.Any(l=>l.Allowed(includeErrors.Checked)));
        export.Enabled=!busy && exclusionValid && visibleRows.Count>0;
        plot.Text=SelectedMode?"Plot selected ("+visibleRows.Count(l=>l.Selectable && highlighted.Contains(l.Number))+")":"Start plotting";
    }
    void Lock(bool on){
        ResetHint();
        busy=on;
        foreach(var input in inputs)input.Enabled=!on;
        first.Enabled=last.Enabled=!on && names.Length>0 && mode.SelectedIndex==1;
        first.Visible=last.Visible=mode.SelectedIndex==1;
        selection.Top=mode.SelectedIndex==1?277:207;
        foreach(Control c in Controls)if(c is Label && (c.Text=="From" || c.Text=="To"))c.Visible=mode.SelectedIndex==1;
        SyncErrorOption();
        colors.Enabled=!on && timber.Checked;
        exclude.Enabled=!on && names.Length>0;
        after.Text=run.Furthest==0?"After last":"After #"+run.Furthest;
        UpdateActions();
        stop.Enabled=pause.Enabled=running;
        pause.Text="Pause";
        export.Text=tab=="All"?"Export CSV":"Export "+tab+" CSV";
    }
    void ClearScan(){
        scanned=false;grid.RowCount=0;lots.Clear();bar.Value=0;
        ShowRows("All");summary.Text="Scan to preview lots and missing details.";
    }
    void SelectSheets(){
        ClearScan();chosen=new int[0];
        selection.ForeColor=ink;
        if(names.Length==0) selection.Text="Select a workbook to begin.";
        else try {
            chosen=Selection.Range(names.Length,mode.SelectedIndex==0?1:(int)first.Value,
                mode.SelectedIndex==0?names.Length:(int)last.Value);
            startAt.Minimum=1;startAt.Maximum=chosen.Last()+1;
            startAt.Minimum=chosen.First()+1;startAt.Value=startAt.Minimum;
            selection.Text=String.Format("{0:N0} of {1:N0} selected    |    {2}   -   {3}",chosen.Length,names.Length,names[chosen.First()],names[chosen.Last()]);
        } catch(Exception e){selection.ForeColor=amber;selection.Text=e.Message;}
        Lock(busy);
    }
    int ChooseSession(string[] labels){
        if(InvokeRequired)return (int)Invoke(new Func<string[],int>(ChooseSession),new object[]{labels});
        using(var picker=new Form{Text="Select AutoCAD session",StartPosition=FormStartPosition.CenterParent,ClientSize=new Size(470,100)}){
            var list=new ComboBox{Left=15,Top=15,Width=440,DropDownStyle=ComboBoxStyle.DropDownList};
            list.Items.AddRange(labels);list.SelectedIndex=0;
            var ok=new Button{Text="Connect",Left=340,Top=55,Width=115,DialogResult=DialogResult.OK};
            picker.Controls.AddRange(new Control[]{list,ok});picker.AcceptButton=ok;
            return picker.ShowDialog(this)==DialogResult.OK?list.SelectedIndex:-1;
        }
    }
    void RefreshDropdown(){
        if(busy || listing)return;
        listing=true;
        try {
            var list=excel.Refresh(null);
            int index=list.FindIndex(b=>source!=null && Object.ReferenceEquals(b.Handle,source.Handle));
            books.BeginUpdate();
            try{
                books.Items.Clear();books.Items.AddRange(list.ToArray());books.SelectedIndex=index;
            }finally{books.EndUpdate();}
            if(index<0 && source!=null){
                names=new string[0];source=null;SelectSheets();
            }
            if(list.Count==0)Info("No visible Excel workbooks. Open a workbook first.");
            else if(index<0)Info("Choose a workbook to load its worksheets.");
        }catch(Exception e){Info(e.Message,true);}
        finally{listing=false;}
    }
    async Task RefreshBooks(string file){
        string prefer=file??(source==null?"":source.Path);
        Lock(true);Info("Reading open workbooks...");
        exclude.Clear();books.Items.Clear();names=new string[0];source=null;SelectSheets();
        try {
            var list=await Task.Run(()=>excel.Refresh(file));
            books.Items.AddRange(list.ToArray());
            int index=list.FindIndex(b=>String.Equals(b.Path,prefer,StringComparison.OrdinalIgnoreCase));
            if(index<0 && file!=null)throw new Exception("File opened under another path. Select the workbook from the list.");
            if(list.Count==0)throw new Exception("No visible workbooks found.");
            books.SelectedIndex=Math.Max(0,index);
        } catch(Exception e){Info(e.Message,true);return;}
        finally {Lock(false);}
        await LoadBook();
    }
    async Task LoadBook(){
        Lock(true); includeErrors.Checked=false;exclude.Clear();source=books.SelectedItem as Book;names=new string[0];SelectSheets();
        run.Bind(source==null?null:source.Handle,cad.Document);
        mode.SelectedIndex=0;
        try{
            if(source==null)return;
            Info("Indexing worksheet names...");
            names=await Task.Run(()=>ExcelSource.Names(source,(i,n)=>BeginInvoke((Action)(()=>Info("Indexing "+i+" / "+n)))));
            first.Maximum=last.Maximum=Math.Max(1,names.Length);
            first.Value=1; last.Value=last.Maximum;
            Info("Range uses worksheet positions starting at 1. Hidden worksheets are included.");
        }catch(Exception e){Info(e.Message,true);}
        finally{SelectSheets();Lock(false);}
    }
    void ShowRows(string view){
        tab=view;
        if(tab=="Error")Info("Use Selected for individual rows or enable Include error remarks for any scope. Invalid geometry stays blocked.");
        foreach(var t in new[]{allTab,readyTab,errorTab,incompleteTab})t.Invalidate();
        grid.RowCount=0;
        Totals();grid.ClearSelection();UpdateActions();
    }
    void Totals(){
        timber.Text="Highlight timberland ("+lots.Count(l=>l.Timberland)+")";
        visibleRows=PlotRun.Filter(lots,tab);
        readyTab.Text="Ready ("+lots.Count(l=>l.DisplayStatus=="Ready")+")";
        errorTab.Text="Error ("+lots.Count(l=>l.DisplayStatus=="Error" || l.Status=="Unverified")+")";
        incompleteTab.Text="Incomplete ("+lots.Count(l=>l.Status=="Incomplete")+")";
        allTab.Text="All ("+lots.Count+")";
        summary.Text="Run  "+run.Verified+"     Verified   "+lots.Count(l=>l.Status=="Plotted")+
            "     Excluded   "+lots.Count(l=>l.Excluded);
        grid.RowCount=visibleRows.Count;grid.Invalidate();
        export.Text=tab=="All"?"Export CSV":"Export "+tab+" CSV";
    }
    async Task Run(bool send){
        if(!exclusionValid)return;
        if(!send) ClearScan();
        int limit=batch.Text=="All" || SelectedMode?int.MaxValue:int.Parse(batch.Text);
        var queue=PlotRun.Queue(visibleRows,(int)startAt.Value,limit,SelectedMode?Highlighted():null,includeErrors.Checked);
        int total=send?queue.Count:chosen.Length;
        if(send){
            if(SelectedMode && total==0){Info("Select eligible rows in All first.");return;}
            if(total==0){Info("No valid lots at or after this sheet. Choose an earlier starting sheet.");return;}
            if(!SelectedMode && limit==1 && queue[0].Number!=(int)startAt.Value){Info("This worksheet is skipped. Select a valid worksheet for a single lot.");return;}
            string prompt="Plot "+total+" lot(s) in "+drawing.Text+"?\r\nFirst: #"+queue[0].Number+"  Lot "+queue[0].Id+
                "     Last: #"+queue.Last().Number+"  Lot "+queue.Last().Id+
                "\r\n\r\nPreviously plotted lots are included. Existing geometry will not be removed. Delete unwanted copies before proceeding.\r\n\r\nKeep AutoCAD and Excel idle until the run ends.";
            var warnings=queue.Where(l=>l.ManualOnly).ToArray();
            if(warnings.Length>0)
                prompt="WARNING: "+warnings.Length+" lot(s) in this run marked ERROR in Remarks.\r\nLots: "+
                    String.Join(", ",warnings.Take(12).Select(l=>l.Id))+(warnings.Length>12?" ...":"")+"\r\n\r\n"+prompt;
            if(MessageBox.Show(prompt,Text,MessageBoxButtons.OKCancel,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.OK)return;
            run.Start();Totals();
        }
        await ProcessQueue(send,queue,total,new HashSet<Lot>(queue.Where(l=>(SelectedMode || includeErrors.Checked) && l.ManualOnly)));
    }
    async Task ProcessQueue(bool send,List<Lot> queue,int total,HashSet<Lot> approved=null){
        var options=new PlotOptions{HighlightErrors=includeErrors.Checked && highlightErrors.Checked,TimberColor=timber.Checked?new[]{3,1,2,4,5,6}[colors.SelectedIndex]:0};
        running=true;paused=cancel=false;Lock(true);bar.Value=0;
        var ids=new HashSet<string>();
        int done=0;
        var timer=Stopwatch.StartNew();
        bool starting=send;
        int retries=0;
        try{
            while(done<total && !cancel){
                if(paused){
                    timer.Stop();Info("Paused at "+done+" / "+total);
                    while(paused&&!cancel)await Task.Delay(150);
                    timer.Start();continue;
                }
                if(!send){
                    int start=done,end=Math.Min(total,done+20);
                    var chunk=await Task.Run(()=>{
                        var result=new List<Lot>();
                        for(int k=start;k<end;k++){
                            int index=chosen[k];
                            var lot=ExcelSource.Read(source,index,names[index]);
                            lot.Excluded=exclusions.Contains(lot.Number);
                            if(lot.Selectable && !ids.Add(lot.Id)){lot.ManualOnly=false;lot.Set("Error","Duplicate lot number in selection");}
                            result.Add(lot);
                        }
                        return result;
                    });
                    lots.AddRange(chunk);done=end;
                }else{
                    Lot lot=queue[done];
                    startAt.Value=lot.Number;
                    Info("Checking and plotting lot "+lot.Id+"   ("+(done+1)+" / "+total+")");
                    Lot attempted=null;
                    bool retryPending=false;
                    try{
                        if(starting){
                            await Task.Run(()=>cad.BeginRun());
                            starting=false;
                            if(cancel || paused)continue;
                        }
                        await Task.Run(()=>{
                            var fresh=ExcelSource.Read(source,lot.Number-1,lot.Sheet);
                            if(approved!=null && approved.Contains(lot) && fresh.ManualOnly && fresh.RemarkCell==lot.RemarkCell)
                                fresh.Set("Ready",fresh.Details);
                            if(fresh.Status=="Error" || fresh.Status=="Incomplete"){
                                attempted=fresh;
                                return;
                            }
                            if(fresh.Status!="Ready" || fresh.Id!=lot.Id || fresh.Timberland!=lot.Timberland || !fresh.Pairs.SequenceEqual(lot.Pairs)) throw new Exception("Excel data changed for "+lot.Sheet+". Scan again.");
                            if(cancel)return;
                            attempted=fresh;
                            cad.Plot(fresh,()=>cancel,options);
                        });
                    }catch(Exception error){
                        if(!Cad.CanRetry(error,attempted))throw;
                        retryPending=true;
                    }finally{
                        if(attempted!=null && attempted.Status!="Ready"){
                            lot.ManualOnly=attempted.ManualOnly;
                            lot.RemarkCell=attempted.RemarkCell;
                            lot.Set(attempted.Status,attempted.Details);
                            run.Record(lot);
                        }
                    }
                    if(retryPending){
                        if(cancel)break;
                        timer.Stop();
                        string at="sheet #"+lot.Number+" (lot "+lot.Id+")";
                        cadState.ForeColor=amber;
                        if(++retries<=4 && !paused){
                            cadState.Text="Waiting for application";
                            Info("Waiting to submit "+at+". Retrying shortly...");
                            await Task.Delay(250);
                        }else{
                            paused=true;pause.Text="Resume";retries=0;
                            cadState.Text="Paused before #"+lot.Number;
                            Info("Paused before "+at+". Return AutoCAD to the command prompt, finish any Excel edit, then click Resume.");
                            while(paused && !cancel)await Task.Delay(100);
                        }
                        cadState.Text=ConnectedText;cadState.ForeColor=mint;
                        timer.Start();
                        continue;
                    }
                    if(attempted==null || attempted.Status=="Ready")break;
                    retries=0;
                    done++;
                }
                Totals();bar.Value=(int)(1000.0*done/total);
                var eta=TimeSpan.FromSeconds(timer.Elapsed.TotalSeconds*(total-done)/done);
                Info((send?"Plotting":"Scanning")+"   "+done+" / "+total+"     Estimated time left: "+eta.ToString(@"d\.hh\:mm\:ss"));
                if(send && done<total)await Task.Delay(650);
            }
            if(!send){scanned=done==total;grid.ClearSelection();}
            else if(done>0){
                int next=queue[done-1].Number+1;
                var nextRow=lots.FirstOrDefault(l=>l.Number>=next && l.Allowed(includeErrors.Checked));
                if(nextRow!=null)startAt.Value=nextRow.Number;
                else startAt.Value=queue[done-1].Number;
            }
            Info((cancel?"Stopped":"Finished")+"   "+done+" / "+total+
                (send?"    Highest verified sheet #"+run.Furthest+". Review the start sheet before a new run.":"    "+(scanned?"Review results before plotting.":"Scan again for the complete selection.")));
        }catch(Exception e){
            if(send && done<queue.Count){
                var current=queue[done];
                if(current.Status=="Unverified")current.Details=e.Message+" Check F2.";
                readyToPlot=false;cadState.Text="Reconnect before continuing";cadState.ForeColor=amber;
                if(current.Status=="Unverified"){
                    scanned=false;
                    Info("Sheet #"+current.Number+" may already be drawn. Inspect AutoCAD and F2 before rescanning. "+e.Message,true);
                    return;
                }

            }
            Info("Stopped. "+e.Message,true);
        }finally {running=false;Totals();grid.ClearSelection();Lock(false);}
    }
    void Export(){
        using(var d=new SaveFileDialog{Filter="CSV report (*.csv)|*.csv",FileName=("LotTrace-"+tab+"-")+DateTime.Now.ToString("yyyyMMdd-HHmmss")+".csv"}){
            if(d.ShowDialog()!=DialogResult.OK)return;
            try{
                if(!Path.GetExtension(d.FileName).Equals(".csv",StringComparison.OrdinalIgnoreCase))throw new Exception("Choose a CSV filename.");
                File.WriteAllLines(d.FileName,new[]{"Position,Worksheet,Lot,Corners,Status,Details"}.Concat(visibleRows.Select(l=>l.Csv())),new System.Text.UTF8Encoding(true));
                Info("Report saved to "+d.FileName);
            }catch(Exception e){Info(e.Message,true);}
        }
    }
}
