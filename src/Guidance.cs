using System;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

partial class MainWindow {
    Button openBook;
    Panel sidebar;
    Label hint;
    Control suggested;
    bool holdMessage;
    readonly Stopwatch idle=Stopwatch.StartNew();
    const int IdleDelay=5000;
    bool pulseOn;
    int stage=-1;
    static bool PulseOn(long elapsed){return (elapsed/1000)%2==0;}

    void SyncErrorOption(){
        if(!includeErrors.Checked)highlightErrors.Checked=false;
        highlightErrors.Enabled=!busy && includeErrors.Checked;
        sidebar.Invalidate();
    }

    void SetupHints(){
        hint=Add(new Label{Visible=false,BackColor=Color.FromArgb(224,246,239),
            ForeColor=blue,Padding=new Padding(10,0,4,0),TextAlign=ContentAlignment.MiddleLeft},
            status.Left,status.Top,status.Width,status.Height-5);
        hint.Anchor=status.Anchor;
        hint.BringToFront();
        Paint+=(s,e)=>DrawHint(e.Graphics,0);
        var clock=new Timer{Interval=100};
        clock.Tick+=delegate{
            if(busy || ActiveForm!=this || !Enabled || books.DroppedDown || mode.DroppedDown ||
               batch.DroppedDown || colors.DroppedDown){HideHint();return;}
            int next=names.Length==0?1:!scanned?2:!readyToPlot?3:SelectedMode && !plot.Enabled?4:5;
            if(stage!=next){stage=next;ResetHint();}
            CheckIdle(idle.ElapsedMilliseconds);
        };
        Shown+=delegate{ResetHint();clock.Start();};
        Deactivate+=delegate{HideHint();};
        Disposed+=delegate{clock.Dispose();};
    }

    void CheckIdle(long milliseconds){
        if(milliseconds<IdleDelay || busy || holdMessage || !exclusionValid)return;
        if(suggested==null)Suggest();
        bool on=PulseOn(milliseconds-IdleDelay);
        if(suggested==null || pulseOn==on)return;
        pulseOn=on;
        RefreshTarget();
    }

    void RefreshTarget(){
        suggested.Invalidate();
        var area=Rectangle.Inflate(suggested.Bounds,8,8);
        if(suggested.Left<324){
            area.Offset(0,-sidebar.Top);
            sidebar.Invalidate(area);
        }else Invalidate(area);
    }

    void ResetHint(){
        idle.Restart();
        HideHint();
    }

    void HideHint(){
        if(suggested==null)return;
        pulseOn=false;
        RefreshTarget();
        suggested=null;
        hint.Hide();
    }

    void Suggest(){
        if(busy || holdMessage || !exclusionValid)return;
        if(names.Length==0)Guide(openBook,"Step 1 of 4   Open a workbook or choose one from the list.");
        else if(chosen.Length==0)Guide(first,"Step 2 of 4   Check the first and last worksheet positions.");
        else if(!scanned)Guide(scan,"Step 2 of 4   Scan and validate the selected worksheets to review your lots.");
        else if(!visibleRows.Any(l=>SelectedMode?l.Selectable:l.Allowed(includeErrors.Checked)))
            Guide(tab!="All"?allTab:export,tab!="All"?"No eligible lots here. Review all lots.":"Review the scan results and export a report before correcting the workbook.");
        else if(!readyToPlot)Guide(connect,"Step 3 of 4   Activate the target drawing in AutoCAD, then connect.");
        else if(SelectedMode && !plot.Enabled)Guide(grid,"Step 4 of 4   Select eligible rows with Ctrl or Shift.");
        else if(!SelectedMode && !visibleRows.Any(l=>l.Number>=startAt.Value && l.Allowed(includeErrors.Checked)))
            Guide(startAt,"Step 4 of 4   Choose an earlier eligible starting sheet.");
        else if(!SelectedMode && batch.Text=="1" && !visibleRows.Any(l=>l.Number==startAt.Value && l.Allowed(includeErrors.Checked)))
            Guide(startAt,"Step 4 of 4   Choose an eligible sheet for the single lot.");
        else if(visibleRows.Any(l=>l.Status=="Plotted"))
            Guide(export,"Review verified lots or export a report. Check the scope before plotting again.");
        else if(plot.Enabled)Guide(plot,"Step 4 of 4   Check the drawing and plot scope, then confirm the lots to plot.");
    }

    void Guide(Control target,string text){
        if(!target.Enabled)return;
        suggested=target;target.Invalidate();
        pulseOn=true;
        hint.Text=text;hint.Show();
        Invalidate();sidebar.Invalidate();
    }
}
