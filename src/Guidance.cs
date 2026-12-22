using System;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

partial class MainWindow : IMessageFilter {
    Button openBook;
    Panel sidebar;
    Label hint;
    Control suggested;
    bool holdMessage;
    readonly Stopwatch idle=Stopwatch.StartNew();
    const int IdleDelay=5000;
    readonly Stopwatch glowTime=new Stopwatch();
    static double Glow(long ms){
        return (1-Math.Cos(2*Math.PI*(ms%2000)/2000.0))/2;
    }
    Point lastPointer;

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
               batch.DroppedDown || colors.DroppedDown){ResetHint();return;}
            CheckIdle(idle.ElapsedMilliseconds);
            int interval=suggested==null?100:40;
            if(clock.Interval!=interval)clock.Interval=interval;
            if(suggested!=null){
                var area=Rectangle.Inflate(suggested.Bounds,7,7);
                if(suggested.Left<324){
                    area.Offset(0,-sidebar.Top);
                    sidebar.Invalidate(area);
                }else Invalidate(area);
            }
        };
        Shown+=delegate{Application.AddMessageFilter(this);ResetHint();clock.Start();};
        Deactivate+=delegate{ResetHint();};
        Disposed+=delegate{Application.RemoveMessageFilter(this);clock.Dispose();};
    }

    void CheckIdle(long milliseconds){
        if(suggested==null && milliseconds>=IdleDelay && !holdMessage)Suggest();
    }

    public bool PreFilterMessage(ref Message m){
        if(ActiveForm!=this)return false;
        if(m.Msg==0x200){
            var point=Cursor.Position;
            if(point==lastPointer)return false;
            lastPointer=point;
        }else if(!(m.Msg>=0x201 && m.Msg<=0x20E) && m.Msg!=0x100 && m.Msg!=0x104)return false;
        ResetHint();
        return false;
    }

    void ResetHint(){
        idle.Restart();
        if(suggested==null)return;
        glowTime.Reset();
        suggested.Invalidate();suggested=null;
        hint.Hide();
        Invalidate();sidebar.Invalidate();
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
        glowTime.Restart();
        hint.Text=text;hint.Show();
        Invalidate();sidebar.Invalidate();
    }
}
