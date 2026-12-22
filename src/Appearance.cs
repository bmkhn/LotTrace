using System;
using System.Drawing;
using System.Windows.Forms;

partial class MainWindow {
    sealed class Meter:Control {
        public int Maximum=1000;
        int amount;
        public int Value {get{return amount;} set{amount=value;Invalidate();}}
        public Meter(){DoubleBuffered=true;}
        protected override void OnPaint(PaintEventArgs e){
            var g=e.Graphics;
            g.Clear(Color.FromArgb(228,234,239));
            int width=Width*amount/Maximum;
            using(var fill=new SolidBrush(Color.FromArgb(0,104,89)))g.FillRectangle(fill,0,0,width,Height);
            string label=(100*amount/Maximum)+"%";
            using(var format=new StringFormat{Alignment=StringAlignment.Center,LineAlignment=StringAlignment.Center}){
                g.DrawString(label,Font,Brushes.MidnightBlue,ClientRectangle,format);
                g.SetClip(new Rectangle(0,0,width,Height));
                g.DrawString(label,Font,Brushes.White,ClientRectangle,format);
            }
        }
    }
    static void ActionIcon(Button b,string symbol){
        var icon=new Bitmap(23,22);
        using(var g=Graphics.FromImage(icon))
        using(var font=new Font("Segoe MDL2 Assets",11))
        using(var brush=new SolidBrush(b.ForeColor))
            g.DrawString(symbol,font,brush,0,1);
        b.Image=icon;
        b.TextImageRelation=TextImageRelation.ImageBeforeText;
        b.Disposed+=delegate{icon.Dispose();};
    }
    void StyleLayout(){
        var side=Add(new Panel{BackColor=panel},0,54,324,ClientSize.Height-54);
        side.Anchor=AnchorStyles.Top|AnchorStyles.Bottom|AnchorStyles.Left;
        sidebar=side;
        side.SendToBack();
        side.Paint+=(s,e)=>{
            DrawHint(e.Graphics,side.Top);
            int yMid=highlightErrors.Top-side.Top+highlightErrors.Height/2;
            using(var branch=new Pen(highlightErrors.Enabled?blue:Color.Silver,2)){
                e.Graphics.DrawLines(branch,new[]{new Point(24,includeErrors.Bottom-side.Top),new Point(24,yMid),new Point(40,yMid)});
            }
            e.Graphics.FillRectangle(highlightErrors.Enabled?Brushes.Red:Brushes.LightGray,201,yMid-6,12,12);
            using(var pen=new Pen(line)){
                e.Graphics.DrawLine(pen,323,0,323,side.Height);
                foreach(int y in new[]{254,385})e.Graphics.DrawLine(pen,18,y,306,y);
            }
        };
        Band(53,1,line);
        foreach(Control c in Controls)if(c is Label && c.Left<324 && c.Top>54)c.BackColor=panel;
        summary.Anchor=AnchorStyles.Bottom|AnchorStyles.Right;
        summary.TextAlign=ContentAlignment.MiddleRight;
        status.ForeColor=Color.FromArgb(67,82,103);
        grid.ColumnHeadersDefaultCellStyle.Font=new Font(Font,FontStyle.Bold);
        grid.ColumnHeadersDefaultCellStyle.SelectionBackColor=panel;
        grid.ColumnHeadersDefaultCellStyle.SelectionForeColor=ink;
        ActionIcon(scan,"\uE721");
        ActionIcon(plot,"\uE768");
        ActionIcon(pause,"\uE769");
        ActionIcon(stop,"\uE71A");
        ActionIcon(connect,"\uE703");
        foreach(Control control in Controls)
            if(control is Button && control.Text=="Open workbook...")ActionIcon((Button)control,"\uE8E5");
        grid.DefaultCellStyle.Padding=new Padding(6,0,0,0);
        grid.CellBorderStyle=DataGridViewCellBorderStyle.SingleHorizontal;
        grid.ColumnHeadersBorderStyle=DataGridViewHeaderBorderStyle.Single;
        grid.BorderStyle=BorderStyle.FixedSingle;
        foreach(var button in new[]{scan,plot,pause,stop}){
            button.Anchor=AnchorStyles.Left|AnchorStyles.Bottom;
            button.Height=38;
        }
        plot.Font=new Font(Font,FontStyle.Bold);
        foreach(var button in new[]{allTab,readyTab,errorTab,incompleteTab}){
            button.FlatAppearance.BorderSize=0;
            button.BackColor=field;button.ForeColor=ink;
            button.Height=40;
            button.Paint+=(s,e)=>{
                bool selected=button==(tab=="All"?allTab:tab=="Ready"?readyTab:tab=="Error"?errorTab:incompleteTab);
                using(var brush=new SolidBrush(selected?blue:line))
                    e.Graphics.FillRectangle(brush,0,button.Height-(selected?4:1),button.Width,selected?4:1);
            };
        }
        Resize+=delegate{AlignActions();};
        AlignActions();
    }
    void AlignActions(){
        int unit=(ClientSize.Width-368-45)/10;
        scan.Width=unit*2+38;
        plot.Left=scan.Right+15;plot.Width=unit*4-38;
        pause.Left=plot.Right+15;pause.Width=unit*2;
        stop.Left=pause.Right+15;stop.Width=ClientSize.Width-22-stop.Left;
    }
    void PaintStatus(object sender,DataGridViewCellPaintingEventArgs e){
        if(e.ColumnIndex!=4 || e.RowIndex<0 || e.RowIndex>=visibleRows.Count)return;
        string value=visibleRows[e.RowIndex].DisplayStatus;
        Color bg,fg;
        string symbol;
        switch(value){
            case "Plotted": bg=Color.FromArgb(212,245,224);fg=Color.FromArgb(15,100,54);symbol="\u2713";break;
            case "Ready": bg=Color.FromArgb(218,234,255);fg=Color.FromArgb(25,76,158);symbol="\u25c7";break;
            case "Incomplete": bg=Color.FromArgb(255,239,198);fg=Color.FromArgb(130,74,0);symbol="\u26a0";break;
            case "Excluded": bg=line;fg=ink;symbol="\u2212";break;
            default: bg=Color.FromArgb(255,223,221);fg=Color.FromArgb(159,37,30);symbol="!";break;
        }
        e.PaintBackground(e.ClipBounds,true);
        var rect=Rectangle.Inflate(e.CellBounds,-6,-6);
        using(var fill=new SolidBrush(bg))e.Graphics.FillRectangle(fill,rect);
        TextRenderer.DrawText(e.Graphics,symbol+"  "+value,Font,rect,fg,
            TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter|TextFormatFlags.SingleLine);
        e.Handled=true;
    }
}
