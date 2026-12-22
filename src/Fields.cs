using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

partial class MainWindow {
    void StyleField(Control input){
        var bounds=input.Bounds;
        bounds.Height=28;
        var number=input as NumericUpDown;
        var text=input as TextBox;
        if(number!=null)number.BorderStyle=BorderStyle.None;
        if(text!=null)text.BorderStyle=BorderStyle.None;
        if(input is ComboBox){
            input.Left+=2;
            input.Width-=4;
            using(var clip=Rounded(Rectangle.Inflate(input.ClientRectangle,-2,-2),4))
                input.Region=new Region(clip);
        }else{
            input.Left+=5;
            input.Width-=10;
        }
        input.Top=bounds.Top+(bounds.Height-input.Height)/2;
        bounds.Offset(0,-sidebar.Top);
        input.VisibleChanged+=delegate{sidebar.Invalidate(bounds);};
        input.EnabledChanged+=delegate{sidebar.Invalidate(bounds);};
        input.Enter+=delegate{sidebar.Invalidate(bounds);};
        input.Leave+=delegate{sidebar.Invalidate(bounds);};
        sidebar.Paint+=(s,e)=>{
            if(!input.Visible)return;
            var g=e.Graphics;
            var state=g.Save();
            g.SmoothingMode=SmoothingMode.AntiAlias;
            using(var shape=Rounded(new Rectangle(bounds.X,bounds.Y,bounds.Width-1,bounds.Height-1),7))
            using(var pen=new Pen(input.ContainsFocus?blue:Color.FromArgb(155,173,194))){
                g.FillPath(Brushes.White,shape);
                g.DrawPath(pen,shape);
            }
            g.Restore(state);
        };
    }
}
