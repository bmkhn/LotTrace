using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

partial class MainWindow {
    // Keep native dropdown interaction and replace only the arrow artwork.
    sealed class FieldDropDown:ComboBox {
        protected override void WndProc(ref Message m){
            const int PaintMessage=0xF,PrintClient=0x318,PrintWindow=0x317;
            base.WndProc(ref m);
            bool print=m.Msg==PrintClient || m.Msg==PrintWindow;
            if((m.Msg!=PaintMessage && !print) || !IsHandleCreated)return;
            using(var g=print?Graphics.FromHdc(m.WParam):CreateGraphics()){
                int width=SystemInformation.VerticalScrollBarWidth+4;
                int x=Width-width/2-2,y=Height/2;
                g.FillRectangle(Brushes.White,Width-width,0,width,Height);
                g.SmoothingMode=SmoothingMode.AntiAlias;
                Color color=!Enabled?Color.FromArgb(168,181,194):
                    ContainsFocus?Color.FromArgb(0,99,85):Color.FromArgb(63,83,104);
                using(var pen=new Pen(color,1.8f){StartCap=LineCap.Round,EndCap=LineCap.Round,LineJoin=LineJoin.Round}){
                    int d=DroppedDown?-2:2;
                    g.DrawLines(pen,new[]{new Point(x-4,y-d),new Point(x,y+d),new Point(x+4,y-d)});
                }
            }
        }
        protected override void OnDropDown(System.EventArgs e){base.OnDropDown(e);Invalidate();}
        protected override void OnDropDownClosed(System.EventArgs e){base.OnDropDownClosed(e);Invalidate();}
    }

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
