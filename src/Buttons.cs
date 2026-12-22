using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

partial class MainWindow {
    static GraphicsPath Rounded(Rectangle r,int radius){
        int d=2*radius;
        var path=new GraphicsPath();
        path.AddArc(r.Left,r.Top,d,d,180,90);
        path.AddArc(r.Right-d,r.Top,d,d,270,90);
        path.AddArc(r.Right-d,r.Bottom-d,d,d,0,90);
        path.AddArc(r.Left,r.Bottom-d,d,d,90,90);
        path.CloseFigure();
        return path;
    }

    void StyleButton(Button b,string glyph=null){
        bool hover=false,down=false;
        b.MouseEnter+=delegate{hover=true;b.Invalidate();};
        b.MouseLeave+=delegate{hover=down=false;b.Invalidate();};
        b.MouseDown+=(s,e)=>{down=e.Button==MouseButtons.Left;b.Invalidate();};
        b.MouseUp+=delegate{down=false;b.Invalidate();};
        b.Paint+=(s,e)=>{
            bool guide=pulseOn && b==suggested;
            bool filled=guide || (b==plot && b.Enabled && b!=suggested);
            var bg=filled?blue:b==suggested?field:b.BackColor;
            if(b!=suggested && hover && b.Enabled)bg=down?ControlPaint.Dark(b.FlatAppearance.MouseOverBackColor,0.1f):b.FlatAppearance.MouseOverBackColor;
            var fg=filled?Color.White:b.Enabled?ink:Color.FromArgb(99,114,133);
            var g=e.Graphics;
            g.Clear(guide?Color.FromArgb(195,239,224):b.Left<324?panel:field);
            g.SmoothingMode=SmoothingMode.AntiAlias;
            using(var outline=Rounded(new Rectangle(0,0,b.Width-1,b.Height-1),7))
            using(var brush=new SolidBrush(bg))
            using(var pen=new Pen(filled?bg:b.FlatAppearance.BorderColor)){
                g.FillPath(brush,outline);
                g.DrawPath(pen,outline);
            }
            var flags=TextFormatFlags.SingleLine|TextFormatFlags.NoPrefix|TextFormatFlags.VerticalCenter|TextFormatFlags.HorizontalCenter;
            string text=b.Text.Replace("&&","&");
            using(var font=new Font(b.Font,guide?FontStyle.Bold:b.Font.Style)){
                int w=Math.Min(b.Width-10,TextRenderer.MeasureText(g,text,font,Size.Empty,flags).Width+(glyph==null?0:23));
                var bounds=new Rectangle((b.Width-w)/2,0,w,b.Height);
                if(glyph!=null){
                    using(var icons=new Font("Segoe MDL2 Assets",11))
                        TextRenderer.DrawText(g,glyph,icons,new Rectangle(bounds.X,0,23,b.Height),fg,flags|TextFormatFlags.NoPadding);
                    bounds.X+=23;bounds.Width-=23;
                }
                TextRenderer.DrawText(g,text,font,bounds,fg,flags|TextFormatFlags.EndEllipsis);
            }
            if(b.Focused && !guide){
                using(var focus=Rounded(Rectangle.Inflate(b.ClientRectangle,-4,-4),4))
                using(var pen=new Pen(fg){DashStyle=DashStyle.Dot})g.DrawPath(pen,focus);
            }
        };
    }

    void DrawHint(Graphics g,int offset){
        if(!pulseOn || suggested==null || (suggested.Left<324)!=(offset!=0))return;
        var r=suggested.Bounds;
        r.Offset(0,-offset);
        var state=g.Save();
        g.SmoothingMode=SmoothingMode.AntiAlias;
        const double strength=1.1;
        for(int i=6;i>0;i--){
            using(var path=Rounded(Rectangle.Inflate(r,i,i),7+i))
            using(var fill=new SolidBrush(Color.FromArgb((int)((6+(6-i)*3)*strength),18,197,137)))
                g.FillPath(fill,path);
        }
        g.Restore(state);
    }
}
