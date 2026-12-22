using System.Drawing;
using System.Drawing.Drawing2D;

public static class ParcelMark {
    public static void Draw(Graphics g,float x,float y,float width,bool tile){
        var state=g.Save();
        try{
            g.SmoothingMode=SmoothingMode.AntiAlias;
            g.TranslateTransform(x,y);
            g.ScaleTransform(width/100f,width/100f);
            var left=new[]{new Point(0,62),new Point(14,15),new Point(61,7),new Point(31,62)};
            var upper=new[]{new Point(52,30),new Point(66,6),new Point(100,0),new Point(92,29)};
            var lower=new[]{new Point(36,62),new Point(50,34),new Point(91,33),new Point(83,62)};
            using(var teal=new SolidBrush(Color.FromArgb(0,115,103)))
            using(var gold=new SolidBrush(Color.FromArgb(255,178,13)))
            using(var border=new Pen(Color.White,4){LineJoin=LineJoin.Round}){
                if(tile){
                    g.FillPolygon(Brushes.White,new[]{left[0],left[1],upper[2],lower[2],lower[3]});
                    g.DrawPolygon(border,left);
                    g.DrawPolygon(border,upper);
                    g.DrawPolygon(border,lower);
                }
                g.FillPolygon(teal,left);
                g.FillPolygon(gold,upper);
                g.FillPolygon(teal,lower);
            }
        }finally{g.Restore(state);}
    }
}
