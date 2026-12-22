using System;
using System.Drawing;
using System.Windows.Forms;
using System.Linq;

class Preview {
    [STAThread] static void Main(){
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        using(var window=new MainWindow())window.PreviewImages();
    }
}
partial class MainWindow {
    public void PreviewImages(){
        ShowInTaskbar=false;Opacity=0;
        Show();
        listing=true;
        books.Items.Add(new Book{Path="Survey lots.xlsx"});books.SelectedIndex=0;
        listing=false;
        names=Enumerable.Range(1001,9).Select(i=>i.ToString()).ToArray();
        SelectSheets();
        Suggest();CaptureImage("lottrace-scan-chevrons");
        ResetHint();
        for(int i=0;i<names.Length;i++){
            var row=new Lot{Number=i+1,Sheet=names[i],Id=names[i],Corners=4+i%4};
            row.Set("Ready","AP42:AP"+(41+row.Corners));
            if(i==3)row.Set("Incomplete","Missing corner 7");
            if(i==6){row.ManualOnly=true;row.Set("Error","Error in Remarks");}
            lots.Add(row);
        }
        scanned=true;bar.Value=1000;
        includeErrors.Checked=true;highlightErrors.Checked=true;
        Totals();grid.ClearSelection();Lock(false);
        CheckIdle(5000);
        CaptureImage("lottrace-review-chevrons");
        using(var sample=new Bitmap(connect.Width,connect.Height)){
            grid.Rows[1].Selected=true;
            foreach(int ms in new[]{5500,6000,7000}){
                CheckIdle(ms);
                connect.DrawToBitmap(sample,connect.ClientRectangle);
                Color expected=ms==6000?field:blue;
                if(suggested!=connect || !hint.Visible || sample.GetPixel(10,10).ToArgb()!=expected.ToArgb())
                    throw new Exception("Unexpected guidance while reviewing rows at "+ms);
            }
        }
        Console.WriteLine("PASS row review and rendered teal / white / teal pulse");
        using(var other=new Form{ShowInTaskbar=false,Opacity=0}){
            other.Show();
            other.Activate();
            ResetHint();
            var elapsed=System.Diagnostics.Stopwatch.StartNew();
            int changes=0;
            while(elapsed.ElapsedMilliseconds<9500 && changes<3){
                Application.DoEvents();
                if(ActiveForm==this)throw new Exception("LotTrace acquired focus");
                if(suggested==connect && pulseOn==(changes%2==0)){
                    if(elapsed.ElapsedMilliseconds<4900)throw new Exception("Early background hint");
                    changes++;
                }
                System.Threading.Thread.Sleep(25);
            }
            if(changes<3)throw new Exception("Background pulse stopped");
            Console.WriteLine("PASS real timer cycles while LotTrace is inactive");
        }
    }
    void CaptureImage(string name){
        using(var b=new Bitmap(ClientSize.Width,ClientSize.Height)){
            using(var g=Graphics.FromImage(b)){
                g.Clear(BackColor);
                OnPaint(new PaintEventArgs(g,ClientRectangle));
                foreach(Control c in Controls.Cast<Control>().Reverse()){
                    if(!c.Visible)continue;
                    using(var part=new Bitmap(c.Width,c.Height)){
                        c.DrawToBitmap(part,c.ClientRectangle);
                        var state=g.Save();
                        g.TranslateTransform(c.Left,c.Top);
                        if(c.Region!=null)g.SetClip(c.Region,System.Drawing.Drawing2D.CombineMode.Intersect);
                        g.DrawImageUnscaled(part,0,0);
                        g.Restore(state);
                    }
                }
            }
            b.Save("assets/"+name+".png",System.Drawing.Imaging.ImageFormat.Png);
        }
    }
}
