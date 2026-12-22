using System;
using System.Collections.Generic;

sealed class PlotOptions {
    // Zero leaves GE-Survey colors unchanged.
    public int TimberColor;
    public bool HighlightErrors;
}

partial class Cad {
    sealed class Batch {
        public readonly List<object> All=new List<object>(), Boundary=new List<object>();
        public readonly HashSet<int> Edges=new HashSet<int>();
        public bool Ambiguous;
        public void Validate(Lot lot){
            if(Edges.Count!=lot.Corners)
                throw new Exception("Matched "+Edges.Count+" of "+lot.Corners+" edges. Inspect AutoCAD.");
            if(Ambiguous) throw new Exception("Overlapping or mixed boundary geometry. Inspect AutoCAD before continuing.");
        }
    }

    // Only inspect objects added since the previous verified lot. Never select by location.
    Batch ReadBatch(Lot lot,int end){
        var batch=new Batch();
        dynamic space=doc.ModelSpace;
        for(int i=count;i<end;i++){
            dynamic entity=space.Item(i);
            batch.All.Add((object)entity);
            string kind=entity.ObjectName;
            var found=new HashSet<int>();
            int segments=0;
            if(kind=="AcDbLine"){
                segments=1;
                lot.Edge((double[])entity.StartPoint,(double[])entity.EndPoint,found);
            }else if(kind=="AcDbPolyline" || kind=="AcDb2dPolyline" || kind=="AcDb3dPolyline"){
                int step=kind=="AcDbPolyline"?2:3;
                double[] p=entity.Coordinates;
                bool closed=entity.Closed;
                for(int j=0;j<p.Length;j+=step){
                    int k=(j+step)%p.Length;
                    if(k==0 && !closed)break;
                    if(p[j]==p[k] && p[j+1]==p[k+1])continue;
                    segments++;
                    if(step==2 && Math.Abs((double)entity.GetBulge(j/step))>1e-9)continue;
                    lot.Edge(new[]{p[j],p[j+1]},new[]{p[k],p[k+1]},found);
                }
            }
            if(found.Count==0)continue;
            if(segments!=found.Count || batch.Edges.Overlaps(found))batch.Ambiguous=true;
            batch.Edges.UnionWith(found);
            batch.Boundary.Add((object)entity);
        }
        return batch;
    }

    void FinishLot(Lot lot,Batch batch,PlotOptions options){
        if(!Idle() || doc.ModelSpace.Count!=count+batch.All.Count)throw new Exception("Drawing changed before finishing.");
        string details=lot.Corners+" XY boundaries verified";
        bool errorHighlight=lot.ManualOnly && options.HighlightErrors;
        int index=errorHighlight?1:(lot.Timberland?options.TimberColor:0);
        if(index>0){
            foreach(dynamic side in batch.Boundary){
                dynamic color=side.TrueColor;
                color.ColorIndex=index;
                side.TrueColor=color;
            }
            details+=errorHighlight?" | Remarks error highlighted":" | Timberland";
        }
        count+=batch.All.Count;
        lot.Set("Plotted",details);
    }
}
