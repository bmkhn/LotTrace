using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;

sealed class PlotOptions {
    public bool Group=true;
    // Zero leaves GE-Survey colors unchanged.
    public int TimberColor;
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

    static string Handle(object entity){
        string h=((dynamic)entity).Handle;
        if(!Regex.IsMatch(h,@"\A[0-9a-fA-F]+\z"))throw new Exception("Unexpected entity handle.");
        return h;
    }
    Batch Join(Lot lot,Batch before){
        string layer=((dynamic)before.Boundary[0]).Layer;
        if(before.Boundary.Any(o=>!String.Equals(layer,(string)((dynamic)o).Layer,StringComparison.OrdinalIgnoreCase)))
            throw new Exception("Boundary layers differ. JOIN stopped to preserve layers.");
        var annotations=before.All.Except(before.Boundary).Select(Handle).ToArray();
        string[] handles=before.Boundary.Select(Handle).ToArray();
        // Build an explicit selection of just the matching sides, even when adjacent lots share edges.
        string expression="((lambda (/ ltset) (setq ltset (ssadd)) "+
            String.Join(" ",handles.Select(h=>"(ssadd (handent \""+h+"\") ltset)"))+
            " (if (= (sslength ltset) "+handles.Length+") (command \"_.JOIN\" ltset \"\")) (princ)))\r";
        doc.SendCommand(expression);
        int expected=count+annotations.Length+1;
        var timer=Stopwatch.StartNew();
        while(timer.ElapsedMilliseconds<8000){
            Thread.Sleep(100);
            try{
                if(!Idle() || doc.ModelSpace.Count!=expected)continue;
                var result=ReadBatch(lot,expected);
                result.Validate(lot);
                if(result.Boundary.Count!=1 || !new HashSet<string>(annotations).SetEquals(result.All.Except(result.Boundary).Select(Handle)))
                    throw new Exception("Unexpected entities after JOIN. Check the lot.");
                return result;
            }catch(COMException e){if(!Busy(e))throw;}
        }
        throw new Exception("JOIN did not produce a single boundary. Inspect F2 and the drawing.");
    }

    void FinishLot(Lot lot,Batch batch,PlotOptions options){
        if(!Idle() || doc.ModelSpace.Count!=count+batch.All.Count)throw new Exception("Drawing changed before finishing.");
        string details=lot.Corners+" XY boundaries verified";
        if(options.Group && batch.Boundary.Count>1){
            batch=Join(lot,batch);
            details+=" | Joined";
        }
        int expected=count+batch.All.Count;
        if(!Idle() || doc.ModelSpace.Count!=expected)throw new Exception("Drawing changed during finishing.");
        if(lot.Timberland && options.TimberColor>0){
            foreach(dynamic side in batch.Boundary){
                dynamic color=side.TrueColor;
                color.ColorIndex=options.TimberColor;
                side.TrueColor=color;
            }
            details+=" | Timberland";
        }
        if(options.Group){
            string name="LOT_"+lot.Id+"_"+Handle(batch.Boundary[0]);
            dynamic group=doc.Groups.Add(name);
            // ActiveX expects SAFEARRAY(IDispatch), not SAFEARRAY(VARIANT).
            if(Marshal.IsComObject((object)group)){
                var members=batch.All.Select(o=>new DispatchWrapper(o)).ToArray();
                ((object)group).GetType().InvokeMember("AppendItems",System.Reflection.BindingFlags.InvokeMethod,
                    null,(object)group,new object[]{members});
            }else group.AppendItems(batch.All.ToArray());
            if(group.Count!=batch.All.Count)throw new Exception("Incomplete group "+name+". Inspect AutoCAD.");
            details+=" | "+name;
        }
        count=expected;
        lot.Set("Plotted",details);
    }
}
