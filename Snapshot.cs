using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace ExcelAudit {
public class Cell {
    public string Sheet, Address, Formula, Relative, Value;
    public int Row, Col;
    public string Key { get { return Sheet + "!" + Address; } }
    public bool FormulaCell;
    public bool IsFormula { get { return FormulaCell; } }
}
public class Ref {
    public string Sheet; public int R1,C1,R2,C2;
    public bool Contains(Cell c) { return String.Equals(Sheet,c.Sheet,StringComparison.OrdinalIgnoreCase) && c.Row>=R1 && c.Row<=R2 && c.Col>=C1 && c.Col<=C2; }
}
public class Snapshot {
    public string Name;
    public Dictionary<string,Cell> Cells = new Dictionary<string,Cell>(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string,List<Cell>> Inputs = new Dictionary<string,List<Cell>>(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string,List<Cell>> Outputs = new Dictionary<string,List<Cell>>(StringComparer.OrdinalIgnoreCase);
    public int Unresolved;
    // Deliberately limited to explicit A1 references; do not infer dynamic references.
    static readonly Regex References = new Regex(@"(?<![\w.\[\]!:])(?:(?:'(?<q>(?:[^']|'')+)'|(?<s>[A-Za-z_][A-Za-z0-9_.]*))!)?(?<a>\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)(?::(?<b>\$?[A-Za-z]{1,3}\$?[1-9][0-9]*))?(?![\w.(\[\]!:])",RegexOptions.Compiled);
    static string StripStrings(string f) { return Regex.Replace(f,"\"(?:[^\"]|\"\")*\"","\"\""); }
    public static int Column(string s) { int n=0; foreach(char c in s.ToUpperInvariant()) if(c>='A' && c<='Z') n=n*26+c-'A'+1; return n; }
    public static string Address(int row,int col) { string s=""; while(col>0) { col--; s=(char)('A'+col%26)+s; col/=26; } return s+row; }
    static int[] Point(string s) { var m=Regex.Match(s.Replace("$",""),@"([A-Za-z]+)([0-9]+)"); return new[]{Int32.Parse(m.Groups[2].Value),Column(m.Groups[1].Value)}; }
    public static List<Ref> Parse(string formula,string sheet) {
        string f=StripStrings(formula);
        // External and 3D sheet qualifiers cannot safely be treated as local cells.
        f=Regex.Replace(f,@"(?:'(?:[^']|'')*\[[^\]]+\](?:[^']|'')*'|\[[^\]]+\][A-Za-z0-9_.]+)![\$A-Za-z0-9:]+", "");
        f=Regex.Replace(f,@"(?:'(?:[^']|'')*:[^']*'|[A-Za-z_][\w.]*:[A-Za-z_][\w.]*)![\$A-Za-z0-9:]+", "");
        var result=new List<Ref>();
        foreach(Match m in References.Matches(f)) {
            int[] a=Point(m.Groups["a"].Value), b=Point(m.Groups["b"].Success?m.Groups["b"].Value:m.Groups["a"].Value);
            if(a[0]>1048576 || b[0]>1048576 || a[1]>16384 || b[1]>16384) continue;
            string sh=m.Groups["q"].Success?m.Groups["q"].Value.Replace("''", "'"):m.Groups["s"].Success?m.Groups["s"].Value:sheet;
            result.Add(new Ref{Sheet=sh,R1=Math.Min(a[0],b[0]),R2=Math.Max(a[0],b[0]),C1=Math.Min(a[1],b[1]),C2=Math.Max(a[1],b[1])});
        }
        return result;
    }
    public void Index() {
        Inputs.Clear(); Outputs.Clear(); Unresolved=0;
        var bySheet=Cells.Values.GroupBy(c=>c.Sheet,StringComparer.OrdinalIgnoreCase).ToDictionary(g=>g.Key,g=>g.ToList(),StringComparer.OrdinalIgnoreCase);
        foreach(Cell cell in Cells.Values.Where(c=>c.IsFormula)) {
            var found=new Dictionary<string,Cell>(StringComparer.OrdinalIgnoreCase);
            foreach(Ref r in Parse(cell.Formula,cell.Sheet)) {
                List<Cell> candidates;
                if(!bySheet.TryGetValue(r.Sheet,out candidates)) continue;
                long area=(long)(r.R2-r.R1+1)*(r.C2-r.C1+1);
                if(area<candidates.Count) {
                    for(int row=r.R1;row<=r.R2;row++)for(int col=r.C1;col<=r.C2;col++) {Cell other;if(Cells.TryGetValue(r.Sheet+"!"+Address(row,col),out other))found[other.Key]=other;}
                } else foreach(Cell other in candidates) if(r.Contains(other)) found[other.Key]=other;
            }
            Inputs[cell.Key]=found.Values.ToList();
            foreach(Cell input in found.Values) { if(!Outputs.ContainsKey(input.Key)) Outputs[input.Key]=new List<Cell>(); Outputs[input.Key].Add(cell); }
            if(Regex.IsMatch(StripStrings(cell.Formula),@"\b(INDIRECT|OFFSET)\s*\(|\[|\]|\b[A-Z]+:[A-Z]+\b|\b[0-9]+:[0-9]+\b",RegexOptions.IgnoreCase)) Unresolved++;
        }
    }
    public static Snapshot Read(dynamic wb) {
        var snap=new Snapshot{Name=(string)wb.Name}; int total=0;
        for(int s=1;s<=wb.Worksheets.Count;s++) {
            dynamic ws=wb.Worksheets[s], used=ws.UsedRange;
            int nr=(int)used.Rows.Count,nc=(int)used.Columns.Count, row=(int)used.Row,col=(int)used.Column;
            if((long)nr*nc+total>250000) throw new InvalidOperationException("This prototype supports 250,000 used cells per workbook. Excess formatting can enlarge UsedRange; try a smaller workbook copy.");
            total+=nr*nc;
            object values=used.Value2, formulas=used.Formula, relative=used.FormulaR1C1;
            string sheet=(string)ws.Name;
            var actualFormulas=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try {
                dynamic formulaCells=used.SpecialCells(-4123);
                for(int ai=1;ai<=formulaCells.Areas.Count;ai++) {
                    dynamic ar=formulaCells.Areas[ai];int arRow=(int)ar.Row,arCol=(int)ar.Column,arRows=(int)ar.Rows.Count,arCols=(int)ar.Columns.Count;
                    for(int rr=0;rr<arRows;rr++)for(int cc=0;cc<arCols;cc++)actualFormulas.Add(Address(arRow+rr,arCol+cc));
                }
            } catch(COMException ex) { if(ex.ErrorCode!=unchecked((int)0x800A03EC))throw; }
            for(int r=1;r<=nr;r++) for(int c=1;c<=nc;c++) {
                object v=At(values,r,c),f=At(formulas,r,c),rel=At(relative,r,c);
                if(v==null && (f==null || Convert.ToString(f)=="")) continue;
                var cell=new Cell{Sheet=sheet,Row=row+r-1,Col=col+c-1,Address=Address(row+r-1,col+c-1),Value=Convert.ToString(v,System.Globalization.CultureInfo.InvariantCulture),Formula=Convert.ToString(f,System.Globalization.CultureInfo.InvariantCulture),Relative=Convert.ToString(rel,System.Globalization.CultureInfo.InvariantCulture)};
                cell.FormulaCell=actualFormulas.Contains(cell.Address);snap.Cells[cell.Key]=cell;
            }
        }
        snap.Index(); return snap;
    }
    static object At(object v,int r,int c) { var a=v as Array; return a==null?v:a.GetValue(r,c); }
}
}
