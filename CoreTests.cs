using System;
using ExcelAudit;
static class CoreTests {
 static int count;
 static void Check(bool ok,string name){if(!ok)throw new Exception(name);count++;}
 static Cell C(string sheet,int row,string formula,bool isFormula){return new Cell{Sheet=sheet,Address="B"+row,Row=row,Col=2,Formula=formula,Relative=formula,Value="",FormulaCell=isFormula};}
 static int Main(){try{
  Check(Snapshot.Address(1048576,16384)=="XFD1048576","Excel column boundary");
  var parsed=Snapshot.Parse("=SUM('O''Brien data'!$B$2:$B$4)","Model");
  Check(parsed.Count==1&&parsed[0].Sheet=="O'Brien data"&&parsed[0].R2==4,"Quoted sheet and absolute range");
  Check(Snapshot.Parse("=IF(B2=\"A99\",LOG10(B3),B4)","Model").Count==3,"Strings and function names excluded");
  var snapshot=new Snapshot();var input=C("Inputs",2,"100",false);var formula=C("Model",2,"=Inputs!B2+Inputs!B2",true);snapshot.Cells.Add(input.Key,input);snapshot.Cells.Add(formula.Key,formula);snapshot.Index();
  Check(snapshot.Inputs[formula.Key].Count==1,"Repeated reference deduplication");
  Check(snapshot.Outputs[input.Key].Count==1&&snapshot.Outputs[input.Key][0].Key==formula.Key,"Reverse dependency edge");
  var literal=C("Inputs",3,"=literal",false);snapshot.Cells.Add(literal.Key,literal);snapshot.Index();Check(!snapshot.Inputs.ContainsKey(literal.Key),"Literal text is not indexed as a formula");
  Console.WriteLine("PASS: "+count+" core checks; native Excel integration not covered.");return 0;
 }catch(Exception ex){Console.Error.WriteLine("FAIL: "+ex.Message);return 1;}}
}
