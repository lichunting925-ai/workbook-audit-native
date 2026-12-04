using System;
using System.Drawing;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelAudit;

[assembly:ComVisible(false)]
namespace WorkbookAuditNative {
// Published Office COM contracts. No VBA project access is needed.
[ComImport,ComVisible(true),Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IDTExtensibility2 {
 [DispId(1)]void OnConnection([MarshalAs(UnmanagedType.IDispatch)]object application,int connectMode,[MarshalAs(UnmanagedType.IDispatch)]object addInInst,[In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
 [DispId(2)]void OnDisconnection(int removeMode,[In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
 [DispId(3)]void OnAddInsUpdate([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
 [DispId(4)]void OnStartupComplete([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
 [DispId(5)]void OnBeginShutdown([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
}
[ComImport,ComVisible(true),Guid("000C0396-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IRibbonExtensibility {[DispId(1)][return:MarshalAs(UnmanagedType.BStr)]string GetCustomUI([MarshalAs(UnmanagedType.BStr)]string ribbonId);}
[ComVisible(true),Guid("C95C793B-25A7-4A38-8A8A-EE70DF66A726"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IAuditCallbacks {[DispId(10)]void OpenExplorer([MarshalAs(UnmanagedType.IDispatch)]object control);}
[ComVisible(true),Guid("6E438A33-8241-465F-BE42-28D4FA26968B"),ProgId("WorkbookAudit.NativeExplorer"),ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IAuditCallbacks))]
public class Connect:IDTExtensibility2,IRibbonExtensibility,IAuditCallbacks {
 dynamic application; Explorer popup;
 public void OnConnection(object app,int mode,object instance,ref Array custom){application=app;}
 public void OnDisconnection(int mode,ref Array custom){Close();application=null;}
 public void OnAddInsUpdate(ref Array custom){}
 public void OnStartupComplete(ref Array custom){}
 public void OnBeginShutdown(ref Array custom){Close();}
 void Close(){if(popup!=null){popup.Dispose();popup=null;}}
 public string GetCustomUI(string id){return "<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'><ribbon><tabs><tab id='WorkbookAuditNativeTab' label='Audit Popup'><group id='WorkbookAuditNativeTrace' label='Formula explorer'><button id='WorkbookAuditNativeExplore' label='Explore selection' size='large' imageMso='FormulaEvaluate' onAction='OpenExplorer' screentip='Open floating audit explorer' supertip='Inspect the selected cell in a movable Excel-owned window.'/></group></tab></tabs></ribbon></customUI>";}
 public void OpenExplorer(object control){try{if(application==null)return;if(popup==null||popup.IsDisposed)popup=new Explorer(application);popup.RefreshFromExcel();if(!popup.Visible)popup.Show(new ExcelOwner(new IntPtr((int)application.Hwnd)));popup.Activate();}catch(Exception ex){MessageBox.Show(ex.Message,"Workbook Audit",MessageBoxButtons.OK,MessageBoxIcon.Information);}}
}
internal sealed class ExcelOwner:IWin32Window {readonly IntPtr handle;public ExcelOwner(IntPtr h){handle=h;}public IntPtr Handle{get{return handle;}}}
internal sealed class Explorer:Form {
 readonly dynamic excel;Snapshot snapshot;string workbookPath,last;readonly Stack<string> history=new Stack<string>();
 readonly TextBox address=new TextBox(),formula=new TextBox();readonly Label value=new Label(),notice=new Label();readonly DataGridView results=new DataGridView();
 public Explorer(dynamic app){excel=app;Text="Workbook Audit — floating explorer (prototype)";Font=new Font("Segoe UI",10);Size=new Size(650,500);MinimumSize=new Size(500,360);StartPosition=FormStartPosition.CenterParent;ShowInTaskbar=false;KeyPreview=true;
  var layout=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(12),ColumnCount=1,RowCount=6};layout.RowStyles.Add(new RowStyle(SizeType.Absolute,36));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,58));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,28));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,38));layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,64));Controls.Add(layout);
  var nav=new FlowLayoutPanel{Dock=DockStyle.Fill};address.Width=240;address.ReadOnly=true;nav.Controls.Add(address);Button(nav,"Refresh",()=>RefreshFromExcel());Button(nav,"Back",Back);layout.Controls.Add(nav,0,0);
  formula.Dock=DockStyle.Fill;formula.Multiline=true;formula.ReadOnly=true;formula.ScrollBars=ScrollBars.Vertical;formula.Font=new Font("Consolas",10);layout.Controls.Add(formula,0,1);value.Dock=DockStyle.Fill;layout.Controls.Add(value,0,2);
  var tools=new FlowLayoutPanel{Dock=DockStyle.Fill};Button(tools,"Precedents",()=>Render(false));Button(tools,"Dependents",()=>Render(true));Button(tools,"Go to Excel",Go);layout.Controls.Add(tools,0,3);
  results.Dock=DockStyle.Fill;results.ReadOnly=true;results.AllowUserToAddRows=false;results.AllowUserToDeleteRows=false;results.RowHeadersVisible=false;results.SelectionMode=DataGridViewSelectionMode.FullRowSelect;results.MultiSelect=false;results.AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill;results.Columns.Add("cell","Cell");results.Columns.Add("value","Value");results.Columns.Add("formula","Formula");results.CellDoubleClick+=(s,e)=>{if(e.RowIndex>=0){var c=results.Rows[e.RowIndex].Tag as Cell;if(c!=null)Safe(()=>Explore(c.Key,true));}};layout.Controls.Add(results,0,4);
  notice.Dock=DockStyle.Fill;notice.Text="Prototype: explicit A1 links to populated cells. Names, tables, dynamic and external references may be incomplete. Refresh after edits. No workbook contents or formatting are changed.";notice.ForeColor=Color.DimGray;layout.Controls.Add(notice,0,5);
  KeyDown+=(s,e)=>{if(e.KeyCode==Keys.Escape){Close();e.Handled=true;}if(e.KeyCode==Keys.F5){Safe(RefreshFromExcel);e.Handled=true;}if(e.Alt&&e.KeyCode==Keys.Left){Safe(Back);e.Handled=true;}};
 }
 void Button(Control parent,string label,Action action){var button=new Button{Text=label,AutoSize=true};button.Click+=(s,e)=>Safe(action);parent.Controls.Add(button);}
 void Safe(Action action){try{UseWaitCursor=true;action();}catch(Exception ex){MessageBox.Show(this,ex.Message,"Workbook Audit",MessageBoxButtons.OK,MessageBoxIcon.Information);}finally{UseWaitCursor=false;}}
 public void RefreshFromExcel(){if(excel.ActiveWorkbook==null)throw new InvalidOperationException("Open a workbook first.");dynamic wb=excel.ActiveWorkbook,c=excel.ActiveCell;string path=(string)wb.FullName;var next=Snapshot.Read(wb);if(workbookPath!=path){history.Clear();last=null;}snapshot=next;workbookPath=path;Explore((string)c.Worksheet.Name+"!"+(string)c.Address[false,false],false);}
 void Explore(string key,bool remember){Cell cell;if(snapshot==null||!snapshot.Cells.TryGetValue(key,out cell))throw new InvalidOperationException("Select a populated cell in Excel, then Refresh.");if(remember&&last!=null&&last!=key)history.Push(last);last=key;address.Text=key;formula.Text=cell.IsFormula?cell.Formula:"Hardcoded input";value.Text="Value: "+cell.Value;Render(false);}
 void Render(bool dependent){results.Rows.Clear();if(snapshot==null||last==null)return;List<Cell> cells;if(!(dependent?snapshot.Outputs:snapshot.Inputs).TryGetValue(last,out cells))return;foreach(var c in cells){int i=results.Rows.Add(c.Key,c.Value,c.Formula);results.Rows[i].Tag=c;}results.Columns[0].HeaderText=dependent?"Direct dependent":"Direct precedent";}
 void Back(){if(history.Count>0)Explore(history.Pop(),false);}
 void Go(){if(snapshot==null)return;dynamic wb=null;for(int i=1;i<=excel.Workbooks.Count;i++){dynamic item=excel.Workbooks[i];if((string)item.FullName==workbookPath){wb=item;break;}}if(wb==null)throw new InvalidOperationException("The captured workbook is closed. Refresh from the current workbook.");Cell cell=results.SelectedRows.Count>0?results.SelectedRows[0].Tag as Cell:null;if(cell==null)snapshot.Cells.TryGetValue(last,out cell);if(cell==null)return;wb.Activate();excel.Goto(wb.Worksheets[cell.Sheet].Range[cell.Address],true);}
}
}
