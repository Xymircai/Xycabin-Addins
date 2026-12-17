using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Excel_Iterate;

public static class OptimizationUiProbe
{
    private const BindingFlags All=BindingFlags.Public|BindingFlags.NonPublic|BindingFlags.Static|BindingFlags.Instance;
    [DllImport("user32.dll",CharSet=CharSet.Unicode,SetLastError=true)] private static extern IntPtr CreateDesktop(string name,IntPtr device,IntPtr mode,uint flags,uint access,IntPtr attributes);
    [DllImport("user32.dll",SetLastError=true)] private static extern bool SetThreadDesktop(IntPtr desktop);
    [DllImport("user32.dll")] private static extern bool CloseDesktop(IntPtr desktop);
    private static void Layout(Control control){control.CreateControl();control.PerformLayout();foreach(Control child in control.Controls)Layout(child);}
    [STAThread] public static int Main(string[] args)
    {
        IntPtr desktop=CreateDesktop("optimization-ui-"+Guid.NewGuid().ToString("N"),IntPtr.Zero,IntPtr.Zero,0,0x000F01FF,IntPtr.Zero);
        if(desktop==IntPtr.Zero)throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        Exception failure=null;
        try
        {
            var worker=new Thread(delegate(){try{if(!SetThreadDesktop(desktop))throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());Render(args);}catch(Exception error){failure=error;}});
            worker.SetApartmentState(ApartmentState.STA);worker.Start();worker.Join();
            if(failure!=null){Console.WriteLine("FAILED: "+failure);return 1;}return 0;
        }
        finally {CloseDesktop(desktop);}
    }
    private static void Render(string[] args)
    {
        string directory=Path.GetFullPath(args[0]);Directory.CreateDirectory(directory);Application.EnableVisualStyles();
        var assembly=typeof(Connect).Assembly;
        assembly.GetType("Excel_Iterate.DialogSizeStore").GetField("RootOverride",All).SetValue(null,Path.Combine(directory,"private-settings"));
        assembly.GetType("Excel_Iterate.FormatSession").GetField("SourceOverride",All).SetValue(null,Path.Combine(directory,"missing-settings.xml"));
        var factory=assembly.GetType("Excel_Iterate.DialogPreviewFactory").GetMethod("Create",All);
        var render=Assembly.LoadFrom(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"UiPreviewProbe.exe")).GetType("WpsUiChecks.UiPreviewProbe");
        if (args.Length > 1 && args[1] == "--workbook-tools")
        {
            foreach (var id in new[] { "workbooks.saveSheetsAs", "workbooks.renameSheets" })
            foreach (float scale in new[] { 1f, 1.25f, 1.5f, 2f })
            foreach (bool minimum in new[] { false, true })
            {
                Size initial = id == "workbooks.saveSheetsAs" ? new Size(800, 560) : new Size(1040, 640);
                using (var form = (Form)factory.Invoke(null, new object[] { id, initial }))
                {
                    string label = id + (minimum ? "-minimum" : "-default");
                    render.GetMethod("Render", All).Invoke(null, new object[] { form, scale, minimum, Path.Combine(directory, label) });
                    render.GetMethod("CheckLayout", All).Invoke(null, new object[] { form, label + " " + scale });
                    if (id == "workbooks.renameSheets")
                    {
                        var grid = (DataGridView)form.Controls.Find("renameSheetsGrid", true)[0];
                        foreach (DataGridViewRow row in grid.Rows)
                        foreach (DataGridViewCell cell in row.Cells)
                            if (cell.InheritedStyle.Alignment != DataGridViewContentAlignment.MiddleCenter)
                                throw new InvalidOperationException("Worksheet rename preview body must be centered.");
                    }
                }
            }
            var renameSheets = assembly.GetType("Excel_Iterate.RenameSheetsForm");
            ConstructorInfo renameCtor = null;
            foreach (var item in renameSheets.GetConstructors(All))
                if (item.GetParameters().Length == 4) renameCtor = item;
            if (renameCtor == null) throw new MissingMethodException("RenameSheetsForm constructor not found.");
            using (var form = (Form)renameCtor.Invoke(new object[] { null, null, null, null }))
            {
                form.CreateControl(); Layout(form);
                var grid = (DataGridView)form.Controls.Find("renameSheetsGrid", true)[0];
                if (grid.ReadOnly)
                    throw new InvalidOperationException("Worksheet rename grid must keep per-column read-only state.");
                foreach (string name in new[] { "old", "scope", "books" })
                    if (!grid.Columns[name].ReadOnly)
                        throw new InvalidOperationException("Worksheet rename source column must be read-only: " + name);
                if (!grid.Columns["new"].ReadOnly)
                    throw new InvalidOperationException("Worksheet rename target column must be locked before scan.");
                var sourcesField = renameSheets.GetField("sources", All);
                sourcesField.SetValue(form, System.Runtime.Serialization.FormatterServices.GetUninitializedObject(
                    assembly.GetType("Excel_Iterate.WorkbookToolSources")));
                renameSheets.GetMethod("RefreshButtons", All).Invoke(form, null);
                if (grid.ReadOnly || grid.Columns["new"].ReadOnly)
                    throw new InvalidOperationException("Worksheet rename idle state must unlock only the target column.");
                foreach (string name in new[] { "old", "scope", "books" })
                {
                    if (!grid.Columns[name].ReadOnly)
                        throw new InvalidOperationException("Worksheet rename idle state must preserve source read-only: " + name);
                    grid.CurrentCell = grid.Rows[0].Cells[name];
                    bool entered = false;
                    try { entered = grid.BeginEdit(false); }
                    catch (InvalidOperationException) { }
                    if (entered || grid.IsCurrentCellInEditMode)
                        throw new InvalidOperationException("Worksheet rename source column must not enter edit: " + name);
                    grid.CancelEdit();
                }
                int newColumn = grid.Columns["new"].Index;
                grid.CurrentCell = grid.Rows[0].Cells["old"];
                typeof(DataGridView).GetMethod("OnCellClick", All).Invoke(grid,
                    new object[] { new DataGridViewCellEventArgs(newColumn, 0) });
                if (!grid.IsCurrentCellInEditMode || grid.CurrentCell.ColumnIndex != newColumn ||
                    ((TextBox)grid.EditingControl).TextAlign != HorizontalAlignment.Center)
                    throw new InvalidOperationException("Worksheet rename target column must enter centered edit on one click.");
                grid.CancelEdit();
                grid.CurrentCell = null;
                if (grid.IsCurrentCellInEditMode || grid.IsCurrentCellDirty)
                    throw new InvalidOperationException("Worksheet rename grid must leave edit mode before disposal.");
            }
            if ((int)render.GetField("failed", All).GetValue(null) != 0)
                throw new InvalidOperationException("Workbook tool preview layout checks failed.");
            Console.WriteLine("PASS workbook tool default and minimum size layouts at 100%, 125%, 150%, and 200% simulated scaling.");
            return;
        }
        foreach(string id in new[]{"elimination.receivable","elimination.revenuecost"})
        foreach(int percent in new[]{100,150,200})
        foreach(bool custom in new[]{false,true})
        using(var form=(Form)factory.Invoke(null,new object[]{id,new Size(1180,700)}))
        {
            form.Show();Application.DoEvents();
            if(form.WindowState!=FormWindowState.Normal)throw new Exception("Size preview must never maximize.");
            if(custom)
            {
                form.Controls.Find("sourceWorkbook",true)[0].Width=560;
                form.Controls.Find("sourceSheetBox",true)[0].Width=240;
            }
            if(percent!=100){form.Scale(new SizeF(percent/100f,percent/100f));render.GetMethod("ScaleFonts",All).Invoke(null,new object[]{form,percent/100f});}
            for(int pass=0;pass<3;pass++){Layout(form);Application.DoEvents();}
            foreach(string rowName in new[]{"sourceRow","targetRow"})
            {
                var row=form.Controls.Find(rowName,true)[0];
                if(row.Bottom>row.Parent.ClientSize.Height)
                    throw new Exception(rowName+" container is clipped at "+percent+"%: "+row.Bounds+" / "+row.Parent.ClientSize);
                foreach(Control field in row.Controls)
                    if(field.Right>row.ClientSize.Width||field.Bottom>row.ClientSize.Height)
                        throw new Exception(rowName+" field is clipped at "+percent+"%: "+field.Bounds+" / "+row.ClientSize);
            }
            using(var bitmap=new Bitmap(form.Width,form.Height))
            {form.DrawToBitmap(bitmap,new Rectangle(Point.Empty,form.Size));bitmap.Save(Path.Combine(directory,id+"-"+percent+(custom?"-custom":"")+".png"),ImageFormat.Png);}
            Console.WriteLine("PASS private-desktop production preview "+id+" "+percent+"% "+(custom?"custom":"default")+" control scaling; client="+form.ClientSize+" actual device DPI="+form.DeviceDpi);
        }
        var production=assembly.GetType("Excel_Iterate.EliminationForm");
        foreach(var kind in new[]{EliminationKind.Receivable,EliminationKind.RevenueCost})
        using(var form=(Form)Activator.CreateInstance(production,All,null,new object[]{kind},null))
        {
            form.Show();Application.DoEvents();
            if(form.WindowState!=FormWindowState.Maximized)throw new Exception("Production form must initially maximize.");
            form.WindowState=FormWindowState.Normal;Application.DoEvents();Layout(form);
            if(form.WindowState!=FormWindowState.Normal||form.ClientSize.Width<=0)throw new Exception("Restoring production form failed.");
            form.WindowState=FormWindowState.Maximized;Application.DoEvents();Layout(form);
            if(form.WindowState!=FormWindowState.Maximized)throw new Exception("Re-maximizing production form failed.");
            Console.WriteLine("PASS private-desktop production "+kind+" initial maximize, restore, re-maximize; actual device DPI="+form.DeviceDpi);
        }
    }
}
