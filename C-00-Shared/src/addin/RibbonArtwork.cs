using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    internal static partial class UiIcons
    {
        internal static volatile bool UpdateBadgeVisible;

        // WPS requests an opaque OLE bitmap. Draw directly at its calibrated
        // physical size to avoid softening fine strokes with a second resize.
        public static Bitmap CreateCommandRibbon(string id, string kind, int width, int height)
        {
            var icon = new Bitmap(width, height, PixelFormat.Format24bppRgb);
            try
            {
                using (var g = Graphics.FromImage(icon))
                {
                    g.Clear(Color.White);
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.PixelOffsetMode = PixelOffsetMode.Half;
                    g.ScaleTransform(width / 32f, height / 32f);
                    var art = new CommandArtwork(g, Math.Min(width, height) <= 20);
                    if (art.Draw(id, kind)) return icon;
                }
            }
            catch { icon.Dispose(); throw; }
            // The configurator can change the built-in kind as well as supply
            // a bitmap. Connect handles the custom bitmap before reaching here.
            icon.Dispose();
            return CreateRibbon(kind, kind == "mail" ? Ui.Amber : Ui.Blue, width, height);
        }

        private sealed class CommandArtwork
        {
            private readonly Graphics g;
            private readonly float stroke;
            private readonly bool small;
            private static readonly Color Blue = Color.FromArgb(34, 96, 186), Royal = Color.FromArgb(37, 81, 156),
                Lake = Color.FromArgb(15, 112, 155), Teal = Color.FromArgb(10, 123, 108), Jade = Color.FromArgb(19, 121, 87),
                Violet = Color.FromArgb(104, 75, 174), Iris = Color.FromArgb(85, 80, 174),
                Amber = Color.FromArgb(193, 122, 8), Orange = Color.FromArgb(185, 92, 25), Red = Color.FromArgb(189, 61, 57);

            internal CommandArtwork(Graphics canvas, bool compact)
            {
                g = canvas;
                small = compact;
                stroke = small ? 3f : 2.35f;
            }

            private Pen PenFor(Color color)
            {
                return new Pen(color, stroke) {
                    StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round
                };
            }
            private void Line(Color color, params float[] xy)
            {
                var points = new PointF[xy.Length / 2];
                for (int n = 0; n < points.Length; n++) points[n] = new PointF(xy[n*2], xy[n*2+1]);
                using (var pen = PenFor(color)) g.DrawLines(pen, points);
            }
            private void Box(Color c, float x, float y, float w, float h)
            {
                using (var path = Ui.RoundRect(new RectangleF(x, y, w, h), 2))
                using (var pen = PenFor(c)) g.DrawPath(pen, path);
            }
            private void Ring(Color c, float x, float y, float radius)
            {
                using (var pen = PenFor(c))
                    g.DrawEllipse(pen, x-radius, y-radius, radius*2, radius*2);
            }
            private void Arc(Color c, float x, float y, float radius, float start, float sweep)
            {
                using (var pen = PenFor(c))
                    g.DrawArc(pen, x-radius, y-radius, radius*2, radius*2, start, sweep);
            }
            private void Symbol(string text, Color c, float x, float y, float maxW, float maxH)
            {
                using (var path = new GraphicsPath())
                using (var font = new FontFamily("Segoe UI"))
                using (var m = new Matrix())
                {
                    path.AddString(text, font, (int)FontStyle.Bold, 24f, PointF.Empty, StringFormat.GenericTypographic);
                    var box = path.GetBounds();
                    float scale = Math.Min(maxW / box.Width, maxH / box.Height);
                    m.Translate(x, y); m.Scale(scale, scale); m.Translate(-box.X-box.Width/2, -box.Y-box.Height/2);
                    path.Transform(m);
                    using (var brush = new SolidBrush(c)) g.FillPath(brush, path);
                }
            }

            // Leave a white gap between a secondary mark and its parent outline.
            // There are no backplates behind the marks, even on the smallest menu.
            private void Mark(Color c, string symbol)
            {
                g.FillEllipse(Brushes.White, 14, 14, 21, 21);
                switch (symbol)
                {
                    case "+": Line(c,18,23,29,23); Line(c,23.5f,17.5f,23.5f,28.5f); break;
                    case "check": Line(c,17,23,21,27,29,18); break;
                    case "next": Line(c,17,23,29,23); Line(c,24,18,29,23,24,28); break;
                    case "link": Chain(c,23,23,.59f); break;
                    case "pen": Line(c,18,28,19,24,26,17,29,20,22,27,18,28); break;
                    case "search": Ring(c,21,21,5); Line(c,25,25,29,29); break;
                    default: Symbol(symbol,c,23,23,13,13); break;
                }
            }
            private void Sheet(Color c)
            {
                Box(c,3,5,26,22);
                Line(c,4,12,28,12);
                Line(c,12,12,12,26);
                if (!small) Line(c,4,19,28,19);
            }
            private void Page(Color c)
            {
                Line(c,6,3,18,3,26,11,26,29,6,29,6,3);
                Line(c,18,4,18,11,25,11);
                Line(c,11,16,19,16);
                if (!small) Line(c,11,22,14,22);
            }
            private void Folder()
            {
                Line(Amber,3,6,12,6,16,10,29,10,29,26,3,26,3,6);
                Line(Amber,4,14,28,14);
            }
            private void Chain(Color c, float x, float y, float scale)
            {
                var state = g.Save();
                g.TranslateTransform(x,y); g.RotateTransform(-45);
                using (var pen = PenFor(c))
                {
                    float r = 5.4f*scale, d = 10*scale;
                    foreach (int side in new[] { -1, 1 })
                    {
                        float end = side*d;
                        g.DrawArc(pen, end-r, -r, 2*r, 2*r, side < 0 ? 90 : -90, 180);
                        g.DrawLine(pen, end, -r, side*2*scale, -r);
                        g.DrawLine(pen, end, r, side*2*scale, r);
                    }
                    g.DrawLine(pen, -6*scale, 0, 6*scale, 0);
                }
                g.Restore(state);
            }
            private void RefreshLinks()
            {
                Arc(Royal,16,16,11.5f,198,125);
                Line(Royal,25,4,25,10,19,10);
                Arc(Royal,16,16,11.5f,18,125);
                Line(Royal,7,28,7,22,13,22);
            }
            private void Envelope()
            {
                Color gold = Color.FromArgb(202, 137, 4);
                Box(gold,3,6,26,20);
                Line(gold,4,8,16,17,28,8);
                if (!small)
                {
                    Line(gold,4,25,11,18);
                    Line(gold,28,25,21,18);
                }
            }
            private void Trace(bool dependents)
            {
                if (dependents)
                {
                    Box(Teal,10,3,12,7);
                    Line(Teal,16,11,16,16);
                    Line(Teal,7,21,7,16,25,16,25,21);
                    Box(Teal,2.5f,21,9,7); Box(Teal,20.5f,21,9,7);
                }
                else
                {
                    Box(Blue,3,4,13,8); Box(Blue,16,20,13,8);
                    Line(Blue,16,24,9,24,9,16);
                    Line(Blue,5,20,9,16,13,20);
                }
            }
            private void Funnel(Color c)
            {
                Line(c,3,5,29,5,19,17,19,24,13,28,13,17,3,5);
            }
            private void Exchange(Color c)
            {
                Line(c,4,10,28,10,22,4);
                Line(c,28,22,4,22,10,28);
            }
            private void Offset(bool cost)
            {
                Line(Red,4,10,26,10,20,4);
                Line(Red,13,22,4,22,10,28);
                Line(Red,19,cost ? 19 : 22,29,cost ? 19 : 22);
                if (cost) Line(Red,19,25,29,25);
            }
            private void Formula(string symbol)
            {
                Symbol(symbol,Violet,16,16,26,19);
            }
            private void Function()
            {
                using (var pen = PenFor(Violet))
                {
                    g.DrawBezier(pen,19,5,9,1,14,32,4,27);
                    g.DrawLine(pen,6,14,16,14);
                    g.DrawLine(pen,18,15,28,26);
                    g.DrawLine(pen,28,15,18,26);
                }
            }
            private void Book(Color c)
            {
                Box(c,5,4,22,24);
                Line(c,11,5,11,27);
                Line(c,16,11,22,11);
            }
            private void Nodes()
            {
                Line(Iris,13,10,8,19);
                Line(Iris,19,10,24,19);
                Ring(Iris,16,7,4); Ring(Iris,6.5f,23,4); Ring(Iris,25.5f,23,4);
            }
            private void Site(string letter)
            {
                // One large monogram per provider stays legible on a 16px menu.
                Symbol(letter,Iris,16,16,26,19);
            }
            private void Sliders()
            {
                Line(Iris,4,9,7,9); Ring(Iris,11,9,4); Line(Iris,15,9,28,9);
                Line(Iris,4,23,17,23); Ring(Iris,21,23,4); Line(Iris,25,23,28,23);
            }
            internal bool Draw(string id, string kind)
            {
                switch (id)
                {
                    case "btnFeedback": if (kind!="mail") return false; Envelope(); break;
                    case "btnTracePrecedents": if (kind!="view") return false; Trace(false); break;
                    case "btnTraceDependents": if (kind!="view") return false; Trace(true); break;
                    case "menuFilterEnhanced": if (kind!="filter") return false; Funnel(Blue); break;
                    case "btnFilterColumns":
                        if (kind!="filter") return false;
                        Box(Blue,3,5,26,22); Line(Blue,11,6,11,26); Line(Blue,21,6,21,26);
                        Line(Blue,4,12,28,12); break;
                    case "btnQuickAdvancedFilter": if (kind!="filter") return false; Funnel(Blue); Mark(Blue,"+"); break;
                    case "menuAuditToolbox":
                        if (kind!="table") return false;
                        Line(Orange,11,9,11,4,21,4,21,9); Box(Orange,3,9,26,18);
                        Line(Orange,3,16,29,16); Line(Orange,16,16,16,20); break;
                    case "btnMergeHeaders":
                        if (kind!="table") return false;
                        Box(Violet,3,4,10,7); Box(Violet,19,4,10,7);
                        Line(Violet,8,12,8,16,24,16,24,12); Line(Violet,16,16,16,21);
                        Box(Violet,5,21,22,7); break;
                    case "menuElimination":
                        if (kind!="table") return false;
                        Line(Red,3,16,11,16); Line(Red,7,11,12,16,7,21);
                        Line(Red,29,16,21,16); Line(Red,25,11,20,16,25,21);
                        Line(Red,16,5,16,27); break;
                    case "btnEliminationReceivable": if (kind!="table") return false; Offset(false); break;
                    case "btnEliminationRevenueCost": if (kind!="table") return false; Offset(true); break;
                    case "btnDataMigration":
                        if (kind!="table") return false;
                        Box(Lake,3,3,13,11); Box(Lake,16,18,13,11);
                        Line(Lake,4,8,15,8); Line(Lake,17,23,28,23);
                        Line(Lake,21,7,26,7,26,12); Line(Lake,6,19,6,24,11,24); break;
                    case "menuBatchProcessSheets":
                        if (kind!="table") return false;
                        Box(Jade,3,9,20,19); Line(Jade,9,4,29,4,29,22); Line(Jade,4,16,22,16); break;
                    case "menuReportSubfunctions": if (kind!="table") return false; Book(Jade); Mark(Jade,"+"); break;
                    case "btnCompanyWorkbooks": if (kind!="table") return false; Sheet(Jade); Mark(Jade,"1"); break;
                    case "btnConsolidatedWorkbooks": if (kind!="table") return false; Sheet(Jade); Mark(Jade,"Σ"); break;
                    case "btnSingleSummary": if (kind!="table") return false; Book(Jade); Mark(Jade,"link"); break;
                    case "btnNotesLinks": if (kind!="table") return false; Page(Jade); Mark(Jade,"N"); break;
                    case "btnReportWorkflow": if (kind!="table") return false; Book(Jade); Mark(Jade,"next"); break;
                    case "menuOneClickConversion": if (kind!="update") return false; Exchange(Lake); break;
                    case "btnTextExtractFilter": if (kind!="filter") return false; Funnel(Lake); Mark(Lake,"T"); break;
                    case "btnBatchInsertTrimDelete": if (kind!="update") return false; Page(Lake); Mark(Lake,"±"); break;
                    case "btnWorksheetBatch": if (kind!="table") return false; Sheet(Lake); Mark(Lake,"+"); break;
                    case "menuOneClickFormula": if (kind!="formula") return false; Function(); break;
                    case "menuWrapFormula": if (kind!="formula") return false; Formula("(x)"); break;
                    case "menuIFErrorWrap": if (kind!="formula") return false; Formula("IF!"); break;
                    case "menuRoundWrap": if (kind!="formula") return false; Formula(".0"); break;
                    case "btnWrapAbs": if (kind!="formula") return false; Formula("|x|"); break;
                    case "btnCustomFunction": if (kind!="formula") return false; Formula("ƒ+"); break;
                    case "btnUnwrapFormula": if (kind!="formula") return false; Formula("(–)"); break;
                    case "menuArithmetic": if (kind!="formula") return false; Formula("±"); break;
                    case "btnReferenceStyleConversion": if (kind!="formula") return false; Formula("$A"); break;
                    case "menuFormulaValueConversion": if (kind!="formula") return false; Formula("123"); break;
                    case "menuFormulaFormat": if (kind!="formula") return false; Formula("Aa"); break;
                    case "btnFormulaAsText": if (kind!="formula") return false; Formula("ƒT"); break;
                    case "btnRestoreTextFormula": if (kind!="formula") return false; Formula("Tƒ"); break;
                    case "btnResultAsText": if (kind!="document") return false; Page(Violet); Mark(Violet,"T"); break;
                    case "btnValuesOnly": if (kind!="table") return false; Sheet(Violet); Mark(Violet,"#"); break;
                    case "menuFileOperations": if (kind!="document") return false; Folder(); break;
                    case "menuBatchProcessing": if (kind!="document") return false; Folder(); Mark(Amber,"+"); break;
                    case "btnOrganizeFiles": if (kind!="document") return false; Folder(); Mark(Amber,"check"); break;
                    case "btnRenameFiles": if (kind!="document") return false; Folder(); Mark(Amber,"pen"); break;
                    case "btnFileNames": if (kind!="document") return false; Page(Amber); Mark(Amber,"T"); break;
                    case "menuFileConversion":
                        if (kind!="document") return false;
                        Line(Red,5,13,5,3,19,3,27,11,27,13); Line(Red,18,4,18,12,26,12);
                        Symbol("PDF",Red,16,22,28,12); break;
                    case "btnCurrentPdf": if (kind!="document") return false; Page(Red); Mark(Red,"next"); break;
                    case "btnWatermarkPdf": if (kind!="document") return false; Page(Red); Mark(Red,"pen"); break;
                    case "btnLinkAssistant": if (kind!="link") return false; Chain(Blue,16,16,1); break;
#if !WPS_WORD
                    case "menuWorkbookTools":
                        if (kind!="table") return false;
                        Book(Blue); Line(Blue,23,5,28,5); Line(Blue,24,27,28,27); Line(Blue,28,5,28,27); break;
                    case "btnSaveSheetsAs": if (kind!="table") return false; Sheet(Blue); Mark(Blue,"next"); break;
                    case "btnRenameSheets": if (kind!="table") return false; Sheet(Blue); Mark(Blue,"pen"); break;
#endif
                    case "btnAccountLogin":
                        if (kind!="agent") return false;
                        Line(Blue,13,4,27,4,27,28,13,28);
                        Line(Blue,3,16,19,16); Line(Blue,13,10,19,16,13,22); break;
                    case "btnCurrentAccount":
                        if (kind!="agent") return false;
                        Ring(Teal,14,9,5); Arc(Teal,14,28,10,180,150);
                        Line(Jade,18,24,22,28,29,19); break;
                    case "btnAboutAuthor":
                        if (kind!="web") return false;
                        Ring(Iris,16,16,13); Ring(Iris,16,12,3.5f);
                        Line(Iris,10,23,10,21); Line(Iris,10,21,14,18); Line(Iris,14,18,18,18);
                        Line(Iris,18,18,22,21); Line(Iris,22,21,22,23); break;
#if WPS_WORD
                    case "menuOneClickTools":
                        if (kind!="settings") return false;
                        Line(Iris,5,27,3,25,19,9,23,13,7,29,5,27); Line(Iris,15,13,19,17);
                        Line(Iris,6,4,6,12); Line(Iris,2,8,10,8);
                        Line(Iris,24,20,24,28); Line(Iris,20,24,28,24);
                        Line(Iris,26,3,26,7); Line(Iris,24,5,28,5); break;
                    case "btnCleanFinalize": if (kind!="document") return false; Page(Teal); Mark(Teal,"check"); break;
                    case "btnRemoveWhitespace":
                        if (kind!="document") return false;
                        Line(Lake,3,6,3,26); Line(Lake,29,6,29,26); Line(Lake,6,16,26,16);
                        Line(Lake,12,10,6,16,12,22); Line(Lake,20,10,26,16,20,22); break;
                    case "btnTableFormat": if (kind!="table") return false; Sheet(Teal); Mark(Teal,"pen"); break;
                    case "btnManageTableTemplate": if (kind!="settings") return false; Sheet(Iris); Mark(Iris,"+"); break;
                    case "menuNumberFormat":
                        if (kind!="formula") return false;
                        Symbol("123",Blue,16,13,29,19); Line(Blue,4,25,28,25); break;
                    case "btnAddThousands":
                        if (kind!="formula") return false;
                        Symbol("1,0",Lake,16,16,30,24); break;
                    case "btnMultiply100":
                        if (kind!="formula") return false;
                        Line(Teal,5,4,14,13); Line(Teal,14,4,5,13); Symbol("100",Teal,17,23,28,12); break;
                    case "btnDivide10000":
                        if (kind!="formula") return false;
                        Symbol("÷",Blue,16,9,22,15); Symbol("10k",Blue,16,23,29,13); break;
                    case "btnAddPercent": if (kind!="formula") return false; Symbol("%",Iris,16,16,26,26); break;
                    case "btnAddWan":
                        if (kind!="formula") return false;
                        Line(Royal,3,5,29,5); Line(Royal,14,6,13,15,10,23,4,29);
                        Line(Royal,14,14,26,14,24,26,22,29,16,28); break;
#endif
                    case "btnGenerateDirectory":
                        if (kind!="directory") return false;
                        foreach (int y in new[] { 7,16,25 }) { Line(Amber,4,y,6,y); Line(Amber,12,y,28,y); }
                        break;
                    case "btnUpdateCheck":
                        if (kind!="update") return false;
                        Ring(Blue,16,16,12.5f);
                        Line(Blue,16,22,16,10); Line(Blue,10.5f,15.5f,16,10,21.5f,15.5f);
                        if (UiIcons.UpdateBadgeVisible)
                        {
                            using (var halo = new SolidBrush(Color.White)) g.FillEllipse(halo, 20.5f, 1.5f, 10f, 10f);
                            using (var dot = new SolidBrush(Color.FromArgb(228, 44, 58))) g.FillEllipse(dot, 22f, 3f, 7f, 7f);
                        }
                        break;
                    case "btnUpdateLinks": if (kind!="update") return false; RefreshLinks(); break;
                    case "btnLinkToExcel": if (kind!="paste") return false; Sheet(Royal); Mark(Royal,"link"); break;
                    case "btnSelectAllTables": if (kind!="table") return false; Sheet(Royal); Mark(Royal,"check"); break;
                    case "btnViewLinks": if (kind!="view") return false; Page(Royal); Mark(Royal,"search"); break;
                    default: return DrawAgent(id,kind);
                }
                return true;
            }

            private bool DrawAgent(string id, string kind)
            {
                switch (id)
                {
                    case "btnAgentExtension":
                        if (kind!="agent") return false;
                        Nodes(); Line(Iris,16,15,16,23); Line(Iris,12,19,20,19); break;
                    case "menuAgentSites": if (kind!="agent") return false; Nodes(); Line(Iris,11,23,21,23); break;
                    case "menuAgentChina": if (kind!="agent") return false; Site("CN"); break;
                    case "menuAgentOverseas":
                        if (kind!="agent") return false;
                        Ring(Iris,16,16,13); Line(Iris,3,16,29,16);
                        using (var pen = PenFor(Iris)) g.DrawEllipse(pen,10,3,12,26); break;
                    case "btnAgentHome":
                        if (kind!="agent") return false;
                        Line(Iris,3,15,16,4,29,15); Line(Iris,6,13,6,28,26,28,26,13);
                        Line(Iris,13,27,13,19,19,19,19,27); break;
                    case "menuAgentApi":
                        if (kind!="web") return false;
                        Line(Iris,9,9,3,16,9,23); Line(Iris,23,9,29,16,23,23);
                        Line(Iris,19,5,13,27); break;
                    case "menuAgentCloud":
                        if (kind!="web") return false;
                        using (var p = new GraphicsPath())
                        using (var pen = PenFor(Iris))
                        {
                            p.AddBezier(8,24,1,24,0,13,7,12);
                            p.AddBezier(7,12,9,2,23,3,24,13);
                            p.AddBezier(24,13,31,13,31,24,24,24);
                            g.DrawPath(pen,p);
                        }
                        Line(Iris,16,28,16,15); Line(Iris,11,20,16,15,21,20); break;
                    case "btnAgentBaidu": if (kind!="web") return false; Site("BD"); break;
                    case "btnAgentAliyun": if (kind!="web") return false; Site("AL"); break;
                    case "btnAgentWorkBuddy": if (kind!="web") return false; Site("W"); break;
                    case "btnAgentTrae": if (kind!="web") return false; Site("T"); break;
                    case "btnAgentQoder": if (kind!="web") return false; Site("Q"); break;
                    case "btnAgentDeepSeek": if (kind!="web") return false; Site("DS"); break;
                    case "btnAgentDoubao": if (kind!="web") return false; Site("DB"); break;
                    case "btnAgentKimi": if (kind!="web") return false; Site("K"); break;
                    case "btnAgentChatGPT": if (kind!="web") return false; Site("G"); break;
                    case "btnAgentClaude": if (kind!="web") return false; Site("C"); break;
                    case "btnAgentGemini": if (kind!="web") return false; Site("GE"); break;
                    case "menuAgentWorkflow":
                        if (kind!="document") return false;
                        Ring(Iris,7,7,4); Ring(Iris,25,25,4);
                        Line(Iris,11,7,22,7,22,16,10,16,10,25,21,25); break;
                    case "btnAgentReadme": if (kind!="document") return false; Book(Iris); Mark(Iris,"{ }"); break;
                    case "btnAgentUserGuide": if (kind!="document") return false; Book(Iris); Mark(Iris,"i"); break;
                    case "menuAgentCustomization": if (kind!="settings") return false; Sliders(); break;
                    case "btnAgentSort":
                        if (kind!="settings") return false;
                        Line(Iris,9,4,9,28,4,23); Line(Iris,9,28,14,23);
                        Line(Iris,17,6,29,6); Line(Iris,17,13,25,13); Line(Iris,17,20,21,20); break;
                    case "btnAgentNames":
                        if (kind!="settings") return false;
                        Symbol("A",Iris,11,16,17,19);
                        Line(Iris,22,5,28,5); Line(Iris,25,5,25,27); Line(Iris,22,27,28,27); break;
                    case "btnAgentFormats": if (kind!="settings") return false; Sliders(); Mark(Iris,"pen"); break;
                    case "btnAgentDialogSizes":
                        if (kind!="settings") return false;
                        Box(Iris,3,5,26,22); Line(Iris,3,11,29,11);
                        Line(Iris,19,23,25,17); break;
                    case "menuAgentExperiments":
                        if (kind!="settings") return false;
                        Line(Iris,10,4,22,4); Line(Iris,12,4,12,13,4,28,28,28,20,13,20,4);
                        Line(Iris,9,19,23,19); break;
                    case "btnAgentOcrPlaceholder": if (kind!="document") return false; Page(Iris); Mark(Iris,"A"); break;
                    case "btnAgentRequirements": if (kind!="document") return false; Page(Iris); Mark(Iris,"pen"); break;
                    default: return false;
                }
                return true;
            }
        }
    }
}
