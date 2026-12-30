using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text.RegularExpressions;

namespace WordUpdater
{
    [DataContract]
    internal sealed class TableBorder
    {
        // The actual WdLineStyle and WdLineWidth values (eighths of a point).
        internal static readonly int[] Styles = { 0, 1, 7, 2, 3, 4, 5, 6 };
        internal static readonly int[] Widths = { 2, 4, 6, 8, 12, 18, 24, 36, 48 };
        [DataMember] internal int Style, Width = 4, Color = 0x263953;
        internal bool Valid()
        {
            return Styles.Contains(Style) && Widths.Contains(Width) && Color >= 0 && Color <= 0xFFFFFF;
        }
    }

    [DataContract]
    internal sealed class TableTemplate
    {
        [DataMember] internal string Id = Guid.NewGuid().ToString("N"), Name = "新建方案";
        [DataMember] internal float Top, Bottom, Left = .19f, Right = .19f, MaxWidth = 18.5f, MinHeight = .7f;
        [DataMember] internal int WidthMode = 2, HeaderMode = 1, HeaderRows = 1;
        [DataMember] internal bool Repeat = true, KeepRows = true;
        // Top, left, bottom, right, inside horizontal/vertical, header bottom,
        // first column right, total top/bottom, subtotal top/bottom.
        [DataMember] internal TableBorder[] Edges;
        [DataMember] internal string Chinese = "宋体", Latin = "Times New Roman";
        [DataMember] internal float Size = 10.5f, Before, After, Spacing = 18;
        [DataMember] internal int LineRule = 4;
        [DataMember] internal bool Lines, BoldHead = true;
        [DataMember] internal int HeadInk = 0x182A42, HeadFill = -1, Stripe = -1;
        // Column, header, text, number, total label. WdParagraphAlignment and WdCellVerticalAlignment.
        [DataMember] internal int[] Horizontal = { 1, 1, 0, 2, 1 }, Vertical = { 1, 1, 1, 1, 1 };
        [DataMember] internal bool ColumnFirst, CenterIndex = true;
        [DataMember] internal string Totals = "合计、总计", Subtotals = "小计";
        [DataMember] internal int TotalLine = 2, SubLine = 1;
        [DataMember] internal bool BoldTotal = true, BoldSub, IncludeBold = true, IncludeLine;

        internal TableTemplate() { Preset(0); }

        internal void Preset(int kind)
        {
            Edges = Enumerable.Range(0, 12).Select(i => new TableBorder()).ToArray();
            if (kind == 3) return;
            if (kind == 0)
            {
                Edges[0].Style = Edges[2].Style = Edges[6].Style = 1;
                Edges[0].Width = Edges[2].Width = 12;
            }
            else
            {
                for (int i = 0; i < 6; i++)
                    if (kind == 1 || i % 2 == 0)
                        Edges[i] = new TableBorder { Style = 1, Color = 0x839AB3 };
            }
        }

        internal TableTemplate Copy()
        {
            var copy = TableJson.Decode<TableTemplate>(TableJson.Encode(this));
            copy.Id = Guid.NewGuid().ToString("N");
            return copy;
        }

        internal static Color Rgb(int color) { return Color.FromArgb(unchecked((int)0xFF000000) | color); }
        internal static bool SafeText(string value, int max)
        {
            return !string.IsNullOrWhiteSpace(value) && value.Length <= max && !value.Any(char.IsControl);
        }
        internal void Validate()
        {
            Guid key;
            if (!Guid.TryParseExact(Id, "N", out key) || !SafeText(Name, 48) ||
                !SafeText(Chinese, 64) || !SafeText(Latin, 64) ||
                !SafeText(Totals, 120) || !SafeText(Subtotals, 120) ||
                !Keywords(Totals).Any() || !Keywords(Subtotals).Any() ||
                !(new[] { Top, Bottom, Left, Right }.All(v => v >= 0 && v <= 5)
                  && MaxWidth >= .1f && MaxWidth <= 55 && MinHeight >= 0 && MinHeight <= 55
                  && Size >= 5 && Size <= 96 && Before >= 0 && Before <= 100 && After >= 0 && After <= 100
                  && Spacing >= .1f && Spacing <= 200) ||
                WidthMode < 0 || WidthMode > 3 || HeaderMode < 0 || HeaderMode > 2 || HeaderRows < 1 || HeaderRows > 50 ||
                LineRule < 0 || LineRule > 5 || TotalLine < 0 || TotalLine > 2 || SubLine < 0 || SubLine > 2 ||
                HeadInk < 0 || new[] { HeadInk, HeadFill, Stripe }.Any(v => v < -1 || v > 0xFFFFFF) ||
                Horizontal == null || Horizontal.Length != 5 || Horizontal.Any(v => v < 0 || v > 3) ||
                Vertical == null || Vertical.Length != 5 || Vertical.Any(v => v != 0 && v != 1 && v != 3) ||
                Edges == null || Edges.Length != 12 || Edges.Any(b => b == null || !b.Valid()))
                throw new InvalidDataException("表格方案中有缺失或超出范围的参数，请检查名称、字体、关键词及格式。");
        }

        private static readonly Regex Number = new Regex(
            @"^(?:[-—–]|(?:[-+−]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|[-+−]?\.\d+)(?:[%％]|万)?)$",
            RegexOptions.CultureInvariant);
        internal static bool Numeric(string value)
        {
            value = value.Trim().Replace('，', ',');
            if (value.Length > 2 && ((value[0] == '(' && value.EndsWith(")")) || (value[0] == '（' && value.EndsWith("）"))))
                value = value.Substring(1, value.Length - 2).Trim();
            return Number.IsMatch(value);
        }
        internal static IEnumerable<string> Keywords(string value)
        {
            return value.Split(new[] { '、', '/', ',', '，', ';', '；', '|' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(v => Regex.Replace(v, @"\s+", "")).Where(v => v.Length > 0);
        }
        internal int Summary(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return 0;
            value = Regex.Replace(value, @"\s+", "");
            return Keywords(Subtotals).Any(value.Contains) ? 2 : Keywords(Totals).Any(value.Contains) ? 1 : 0;
        }
        internal int Alignment(bool head, bool first, bool label, bool number)
        {
            if (head) return first && ColumnFirst ? 0 : 1;
            return label ? 4 : first ? 0 : number ? 3 : 2;
        }
        internal bool Bold(bool head, int summary, bool label)
        {
            return head ? BoldHead : (!label || IncludeBold) && (summary == 1 ? BoldTotal : summary == 2 && BoldSub);
        }
        internal int Underline(int summary, bool label)
        {
            return label && !IncludeLine ? 0 : summary == 1 ? TotalLine : summary == 2 ? SubLine : 0;
        }
    }

    [DataContract]
    internal sealed class TableLibrary
    {
        [DataMember] internal int Version = 1;
        [DataMember] internal string ActiveId;
        [DataMember] internal List<TableTemplate> Items = new List<TableTemplate>();
        internal TableTemplate Active { get { return Items.First(t => t.Id == ActiveId); } }
        internal static TableLibrary Defaults()
        {
            // Stable IDs, including before the first save, so Ribbon choices survive reloads.
            var first = new TableTemplate { Id = "6a362e3a2ddf40a99e05e9a60ac46610", Name = "标准三线表" };
            var grid = new TableTemplate { Id = "6a362e3a2ddf40a99e05e9a60ac46611", Name = "审计全框线表",
                HeadInk = 0xFFFFFF, HeadFill = 0x365D98, Stripe = 0xF0F5FC, Chinese = "微软雅黑", Latin = "Arial" };
            grid.Preset(1);
            var notes = new TableTemplate { Id = "6a362e3a2ddf40a99e05e9a60ac46612", Name = "紧凑附注表",
                HeadFill = 0xE5ECF4, Size = 9, MinHeight = .52f, Spacing = 14, Left = .1f, Right = .1f, WidthMode = 1 };
            notes.Preset(2);
            return new TableLibrary { Items = { first, grid, notes }, ActiveId = first.Id };
        }

        internal void Validate()
        {
            if (Version != 1 || Items == null || Items.Count > RibbonConfig.TableTemplateLimit ||
                Items.Any(t => t == null) || !Items.Any(t => t.Id == ActiveId) ||
                Items.Select(t => t.Id).Distinct().Count() != Items.Count ||
                Items.Select(t => t.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count() != Items.Count)
                throw new InvalidDataException("表格方案库缺少默认方案、版本不兼容或有重名。");
            foreach (var item in Items) item.Validate();
        }

        internal void Add(TableTemplate item)
        {
            if (Items.Count >= RibbonConfig.TableTemplateLimit)
                throw new InvalidOperationException("最多可保存 " + RibbonConfig.TableTemplateLimit + " 套方案，请先导出并删除闲置方案。");
            item.Validate();
            item.Id = Guid.NewGuid().ToString("N");
            string original = item.Name;
            for (int n = 2; Items.Any(t => string.Equals(t.Name, item.Name, StringComparison.OrdinalIgnoreCase)); n++)
                item.Name = original.Substring(0, Math.Min(40, original.Length)) + " (" + n + ")";
            Items.Add(item);
            ActiveId = item.Id;
        }
    }

    internal static class TableJson
    {
        private const int Limit = 4 * 1024 * 1024;

        internal static byte[] Encode<T>(T value)
        {
            using (var stream = new MemoryStream())
            {
                new DataContractJsonSerializer(typeof(T)).WriteObject(stream, value);
                if (stream.Length > Limit) throw new InvalidDataException("表格方案库超过 4 MB，请导出并精简方案。");
                return stream.ToArray();
            }
        }
        internal static T Decode<T>(byte[] bytes) where T : class
        {
            using (var stream = new MemoryStream(bytes))
            {
                var result = new DataContractJsonSerializer(typeof(T)).ReadObject(stream) as T;
                if (result == null) throw new InvalidDataException("表格方案为空。");
                return result;
            }
        }
        internal static T Read<T>(string path) where T : class
        {
            var file = new FileInfo(path);
            if (file.Length > Limit) throw new InvalidDataException("表格方案文件超过 4 MB。");
            return Decode<T>(File.ReadAllBytes(path));
        }
        internal static void Write<T>(string path, T value)
        {
            var bytes = Encode(value);
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.WriteAllBytes(temp, bytes);
                if (File.Exists(path)) File.Replace(temp, path, null);
                else File.Move(temp, path);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }
    }
}
