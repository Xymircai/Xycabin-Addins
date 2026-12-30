using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace WordUpdater
{
    internal enum NumberOperation { AddThousands, Multiply100, Divide10000, AddPercent, AddWan }

    internal sealed class NumberFormatResult
    {
        internal int Changed, Ignored, Protected, Unchanged;
        internal bool NoSelection;
    }

    internal sealed class NumberEdit
    {
        internal int Start;
        internal string Original, Replacement;
    }

    internal static class NumberFormatRules
    {
        // Match dates as a whole, before monetary values. Consume malformed decimal
        // or grouping chains in one token to avoid converting only part of an ID.
        private static readonly Regex Tokens = new Regex(
            @"(?<protected>(?<![A-Za-z0-9_])[A-Za-z_]+[-.]?[0-9]+(?:[.,-][0-9]+)+" +
            @"|(?<![0-9])(?:[0-9]{4}[ \u3000]*年|[0-9]{1,2}[ \u3000]*[月日号])" +
            @"|(?<![0-9])(?:[0-9]{4}[-/][0-9]{1,2}(?:[-/][0-9]{1,2})?" +
            @"|[0-9]{1,2}[-/][0-9]{1,2}[-/][0-9]{2,4}" +
            @"|[0-9]{1,2}:[0-9]{2}(?::[0-9]{2})?)(?![0-9]))" +
            @"|[0-9]+(?:[,.][0-9]+)*|\.[0-9]+", RegexOptions.CultureInvariant);

        private static readonly Regex Valid = new Regex(
            @"\A(?:(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)(?:\.[0-9]+)?|\.[0-9]+)\z",
            RegexOptions.CultureInvariant);

        internal static void Find(string text, int offset, WordSpan selected, NumberOperation operation,
                                  NumberFormatResult result, List<NumberEdit> edits)
        {
            foreach (Match m in Tokens.Matches(text))
            {
                int start = m.Index, end = start + m.Length;
                if (offset + start >= selected.End) break;
                if (offset + end <= selected.Start) continue;
                if (offset + start < selected.Start || offset + end > selected.End ||
                    m.Groups["protected"].Success || !Valid.IsMatch(m.Value) || IsIdentifier(text, start, end))
                {
                    result.Ignored++;
                    continue;
                }
                string before = m.Value;
                string after = Format(before, operation, UnitAt(text, end));
                if (after == before) result.Unchanged++;
                else edits.Add(new NumberEdit { Start = offset + start, Original = before, Replacement = after });
            }
        }

        private static bool IsIdentifier(string text, int start, int end)
        {
            int left = start - 1, right = end;
            if (left >= 0 && ".-+".IndexOf(text[left]) >= 0) left--;
            if (right < text.Length && ".-".IndexOf(text[right]) >= 0) right++;
            return (left >= 0 && IsIdChar(text[left])) || (right < text.Length && IsIdChar(text[right]));
        }

        private static bool IsIdChar(char ch)
        {
            return ch == '_' || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z');
        }

        private static char UnitAt(string text, int index)
        {
            while (index < text.Length && " \u3000\u00a0)）".IndexOf(text[index]) >= 0) index++;
            return index == text.Length ? '\0' : text[index];
        }

        private static string Format(string value, NumberOperation operation, char unit)
        {
            // The matched core excludes signs and accounting parentheses so these
            // characters retain their exact appearance and their original font.
            if (operation == NumberOperation.AddPercent)
                return unit == '%' || unit == '％' ? value : value + "%";
            if (operation == NumberOperation.AddWan && (unit == '万' || unit == '萬')) return value;
            string plain = value.Replace(",", "");
            int point = plain.IndexOf('.');
            if (point < 0) point = plain.Length;
            if (operation == NumberOperation.AddThousands)
                return Group(plain.Substring(0, point)) + plain.Substring(point);
            string digits = plain.Replace(".", "");
            int places = operation == NumberOperation.Multiply100 ? 2 : -4;
            string fixedPoint = ToHundredths(digits, point + places + 2);
            string integer = fixedPoint.Substring(0, fixedPoint.Length - 2);
            bool wan = operation == NumberOperation.AddWan;
            if (wan || value.IndexOf(',') >= 0) integer = Group(integer);
            return integer + "." + fixedPoint.Substring(fixedPoint.Length - 2) + (wan ? "万" : "");
        }

        // Shift the decimal point using digits only. This preserves arbitrary
        // precision (including long pasted amounts) and rounds ties away from zero.
        private static string ToHundredths(string digits, int keep)
        {
            if (keep < 0) return "000";
            string kept = keep >= digits.Length ? digits.PadRight(keep, '0') : digits.Substring(0, keep);
            if (keep < digits.Length && digits[keep] >= '5')
            {
                char[] chars = ("0" + kept).ToCharArray();
                int i = chars.Length - 1;
                while (chars[i] == '9') chars[i--] = '0';
                chars[i]++;
                kept = new string(chars);
            }
            return kept.TrimStart('0').PadLeft(3, '0');
        }

        private static string Group(string integer)
        {
            if (integer.Length <= 3) return integer;
            var grouped = new StringBuilder();
            for (int i = 0; i < integer.Length; i++)
            {
                if (i > 0 && (integer.Length - i) % 3 == 0) grouped.Append(',');
                grouped.Append(integer[i]);
            }
            return grouped.ToString();
        }
    }
}
