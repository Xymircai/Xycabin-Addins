using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace Excel_Iterate
{
    // =====================================================================
    // 往来抵消 —— 两张输出表的纯核（零 COM 零 WinForms，探针可注入假数据）
    //
    // 源表「往来明细表」：用户选列 → 截止日（取前 4 位作年度）、核算主体、
    // 科目、对方单位、是否合并内关联方、审定数。
    //
    // 产出两张表：
    //   ① 往来抵消差异：数据驱动的公司对 × 年度 × 3 个科目对，
    //      按「净额法」取数：资产端 = 债权方对债务方的资产净额（资产−负债），
    //      负债端 = 债务方对债权方的负债净额（负债−资产），
    //      抵消=MIN(资产端,负债端)，差额=资产端−负债端，并按净额关系写备注。
    //      净额计算过程以四列显式展示（债权方资产/负债余额、债务方资产/负债余额），
    //      净额列引用本行四列做减法（资产端 = G−H、负债端 = K−J）。
    //   ② 往来抵消结果：与「收入抵消结果」同构的矩阵式底稿，
    //      每个有金额科目对 2 行（债权方贷资产科目 / 债务方借负债科目），
    //      仅当抵消金额不为 0 时才输出；同一（主体,对方,科目）跨多年度
    //      合并为一行，金额分列到各年度列。
    //
    // 取数口径（净额法）：
    //   资产端账面净额 = 债权方互指债务方、科目=资产科目 的审定数 − 科目=负债科目 的审定数
    //   负债端账面净额 = 债务方互指债权方、科目=负债科目 的审定数 − 科目=资产科目 的审定数
    //   债权方 = 净额(资产−负债)较大的一方（动态判定）；净额保留真实符号（允许为负，不再钳制为 0）。
    //
    // 设计取向：与收入成本的矩阵核（EliminationMatrix.cs）并列而非交织——
    // 往来抵消的「组内行数随科目对数量变化」，若塞进固定模板机制会破坏
    // TemplateCount/GroupStride 的既有假设。这里复用 MatrixColumn/MatrixRow/
    // MatrixAmount 等类型与 Host 的写入链路，但构建逻辑独立。
    // =====================================================================

    /// <summary>一个科目对（资产科目 ↔ 负债科目）。</summary>
    public sealed class DiffAccountPair
    {
        public string Asset = "";
        public string Liability = "";
        /// <summary>源表可能的别名（源表科目名与输出名不一致时用）。</summary>
        public string AssetAlias = "";
        public string LiabilityAlias = "";

        internal DiffAccountPair(string asset, string liability, string assetAlias, string liabilityAlias)
        {
            Asset = asset; Liability = liability;
            AssetAlias = assetAlias; LiabilityAlias = liabilityAlias;
        }
    }

    /// <summary>差异表的一行。</summary>
    public sealed class EliminationDiffRow
    {
        public int Index;
        public string Year = "";
        /// <summary>核算主体（债权方）。</summary>
        public string Creditor = "";
        /// <summary>对方单位（债务方）。</summary>
        public string Debtor = "";
        public string AssetAccount = "";
        public string LiabilityAccount = "";
        public MatrixAmount Asset;      // 资产端账面净额(审定数)
        public MatrixAmount Liability;  // 负债端账面净额(审定数)
        public MatrixAmount Offset;     // 抵消金额(以小抵大)
        public MatrixAmount Difference; // 差额(资产-负债)
        /// <summary>债权方资产余额（G 列）：债权方对债务方的资产科目审定数。</summary>
        public MatrixAmount CreditorAsset;
        /// <summary>债权方负债余额（H 列）：债权方对债务方的负债科目审定数。</summary>
        public MatrixAmount CreditorLiability;
        /// <summary>债务方资产余额（J 列）：债务方对债权方的资产科目审定数。</summary>
        public MatrixAmount DebtorAsset;
        /// <summary>债务方负债余额（K 列）：债务方对债权方的负债科目审定数。</summary>
        public MatrixAmount DebtorLiability;
        /// <summary>坏账准备抵消额：债权方被抵消的资产科目对应的坏账准备（全额，AM 列）。</summary>
        public decimal BadDebt;
        /// <summary>收入成本抵消差异表：未对外销售比例展示文本（如 20% 或 —）。</summary>
        public string RatioDisplay = "—";
        /// <summary>收入成本抵消差异表：未实现内部交易损益 U。</summary>
        public MatrixAmount Unrealized;
        /// <summary>收入成本抵消差异表：抵消营业成本（= 抵消金额 − U）。</summary>
        public MatrixAmount OffsetCost;
        /// <summary>收入成本抵消结果表引用的未实现损益跨表地址与抵消成本跨表地址。</summary>
        public string UnrealizedReference;
        public string OffsetCostReference;
        public string Note = "";
        /// <summary>
        /// 供「结果表」使用的跨表引用公式：='差异表'!M&lt;本行号&gt;（M 列即差异表的抵消金额列）。
        /// 结果表不能复用 Offset.Formula——那是差异表内部的 =MIN(I?,L?)，
        /// 而结果表的 G/H 是年度金额列、行号也不同，复用会引用错乱（实机验收发现）。
        /// </summary>
        public string OffsetReference;
        public int RowNumber;
        /// <summary>所属主体对序号（空行粒度用）。</summary>
        public int GroupIndex;
    }

    /// <summary>「往来抵消差异 / 收入抵消差异」表。</summary>
    public sealed class EliminationDiffTable
    {
        public static readonly string[] Headers = new string[]
        {
            "序号", "年度", "核算主体(债权方)", "对方单位(债务方)", "资产科目", "负债科目",
            "债权方资产余额", "债权方负债余额", "资产端账面净额(审定数)",
            "债务方资产余额", "债务方负债余额", "负债端账面净额(审定数)",
            "抵消金额(以小抵大)", "差额(资产-负债)", "备注"
        };

        public static readonly string[] RevenueHeaders = new string[]
        {
            "序号", "年度", "核算主体(销售方)", "对方单位(采购方)",
            "销售方收入", "采购方成本", "抵消金额(以小抵大)", "差额(收入-成本)",
            "未对外销售比例", "未实现内部交易损益", "抵消营业成本", "备注"
        };

        public static readonly int[] ReceivableMoneyColumns = new int[] { 6, 7, 8, 9, 10, 11, 12, 13 };
        public static readonly int[] RevenueMoneyColumns = new int[] { 4, 5, 6, 7, 9, 10 };

        public EliminationKind Kind = EliminationKind.Receivable;
        public List<string> Years = new List<string>();
        public List<EliminationDiffRow> Rows = new List<EliminationDiffRow>();
        public List<string> Warnings = new List<string>();
        public List<string> Errors = new List<string>();
        public int GroupCount;
        /// <summary>每个 (主体对 × 年度) 的行数 = 科目对数量（收入成本抵消为 1）。</summary>
        public int RowsPerYear = 3;
        public int GapRows;
        public int MatchedRows;
        public int FilteredRows;
        public int SkippedRows;

        public string[] ActiveHeaders { get { return Kind == EliminationKind.RevenueCost ? RevenueHeaders : Headers; } }
        public int[] MoneyColumns { get { return Kind == EliminationKind.RevenueCost ? RevenueMoneyColumns : ReceivableMoneyColumns; } }
        public int ColumnCount { get { return ActiveHeaders.Length; } }
        public int RowCount { get { return Rows.Count; } }
    }

    /// <summary>解析后的真实主体层级路径（层级结构列为可选非数字前缀 + 数字段加连字符，如 ！02-01-；主体名来自核算主体列）。</summary>
    internal sealed class EliminationHierarchyNode
    {
        internal string Entity = "";
        internal string Raw = "";
        internal string DecorationPrefix = "";
        internal int[] Tokens = new int[0];
        internal string Key = "";
        internal string DisplayPath = "";
        internal int Level { get { return Tokens.Length; } }
    }

    /// <summary>一个合并报表作用域的纯计算结果。</summary>
    internal sealed class EliminationScopeResult
    {
        internal string ScopeEntity = "";
        internal string ReportName = "";
        internal string SheetPrefix = "";
        internal int Level;
        internal List<string> Members = new List<string>();
        internal List<EliminationRow> Rows = new List<EliminationRow>();
        internal MatrixOptions Options;
        internal EliminationDiffTable Diff;
        internal EliminationMatrix Matrix;
    }

    /// <summary>层级结构解析后的多作用域构建结果。</summary>
    internal sealed class EliminationScopeSet
    {
        internal List<EliminationScopeResult> Scopes = new List<EliminationScopeResult>();
        internal List<string> Errors = new List<string>();
        internal List<string> Warnings = new List<string>();
        internal List<EliminationRow> FilteredRows = new List<EliminationRow>();
        internal string DecorationPrefix = "";
        /// <summary>全部有效原始主体的往来差异表（集团往来差异汇总表，不含结果表）。</summary>
        internal EliminationDiffTable GroupSummaryDiff;
    }

    /// <summary>层级结构数字路径解析、分组键与排序（零 COM 纯逻辑）。</summary>
    internal static class EliminationHierarchy
    {
        internal static bool TryParse(string raw, out EliminationHierarchyNode node, out string error)
        {
            node = null; error = "";
            string s = (raw ?? "").Trim();
            if (s.Length == 0) { error = "层级编码为空"; return false; }
            string[] parts = s.Split('-');
            int count = parts.Length;
            if (count > 0 && parts[count - 1].Trim().Length == 0) count--;
            if (count == 0) { error = "层级编码为空"; return false; }
            List<int> tokens = new List<int>();
            string decoration = "";
            for (int i = 0; i < count; i++)
            {
                string part = parts[i].Trim();
                if (part.Length == 0) { error = "层级编码含有空段"; return false; }
                if (i == 0)
                {
                    int firstDigit = 0;
                    while (firstDigit < part.Length && !(part[firstDigit] >= '0' && part[firstDigit] <= '9')) firstDigit++;
                    if (firstDigit >= part.Length)
                    {
                        error = "层级编码缺少数字层级段";
                        return false;
                    }
                    decoration = part.Substring(0, firstDigit);
                    part = part.Substring(firstDigit);
                }
                int value;
                if (!int.TryParse(part, NumberStyles.None, CultureInfo.InvariantCulture, out value))
                {
                    error = "层级编码应为可选非数字前缀加数字段与“-”（如 01-、！02-01-），不能填写公司名称或旧格式编码";
                    return false;
                }
                tokens.Add(value);
            }
            EliminationHierarchyNode result = new EliminationHierarchyNode();
            result.Raw = s;
            result.DecorationPrefix = decoration;
            result.Tokens = tokens.ToArray();
            result.Key = KeyOf(result.Tokens);
            result.DisplayPath = FormatPath(result.Tokens);
            node = result;
            return true;
        }

        internal static string SanitizeSheetPrefix(string value)
        {
            StringBuilder sb = new StringBuilder();
            foreach (char c in (value ?? "").Trim())
            {
                if (c < ' ' || c == ':' || c == '\\' || c == '/' || c == '?' || c == '*' || c == '[' || c == ']')
                    sb.Append('_');
                else sb.Append(c);
            }
            string text = sb.ToString().Trim('\'', ' ');
            return text.Length == 0 ? "层级" : text;
        }

        internal static string KeyOf(int[] tokens, int length = -1)
        {
            int count = length < 0 ? tokens.Length : length;
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < count; i++)
            {
                if (i > 0) sb.Append('-');
                sb.Append(tokens[i].ToString(CultureInfo.InvariantCulture));
            }
            return sb.ToString();
        }

        internal static string FormatPath(int[] tokens, int length = -1)
        {
            int count = length < 0 ? tokens.Length : length;
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < count; i++)
                sb.Append(tokens[i].ToString("00", CultureInfo.InvariantCulture)).Append('-');
            return sb.ToString();
        }

        internal static string FormatPrefix(int[] prefix, int length)
        {
            return length <= 0 ? "00-" : FormatPath(prefix, length);
        }

        internal static bool HasPrefix(int[] tokens, int[] prefix, int prefixLength)
        {
            if (tokens.Length <= prefixLength) return false;
            for (int i = 0; i < prefixLength; i++)
                if (tokens[i] != prefix[i]) return false;
            return true;
        }

        internal static bool IsParentToken(int[] tokens, int[] prefix, int prefixLength)
        {
            if (tokens.Length != prefixLength + 1 || tokens[prefixLength] != 1) return false;
            for (int i = 0; i < prefixLength; i++)
                if (tokens[i] != prefix[i]) return false;
            return true;
        }

        internal static int CompareTokens(int[] a, int[] b)
        {
            int length = Math.Min(a.Length, b.Length);
            for (int i = 0; i < length; i++)
            {
                int c = a[i].CompareTo(b[i]);
                if (c != 0) return c;
            }
            return a.Length.CompareTo(b.Length);
        }

        internal static int ComparePrefixes(int[] a, int[] b)
        {
            int c = a.Length.CompareTo(b.Length);
            if (c != 0) return c;
            return CompareTokens(a, b);
        }

        /// <summary>两个数字层级路径的公共前缀长度（最近共同父分组层级）。</summary>
        internal static int CommonPrefixLength(int[] a, int[] b)
        {
            if (a == null || b == null) return 0;
            int count = Math.Min(a.Length, b.Length);
            int i = 0;
            while (i < count && a[i] == b[i]) i++;
            return i;
        }

        /// <summary>判断两主体的最近共同父分组是否为指定前缀（用于逐级抵消行归属）。</summary>
        internal static bool MatchesCommonPrefix(int[] a, int[] b, int[] prefix)
        {
            if (a == null || b == null || prefix == null) return false;
            if (CommonPrefixLength(a, b) != prefix.Length) return false;
            for (int i = 0; i < prefix.Length; i++)
                if (a[i] != prefix[i]) return false;
            return true;
        }
    }

    /// <summary>往来抵消构建器。</summary>
    public static class EliminationDiffBuilder
    {
        /// <summary>坏账准备抵消的借/贷科目与占位符。</summary>
        internal const string BadDebtAccountName = "坏账准备";
        internal const string BadDebtMgmtAccountName = "管理费用";
        internal const string BadDebtMgmtCustomer = "—";      // 贷管理费用无对方单位，B 列占位符
        internal const string BadDebtAdjustment = "坏账准备抵消";

        /// <summary>三个科目对（顺序即行序）。</summary>
        public static IList<DiffAccountPair> Pairs()
        {
            List<DiffAccountPair> list = new List<DiffAccountPair>();
            list.Add(new DiffAccountPair("应收账款", "应付账款", "", ""));
            list.Add(new DiffAccountPair("其他应收款", "其他应付款", "", ""));
            // 源表实际科目为「预付款项 / 预收款项」，输出按样张名写「预付账款 / 合同负债」
            list.Add(new DiffAccountPair("预付账款", "合同负债", "预付款项", "预收款项"));
            return list;
        }

        /// <summary>
        /// 主构建：筛条件列 → 数据驱动收集公司对 + 归集金额 → 净额法
        /// （每个公司对 × 年度 × 科目对：双向四口径 → 净额 → 动态债权方 → 抵消/差额/备注）。
        /// </summary>
        public static void Build(IList<EliminationRow> rows, IList<EliminationColumn> columns,
            MatrixOptions options, out EliminationDiffTable diff, out EliminationMatrix result)
        {
            diff = new EliminationDiffTable();
            result = new EliminationMatrix();
            if (rows == null || columns == null) return;
            if (options == null) options = new MatrixOptions();

            Letters letters = new Letters(columns);

            // ---- ① 筛选 + 数据驱动收集公司对 + 归集金额 ----
            // key = 主体|对方(规范名)|年度|科目 → 金额
            Dictionary<string, decimal> sums = new Dictionary<string, decimal>(StringComparer.Ordinal);
            // key = 主体|对方(规范名)|年度|科目 → 坏账准备（AM 列，可选映射）
            Dictionary<string, decimal> badDebtSums = new Dictionary<string, decimal>(StringComparer.Ordinal);
            bool hasBadDebtColumn = EliminationEngine.HasRole(columns, EliminationRole.BadDebt);
            List<string> years = new List<string>();
            HashSet<string> accountValues = new HashSet<string>(StringComparer.Ordinal);
            // 数据驱动配对：真实出现过的无序公司对（规范名，排序去重）
            HashSet<string> pairSet = new HashSet<string>(StringComparer.Ordinal);

            for (int i = 0; i < rows.Count; i++)
            {
                EliminationCancellation.Check();
                EliminationRow row = rows[i];
                if (options.HasConditionColumn)
                {
                    string actual = Text(row, EliminationRole.Condition).Trim();
                    if (!EliminationEngine.IsConditionIncluded(actual))
                    { diff.FilteredRows++; continue; }
                }
                string entity = Text(row, EliminationRole.Entity);
                string party = Text(row, EliminationRole.Counterparty);
                string account = Text(row, EliminationRole.Account).Trim();
                string year = EliminationMatrixBuilder.ParseYear(Text(row, EliminationRole.Deadline));
                decimal amount;
                if (!EliminationEngine.TryParseAmount(Text(row, EliminationRole.Amount), out amount))
                    amount = 0m;

                if (entity.Length == 0 || year == null)
                { diff.SkippedRows++; continue; }
                if (!years.Contains(year)) years.Add(year);
                if (account.Length > 0 && !accountValues.Contains(account)) accountValues.Add(account);

                // 数据驱动配对：只记真实存在、且非自配的无序公司对
                if (party.Length > 0 && entity != party)
                {
                    string pk = string.Compare(entity, party, StringComparison.Ordinal) <= 0
                        ? entity + "\u0001" + party
                        : party + "\u0001" + entity;
                    if (!pairSet.Contains(pk)) pairSet.Add(pk);
                }

                string key = entity + "\u0001" + party + "\u0001" + year + "\u0001" + account;
                decimal prior;
                sums.TryGetValue(key, out prior);
                sums[key] = prior + amount;

                // 坏账准备（AM 列，可选映射；仅当该行有坏账准备时归集）
                if (hasBadDebtColumn)
                {
                    decimal badDebt;
                    if (EliminationEngine.TryParseAmount(Text(row, EliminationRole.BadDebt), out badDebt) && badDebt != 0m)
                    {
                        decimal bdPrior;
                        badDebtSums.TryGetValue(key, out bdPrior);
                        badDebtSums[key] = bdPrior + badDebt;
                    }
                }
                diff.MatchedRows++;
            }

            if (pairSet.Count == 0)
            {
                diff.Errors.Add("符合条件的核算主体不足 2 个，无法生成往来抵消表。");
                return;
            }
            years.Sort(CompareYearDesc);
            diff.Years = years;
            result.Years = years;

            // ---- ② 公司对排序（按规范名）后，逐对 × 年度 × 科目对 → 净额法 ----
            IList<DiffAccountPair> pairs = Pairs();
            diff.RowsPerYear = pairs.Count;
            diff.GapRows = options.GroupGap;
            List<string[]> orderedPairs = new List<string[]>();
            foreach (string pk in pairSet) orderedPairs.Add(pk.Split('\u0001'));
            orderedPairs.Sort(delegate(string[] x, string[] y)
            {
                int c = string.Compare(x[0], y[0], StringComparison.Ordinal);
                return c != 0 ? c : string.Compare(x[1], y[1], StringComparison.Ordinal);
            });

            int groupIndex = 0;
            int rowNumber = 1;   // 差异表第 1 行是表头，数据从第 2 行起
            int sequence = 0;

            foreach (string[] pair in orderedPairs)
            {
                EliminationCancellation.Check();
                string first = pair[0];
                string second = pair[1];
                for (int y = 0; y < years.Count; y++)
                {
                    EliminationCancellation.Check();
                    for (int p = 0; p < pairs.Count; p++)
                    {
                        EliminationCancellation.Check();
                        DiffAccountPair pairAcc = pairs[p];
                        string assetAcc = SourceAccount(accountValues, pairAcc.Asset, pairAcc.AssetAlias);
                        string liabAcc = SourceAccount(accountValues, pairAcc.Liability, pairAcc.LiabilityAlias);

                        // 双向四口径（精确匹配）
                        decimal aAsset = DirectionalSum(sums, first, second, years[y], assetAcc);
                        decimal aLiab = DirectionalSum(sums, first, second, years[y], liabAcc);
                        decimal bAsset = DirectionalSum(sums, second, first, years[y], assetAcc);
                        decimal bLiab = DirectionalSum(sums, second, first, years[y], liabAcc);

                        decimal netA = aAsset - aLiab;   // 第一公司净额（>0 = 净债权方）
                        decimal netB = bAsset - bLiab;   // 第二公司净额

                        // 动态判定债权方/债务方；净额 = 债权方资产−负债 / 债务方负债−资产，允许为负（真实展示）
                        string creditor, debtor;
                        decimal assetNet, liabilityNet;
                        decimal cAsset, cLiab, dAsset, dLiab;
                        if (netA >= netB)
                        {
                            creditor = first; debtor = second;
                            assetNet = netA; liabilityNet = -netB;
                            cAsset = aAsset; cLiab = aLiab; dAsset = bAsset; dLiab = bLiab;
                        }
                        else
                        {
                            creditor = second; debtor = first;
                            assetNet = netB; liabilityNet = -netA;
                            cAsset = bAsset; cLiab = bLiab; dAsset = aAsset; dLiab = aLiab;
                        }

                        // 抵消金额 = 两侧净额的较小者；任一侧为负（净负债）则无可抵消，记 0。
                        decimal offset = Math.Max(0m, Math.Min(assetNet, liabilityNet));
                        decimal difference = assetNet - liabilityNet;

                        // 坏账准备抵消（联动：仅被抵消的资产科目、债权方坏账准备，全额）
                        decimal badDebt = 0m;
                        if (hasBadDebtColumn && offset > 0m)
                            badDebtSums.TryGetValue(
                                creditor + "\u0001" + debtor + "\u0001" + years[y] + "\u0001" + assetAcc, out badDebt);

                        sequence++;
                        rowNumber++;
                        EliminationDiffRow line = new EliminationDiffRow();
                        line.Index = sequence;
                        line.Year = years[y];
                        line.Creditor = creditor;
                        line.Debtor = debtor;
                        line.AssetAccount = pairAcc.Asset;
                        line.LiabilityAccount = pairAcc.Liability;
                        line.RowNumber = rowNumber;
                        line.GroupIndex = groupIndex;
                        line.BadDebt = badDebt;
                        // 净额计算过程四列：债权方/债务方各自的方向合计
                        line.CreditorAsset = MakeCell(cAsset,
                            DirectionalSumFormula(options, letters, years[y], assetAcc, creditor, debtor));
                        line.CreditorLiability = MakeCell(cLiab,
                            DirectionalSumFormula(options, letters, years[y], liabAcc, creditor, debtor));
                        line.DebtorAsset = MakeCell(dAsset,
                            DirectionalSumFormula(options, letters, years[y], assetAcc, debtor, creditor));
                        line.DebtorLiability = MakeCell(dLiab,
                            DirectionalSumFormula(options, letters, years[y], liabAcc, debtor, creditor));
                        // 净额列引用本行四列做减法：资产端 = 债权方资产 − 债权方负债；负债端 = 债务方负债 − 债务方资产
                        line.Asset = MakeCell(assetNet, NetSubFormula(rowNumber, "G", "H"));
                        line.Liability = MakeCell(liabilityNet, NetSubFormula(rowNumber, "K", "J"));
                        line.Offset = MakeCell(offset, OffsetFormula(rowNumber));
                        line.Difference = MakeCell(difference, DifferenceFormula(rowNumber));
                        line.OffsetReference = OffsetRef(SheetNameOf(options), rowNumber);
                        line.Note = NoteFor(assetNet, liabilityNet, difference);
                        diff.Rows.Add(line);
                    }
                }
                groupIndex++;
                // 每个公司对结束后空 N 行
                rowNumber += options.GroupGap > 0 ? options.GroupGap : 0;
            }
            diff.GroupCount = groupIndex;

            // ---- ③ 结果表：仅输出抵消金额不为 0 的科目对 ----
            BuildResult(result, diff, pairs, options);
            return;
        }

        internal delegate void ScopeBuilderDelegate(IList<EliminationRow> rows,
            IList<EliminationColumn> columns, MatrixOptions options,
            out EliminationDiffTable diff, out EliminationMatrix result);

        /// <summary>
        /// 统一采集「核算主体层级」与「客商主体层级」：仅处理通过条件列过滤的参与行。
        /// 两列可任选映射或同时映射，解析后的节点统一进入 byEntity；留空、非法、同主体不一致、前缀不一致均按行记录错误。
        /// </summary>
        internal sealed class HierarchyCollector
        {
            internal readonly Dictionary<string, EliminationHierarchyNode> ByEntity =
                new Dictionary<string, EliminationHierarchyNode>(StringComparer.Ordinal);
            private readonly Dictionary<string, EliminationHierarchyNode> byPath =
                new Dictionary<string, EliminationHierarchyNode>(StringComparer.Ordinal);
            private readonly Dictionary<string, string> origins =
                new Dictionary<string, string>(StringComparer.Ordinal);
            private readonly List<string> errors;
            private readonly bool mapEntity, mapParty;
            private string commonDecoration;
            private bool decorationMismatchReported;

            internal HierarchyCollector(IList<EliminationColumn> columns, List<string> errors)
            {
                this.errors = errors ?? new List<string>();
                mapEntity = EliminationEngine.HasRole(columns, EliminationRole.Hierarchy);
                mapParty = EliminationEngine.HasRole(columns, EliminationRole.CounterpartyHierarchy);
            }

            internal string Decoration { get { return commonDecoration ?? ""; } }

            internal void AddRow(EliminationRow row)
            {
                if (mapEntity)
                {
                    string entity = Text(row, EliminationRole.Entity);
                    if (entity.Length > 0)
                        Collect(row, entity, EliminationRole.Hierarchy, Text(row, EliminationRole.Hierarchy), "核算主体");
                }
                if (mapParty)
                {
                    string party = Text(row, EliminationRole.Counterparty);
                    if (party.Length > 0)
                        Collect(row, party, EliminationRole.CounterpartyHierarchy, Text(row, EliminationRole.CounterpartyHierarchy), "客商");
                }
            }

            private void Collect(EliminationRow row, string name, EliminationRole role, string raw, string ownerLabel)
            {
                string roleName = EliminationEngine.RoleText(role);
                EliminationHierarchyNode node;
                string error;
                if (!EliminationHierarchy.TryParse(raw, out node, out error))
                {
                    errors.Add("第" + row.SourceRow + "行" + ownerLabel + "「" + name + "」" + roleName
                        + "「" + raw + "」无法解析：" + error);
                    return;
                }
                if (commonDecoration == null) commonDecoration = node.DecorationPrefix;
                else if (!string.Equals(commonDecoration, node.DecorationPrefix, StringComparison.Ordinal) && !decorationMismatchReported)
                {
                    errors.Add("第" + row.SourceRow + "行" + roleName + "「" + raw + "」开头前缀「" + node.DecorationPrefix
                        + "」与其他行前缀「" + commonDecoration + "」不一致；同一来源表请统一使用相同非数字前缀或均不加。");
                    decorationMismatchReported = true;
                }
                node.Entity = name;
                EliminationHierarchyNode prior;
                if (ByEntity.TryGetValue(name, out prior))
                {
                    if (prior.Key != node.Key)
                    {
                        string origin;
                        if (!origins.TryGetValue(name, out origin)) origin = roleName + "「" + prior.Raw + "」";
                        errors.Add("主体「" + name + "」存在不一致的层级编码：" + origin
                            + "与第" + row.SourceRow + "行" + roleName + "「" + raw + "」。");
                    }
                    return;
                }
                ByEntity[name] = node;
                origins[name] = "第" + row.SourceRow + "行" + roleName + "「" + raw + "」";
                EliminationHierarchyNode samePath;
                if (byPath.TryGetValue(node.Key, out samePath))
                    errors.Add("层级结构「" + node.DisplayPath + "」重复用于主体「" + samePath.Entity + "」与「" + name + "」。");
                else byPath[node.Key] = node;
            }
        }

        /// <summary>
        /// 层级结构模式：层级列写数字段路径（如 01-、01-01-），核算主体为真实公司名称。
        /// 同一父分组下至少两家被合并主体时生成合并范围；有下级时该层级只作虚拟分组编码，
        /// 不再对应单独的主体行（主体与下级并存时阻断）。单个主体归属到其与对方的最近共同父分组，
        /// 逐级只抵消一次；00 根范围仅保留分属不同第一层组的原始主体行，{集团往来差异汇总表}
        /// 额外保留全部有效原始主体之间的差异。
        /// </summary>
        internal static EliminationScopeSet BuildScopes(IList<EliminationRow> rows,
            IList<EliminationColumn> columns, MatrixOptions options)
        {
            return BuildScopesCore(rows, columns, options, Build,
                "该合并主体范围内没有符合条件的内部往来行。", "集团往来差异汇总表");
        }

        internal static EliminationScopeSet BuildScopesCore(IList<EliminationRow> rows,
            IList<EliminationColumn> columns, MatrixOptions options,
            ScopeBuilderDelegate builder, string emptyScopeWarning, string summaryTitle)
        {
            EliminationScopeSet set = new EliminationScopeSet();
            if (rows == null || columns == null) return set;
            if (options == null) options = new MatrixOptions();
            foreach (EliminationRow row in rows)
            {
                EliminationCancellation.Check();
                if (options.HasConditionColumn)
                {
                    string actual = Text(row, EliminationRole.Condition).Trim();
                    if (!EliminationEngine.IsConditionIncluded(actual)) continue;
                }
                set.FilteredRows.Add(row);
            }

            List<string> parseErrors = new List<string>();
            HierarchyCollector collector = new HierarchyCollector(columns, parseErrors);
            foreach (EliminationRow row in set.FilteredRows)
            {
                EliminationCancellation.Check();
                collector.AddRow(row);
            }
            Dictionary<string, EliminationHierarchyNode> byEntity = collector.ByEntity;
            if (parseErrors.Count > 0)
            {
                set.Errors.AddRange(parseErrors);
                return set;
            }
            string decoration = collector.Decoration;
            set.DecorationPrefix = decoration;

            List<EliminationHierarchyNode> ordered = new List<EliminationHierarchyNode>(byEntity.Values);
            ordered.Sort(delegate(EliminationHierarchyNode a, EliminationHierarchyNode b)
            {
                int c = EliminationHierarchy.CompareTokens(a.Tokens, b.Tokens);
                return c != 0 ? c : string.Compare(a.Entity, b.Entity, StringComparison.Ordinal);
            });

            // 存在子级时，同层级路径不能再对应主体行（如 01- 与 01-01- 不可并存）。
            foreach (EliminationHierarchyNode node in ordered)
            {
                foreach (EliminationHierarchyNode other in ordered)
                {
                    if (ReferenceEquals(node, other)) continue;
                    if (!EliminationHierarchy.HasPrefix(other.Tokens, node.Tokens, node.Tokens.Length)) continue;
                    parseErrors.Add("主体「" + node.Entity + "」层级结构「" + node.Raw + "」与下级主体「" + other.Entity
                        + "」层级结构「" + other.Raw + "」同时存在；存在下级时该层级仅作合并范围编码，不能再对应主体行。");
                    break;
                }
            }
            if (parseErrors.Count > 0)
            {
                set.Errors.AddRange(parseErrors);
                return set;
            }

            HashSet<int> topTokens = new HashSet<int>();
            foreach (EliminationHierarchyNode node in ordered)
                if (node.Tokens.Length > 0) topTokens.Add(node.Tokens[0]);

            List<int[]> prefixes = new List<int[]>();
            HashSet<string> prefixSeen = new HashSet<string>(StringComparer.Ordinal);
            if (topTokens.Count >= 2)
            {
                prefixes.Add(new int[0]);
                prefixSeen.Add("");
            }
            foreach (EliminationHierarchyNode node in ordered)
            {
                if (node.Tokens.Length < 2) continue;
                int[] prefix = new int[node.Tokens.Length - 1];
                Array.Copy(node.Tokens, prefix, prefix.Length);
                string key = EliminationHierarchy.KeyOf(prefix);
                if (prefixSeen.Add(key)) prefixes.Add(prefix);
            }
            prefixes.Sort(delegate(int[] a, int[] b)
            { return EliminationHierarchy.ComparePrefixes(a, b); });

            List<string> scopeErrors = new List<string>();
            foreach (int[] prefix in prefixes)
            {
                EliminationCancellation.Check();
                List<EliminationHierarchyNode> memberNodes = new List<EliminationHierarchyNode>();
                foreach (EliminationHierarchyNode node in ordered)
                    if (EliminationHierarchy.HasPrefix(node.Tokens, prefix, prefix.Length)) memberNodes.Add(node);
                if (memberNodes.Count < 2) continue; // 没有下级或仅一家公司的范围不生成合并报表

                // 虚拟分组无单独主体行；展示/日志统一取子树排序后的首个叶子作为代表。
                EliminationHierarchyNode parent = memberNodes[0];
                string numericPrefixText = EliminationHierarchy.FormatPrefix(prefix, prefix.Length);
                string sheetPrefix = EliminationHierarchy.SanitizeSheetPrefix(decoration + numericPrefixText);

                List<string> members = new List<string>();
                foreach (EliminationHierarchyNode node in memberNodes) members.Add(node.Entity);
                List<EliminationRow> scopeRows = new List<EliminationRow>();
                foreach (EliminationRow row in set.FilteredRows)
                {
                    EliminationHierarchyNode entityNode, partyNode;
                    string entity = Text(row, EliminationRole.Entity);
                    string party = Text(row, EliminationRole.Counterparty);
                    if (!byEntity.TryGetValue(entity, out entityNode)) continue;
                    if (!byEntity.TryGetValue(party, out partyNode)) continue;
                    if (entity == party) continue;
                    if (!EliminationHierarchy.MatchesCommonPrefix(entityNode.Tokens, partyNode.Tokens, prefix)) continue;
                    scopeRows.Add(row);
                }

                MatrixOptions scopeOptions = CloneOptions(options);
                EliminationDiffTable diff;
                EliminationMatrix matrix;
                builder(scopeRows, columns, scopeOptions, out diff, out matrix);
                if (scopeRows.Count == 0 || diff.MatchedRows == 0)
                {
                    diff.Errors.Clear();
                    diff.Warnings.Add(emptyScopeWarning);
                }
                EliminationScopeResult scope = new EliminationScopeResult();
                scope.ScopeEntity = parent.Entity;
                scope.ReportName = numericPrefixText + parent.Entity + "（合并）";
                scope.SheetPrefix = sheetPrefix;
                scope.Level = prefix.Length;
                scope.Members = members;
                scope.Rows = scopeRows;
                scope.Options = scopeOptions;
                scope.Diff = diff;
                scope.Matrix = matrix;
                set.Scopes.Add(scope);
                foreach (string error in diff.Errors)
                    set.Errors.Add("[" + scope.ReportName + "] " + error);
                foreach (string warning in diff.Warnings)
                    set.Warnings.Add("[" + scope.ReportName + "] " + warning);
            }

            // 集团差异汇总表：全部有效原始主体组合，只输出差异表（无结果表）。
            EliminationDiffTable summaryDiff;
            EliminationMatrix summaryMatrix;
            builder(set.FilteredRows, columns, CloneOptions(options), out summaryDiff, out summaryMatrix);
            set.GroupSummaryDiff = summaryDiff;
            foreach (string error in summaryDiff.Errors)
                set.Errors.Add("[" + summaryTitle + "] " + error);
            foreach (string warning in summaryDiff.Warnings)
                set.Warnings.Add("[" + summaryTitle + "] " + warning);

            List<string> reportAliases = new List<string>();
            foreach (EliminationScopeResult scope in set.Scopes)
            {
                reportAliases.Add(scope.ReportName);
                int suffixLength = "（合并）".Length;
                if (scope.ReportName.EndsWith("（合并）", StringComparison.OrdinalIgnoreCase))
                    reportAliases.Add(scope.ReportName.Substring(0, scope.ReportName.Length - suffixLength));
                reportAliases.Add(scope.SheetPrefix + scope.ScopeEntity);
            }
            foreach (EliminationRow row in rows)
            {
                CheckReportName(row, EliminationRole.Entity, "核算主体", reportAliases, scopeErrors);
                CheckReportName(row, EliminationRole.Counterparty, "明细(客商)", reportAliases, scopeErrors);
            }

            SortedSet<string> missing = new SortedSet<string>(StringComparer.Ordinal);
            foreach (EliminationRow row in set.FilteredRows)
            {
                string entity = Text(row, EliminationRole.Entity);
                string party = Text(row, EliminationRole.Counterparty);
                if (entity.Length > 0 && !byEntity.ContainsKey(entity) && !IsReportValue(entity, reportAliases))
                    missing.Add(entity);
                if (party.Length > 0 && party != entity && !byEntity.ContainsKey(party) && !IsReportValue(party, reportAliases))
                    missing.Add(party);
            }
            if (missing.Count > 0)
                scopeErrors.Add("层级结构缺少以下主体的层级编码：" + string.Join("、", new List<string>(missing).ToArray()));

            if (scopeErrors.Count > 0)
            {
                set.Scopes.Clear();
                set.GroupSummaryDiff = null;
                set.Errors.AddRange(scopeErrors);
                return set;
            }
            if (set.Scopes.Count == 0)
                set.Errors.Add("层级结构下没有可生成的合并主体（每个合并分组至少需要两家被合并主体）。");
            return set;
        }

        private static void CheckReportName(EliminationRow row, EliminationRole role, string roleName,
            IList<string> aliases, IList<string> errors)
        {
            string value = Text(row, role);
            if (value.Length == 0 || !IsReportValue(value, aliases)) return;
            errors.Add("第" + row.SourceRow + "行" + roleName + "不能使用合并报表名称「" + value
                + "」；合并报表名称只用于日志与工作表命名，请填写真实公司名称。");
        }

        private static bool IsReportValue(string value, IList<string> aliases)
        {
            string text = (value ?? "").Trim();
            if (text.Length == 0) return false;
            if (text.EndsWith("（合并）", StringComparison.OrdinalIgnoreCase)) return true;
            foreach (string alias in aliases)
                if (string.Equals(text, alias, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private sealed class RowOffsetEntry
        {
            internal int SourceRow;
            internal decimal Remaining;
        }

        private sealed class RowOffsetCompany
        {
            internal decimal AssetTotal;
            internal decimal LiabilityTotal;
            internal List<RowOffsetEntry> Assets = new List<RowOffsetEntry>();
            internal List<RowOffsetEntry> Liabilities = new List<RowOffsetEntry>();
        }

        private sealed class RowOffsetGroup
        {
            internal string First = "", Second = "", Year = "";
            internal RowOffsetCompany FirstCompany = new RowOffsetCompany();
            internal RowOffsetCompany SecondCompany = new RowOffsetCompany();
        }

        private sealed class RowOffsetSource
        {
            internal EliminationRow Row;
            internal string Entity = "", Party = "", Account = "", Year = "";
            internal decimal Amount;
        }

        internal sealed class HierarchyOffsetPartition
        {
            internal int[] Prefix = new int[0];
            internal List<EliminationRow> Rows = new List<EliminationRow>();
        }

        internal static List<HierarchyOffsetPartition> PartitionHierarchyRows(IList<EliminationRow> rows,
            IList<EliminationColumn> columns, MatrixOptions options)
        {
            List<EliminationRow> filteredRows = new List<EliminationRow>();
            foreach (EliminationRow row in rows)
            {
                EliminationCancellation.Check();
                if (options.HasConditionColumn)
                {
                    string actual = Text(row, EliminationRole.Condition).Trim();
                    if (!EliminationEngine.IsConditionIncluded(actual)) continue;
                }
                filteredRows.Add(row);
            }

            HierarchyCollector collector = new HierarchyCollector(columns, new List<string>());
            foreach (EliminationRow row in filteredRows)
            {
                EliminationCancellation.Check();
                collector.AddRow(row);
            }
            Dictionary<string, EliminationHierarchyNode> byEntity = collector.ByEntity;

            Dictionary<string, HierarchyOffsetPartition> partitions =
                new Dictionary<string, HierarchyOffsetPartition>(StringComparer.Ordinal);
            foreach (EliminationRow row in filteredRows)
            {
                EliminationCancellation.Check();
                string entity = Text(row, EliminationRole.Entity);
                string party = Text(row, EliminationRole.Counterparty);
                if (entity.Length == 0 || party.Length == 0 || entity == party) continue;
                EliminationHierarchyNode entityNode, partyNode;
                if (!byEntity.TryGetValue(entity, out entityNode)) continue;
                if (!byEntity.TryGetValue(party, out partyNode)) continue;
                int common = EliminationHierarchy.CommonPrefixLength(entityNode.Tokens, partyNode.Tokens);
                int[] prefix = new int[common];
                if (common > 0) Array.Copy(entityNode.Tokens, prefix, common);
                string key = EliminationHierarchy.KeyOf(prefix);
                HierarchyOffsetPartition partition;
                if (!partitions.TryGetValue(key, out partition))
                {
                    partition = new HierarchyOffsetPartition { Prefix = prefix };
                    partitions[key] = partition;
                }
                partition.Rows.Add(row);
            }

            List<HierarchyOffsetPartition> ordered = new List<HierarchyOffsetPartition>(partitions.Values);
            ordered.Sort(delegate(HierarchyOffsetPartition a, HierarchyOffsetPartition b)
            {
                int c = b.Prefix.Length.CompareTo(a.Prefix.Length);
                return c != 0 ? c : EliminationHierarchy.CompareTokens(a.Prefix, b.Prefix);
            });
            return ordered;
        }

        /// <summary>
        /// 往来抵消逐行“合并抵消金额”纯计算：先同名户（同一主体对同一对方的应收/应付）抵消，
        /// 再按现有净额法在双方公司之间取小抵消；同一主体同一科目多行时按源表行顺序分配。
        /// 返回每个 SourceRow 的抵消金额，未参与/非科目对/条件否行均为 0。
        /// </summary>
        internal static Dictionary<int, decimal> ComputeRowOffsets(IList<EliminationRow> rows,
            IList<EliminationColumn> columns, MatrixOptions options)
        {
            Dictionary<int, decimal> result = new Dictionary<int, decimal>();
            if (rows == null || columns == null) return result;
            if (options == null) options = new MatrixOptions();
            foreach (EliminationRow row in rows)
                if (!result.ContainsKey(row.SourceRow)) result[row.SourceRow] = 0m;

            List<RowOffsetSource> sources = new List<RowOffsetSource>();
            HashSet<string> accountValues = new HashSet<string>(StringComparer.Ordinal);
            foreach (EliminationRow row in rows)
            {
                EliminationCancellation.Check();
                if (options.HasConditionColumn)
                {
                    string actual = Text(row, EliminationRole.Condition).Trim();
                    if (!EliminationEngine.IsConditionIncluded(actual)) continue;
                }
                string entity = Text(row, EliminationRole.Entity);
                string party = Text(row, EliminationRole.Counterparty);
                if (entity.Length == 0 || party.Length == 0 || entity == party) continue;
                string year = EliminationMatrixBuilder.ParseYear(Text(row, EliminationRole.Deadline));
                if (year == null) continue;
                string account = Text(row, EliminationRole.Account).Trim();
                if (account.Length == 0) continue;
                decimal amount;
                if (!EliminationEngine.TryParseAmount(Text(row, EliminationRole.Amount), out amount)) amount = 0m;
                accountValues.Add(account);
                sources.Add(new RowOffsetSource
                {
                    Row = row, Entity = entity, Party = party, Account = account, Year = year, Amount = amount
                });
            }
            if (sources.Count == 0) return result;

            IList<DiffAccountPair> pairs = Pairs();
            Dictionary<string, RowOffsetGroup> groups = new Dictionary<string, RowOffsetGroup>(StringComparer.Ordinal);
            foreach (RowOffsetSource source in sources)
            {
                EliminationCancellation.Check();
                for (int p = 0; p < pairs.Count; p++)
                {
                    DiffAccountPair pair = pairs[p];
                    string assetName = SourceAccount(accountValues, pair.Asset, pair.AssetAlias);
                    string liabilityName = SourceAccount(accountValues, pair.Liability, pair.LiabilityAlias);
                    bool isAsset = assetName.Length > 0 && source.Account == assetName;
                    bool isLiability = liabilityName.Length > 0 && source.Account == liabilityName;
                    if (!isAsset && !isLiability) continue;

                    string first, second;
                    if (string.Compare(source.Entity, source.Party, StringComparison.Ordinal) <= 0)
                    { first = source.Entity; second = source.Party; }
                    else { first = source.Party; second = source.Entity; }
                    string key = first + "\u0001" + second + "\u0001" + source.Year + "\u0001"
                        + p.ToString(CultureInfo.InvariantCulture);
                    RowOffsetGroup group;
                    if (!groups.TryGetValue(key, out group))
                    {
                        group = new RowOffsetGroup { First = first, Second = second, Year = source.Year };
                        groups[key] = group;
                    }
                    RowOffsetCompany company = source.Entity == first ? group.FirstCompany : group.SecondCompany;
                    RowOffsetEntry entry = new RowOffsetEntry
                    {
                        SourceRow = source.Row.SourceRow,
                        Remaining = Math.Max(0m, source.Amount)
                    };
                    if (isAsset)
                    {
                        company.AssetTotal += source.Amount;
                        company.Assets.Add(entry);
                    }
                    if (isLiability)
                    {
                        company.LiabilityTotal += source.Amount;
                        company.Liabilities.Add(entry);
                    }
                    break;
                }
            }

            foreach (RowOffsetGroup group in groups.Values)
            {
                EliminationCancellation.Check();
                group.FirstCompany.Assets.Sort(delegate(RowOffsetEntry a, RowOffsetEntry b) { return a.SourceRow.CompareTo(b.SourceRow); });
                group.FirstCompany.Liabilities.Sort(delegate(RowOffsetEntry a, RowOffsetEntry b) { return a.SourceRow.CompareTo(b.SourceRow); });
                group.SecondCompany.Assets.Sort(delegate(RowOffsetEntry a, RowOffsetEntry b) { return a.SourceRow.CompareTo(b.SourceRow); });
                group.SecondCompany.Liabilities.Sort(delegate(RowOffsetEntry a, RowOffsetEntry b) { return a.SourceRow.CompareTo(b.SourceRow); });

                // ① 同名户抵消：每个主体自身的应收与应付先取小抵消（两边同时按行顺序分配）
                decimal firstInternal = Math.Max(0m, Math.Min(group.FirstCompany.AssetTotal, group.FirstCompany.LiabilityTotal));
                decimal secondInternal = Math.Max(0m, Math.Min(group.SecondCompany.AssetTotal, group.SecondCompany.LiabilityTotal));
                AllocateRowOffset(group.FirstCompany.Assets, firstInternal, result);
                AllocateRowOffset(group.FirstCompany.Liabilities, firstInternal, result);
                AllocateRowOffset(group.SecondCompany.Assets, secondInternal, result);
                AllocateRowOffset(group.SecondCompany.Liabilities, secondInternal, result);

                // ② 合并范围主体抵消：按现有净额法的债权/债务方向与以小抵大金额分配
                decimal netFirst = group.FirstCompany.AssetTotal - group.FirstCompany.LiabilityTotal;
                decimal netSecond = group.SecondCompany.AssetTotal - group.SecondCompany.LiabilityTotal;
                RowOffsetCompany creditor, debtor;
                decimal assetNet, liabilityNet;
                if (netFirst >= netSecond)
                {
                    creditor = group.FirstCompany; debtor = group.SecondCompany;
                    assetNet = netFirst; liabilityNet = -netSecond;
                }
                else
                {
                    creditor = group.SecondCompany; debtor = group.FirstCompany;
                    assetNet = netSecond; liabilityNet = -netFirst;
                }
                decimal cross = Math.Max(0m, Math.Min(assetNet, liabilityNet));
                if (cross > 0m)
                {
                    AllocateRowOffset(creditor.Assets, cross, result);
                    AllocateRowOffset(debtor.Liabilities, cross, result);
                }
            }
            return result;
        }

        /// <summary>
        /// 层级结构模式逐行「合并抵消金额」：按主体与对方的最近共同父分组（LCP）划分子集，
        /// 每个子集沿用 ComputeRowOffsets 的公司对净额/行顺序分摊；各子集互斥，逐级向上不重复累计。
        /// 未参与、条件否、自配、缺层级或非法行默认 0。
        /// </summary>
        internal static Dictionary<int, decimal> ComputeHierarchyRowOffsets(IList<EliminationRow> rows,
            IList<EliminationColumn> columns, MatrixOptions options)
        {
            Dictionary<int, decimal> result = new Dictionary<int, decimal>();
            if (rows == null || columns == null) return result;
            if (options == null) options = new MatrixOptions();
            foreach (EliminationRow row in rows)
                if (!result.ContainsKey(row.SourceRow)) result[row.SourceRow] = 0m;

            List<HierarchyOffsetPartition> ordered = PartitionHierarchyRows(rows, columns, options);
            foreach (HierarchyOffsetPartition partition in ordered)
            {
                EliminationCancellation.Check();
                Dictionary<int, decimal> subset = ComputeRowOffsets(partition.Rows, columns, options);
                foreach (KeyValuePair<int, decimal> entry in subset)
                    if (result.ContainsKey(entry.Key)) result[entry.Key] = entry.Value;
            }
            return result;
        }

        private static void AllocateRowOffset(IList<RowOffsetEntry> rows, decimal amount,
            Dictionary<int, decimal> result)
        {
            decimal remaining = amount;
            for (int i = 0; i < rows.Count && remaining > 0m; i++)
            {
                EliminationCancellation.Check();
                RowOffsetEntry entry = rows[i];
                if (entry.Remaining <= 0m) continue;
                decimal take = Math.Min(entry.Remaining, remaining);
                if (take <= 0m) continue;
                entry.Remaining -= take;
                decimal prior;
                result.TryGetValue(entry.SourceRow, out prior);
                result[entry.SourceRow] = prior + take;
                remaining -= take;
            }
        }

        private static MatrixOptions CloneOptions(MatrixOptions source)
        {
            MatrixOptions copy = new MatrixOptions();
            copy.SourceSheetName = source.SourceSheetName;
            copy.SourceBookName = source.SourceBookName;
            copy.HasConditionColumn = source.HasConditionColumn;
            copy.TotalRow = source.TotalRow;
            copy.StaticValues = source.StaticValues;
            copy.FullColumnRefs = source.FullColumnRefs;
            copy.MaxYears = source.MaxYears;
            copy.SourceFirstRow = source.SourceFirstRow;
            copy.SourceLastRow = source.SourceLastRow;
            copy.LimitComputedRange = source.LimitComputedRange;
            copy.StartRow = source.StartRow;
            copy.StartColumn = source.StartColumn;
            copy.DiffSheetName = source.DiffSheetName;
            copy.GroupGap = source.GroupGap;
            copy.GroupHeight = source.GroupHeight;
            return copy;
        }

        // ---------------- 结果表 ----------------

        private static void BuildResult(EliminationMatrix result, EliminationDiffTable diff,
            IList<DiffAccountPair> pairs, MatrixOptions options)
        {
            result.Columns = EliminationMatrixBuilder.BuildColumns(diff.Years, options.StartColumn);
            // 结果表有第 1 行 SUBTOTAL + 两层表头
            int firstHeaderRow = options.StartRow + (options.TotalRow ? 1 : 0);
            int dataTop = firstHeaderRow + 2;
            int groupIndex = -1;
            int rowNumber = dataTop;
            int lastGroup = -1;

            // 分组：按 (公司对, 债权方, 债务方, 资产科目) 归并多年度（合并同类行），
            // 使坏账准备抵消两行能紧跟债权方行、插在债务方行之前。
            // 键含债权方/债务方，方向翻转的年度自然拆成不同组。
            Dictionary<string, List<EliminationDiffRow>> grouped = new Dictionary<string, List<EliminationDiffRow>>(StringComparer.Ordinal);
            List<string> groupOrder = new List<string>();

            foreach (EliminationDiffRow line in diff.Rows)
            {
                EliminationCancellation.Check();
                if (line.Offset == null || line.Offset.Value == 0m) continue;
                string key = line.GroupIndex + "\u0001" + line.Creditor + "\u0001" + line.Debtor + "\u0001" + line.AssetAccount;
                List<EliminationDiffRow> list;
                if (!grouped.TryGetValue(key, out list))
                {
                    list = new List<EliminationDiffRow>();
                    grouped[key] = list;
                    groupOrder.Add(key);
                }
                list.Add(line);
            }

            foreach (string key in groupOrder)
            {
                EliminationCancellation.Check();
                List<EliminationDiffRow> lines = grouped[key];
                EliminationDiffRow first = lines[0];
                if (first.GroupIndex != lastGroup)
                {
                    if (lastGroup >= 0) rowNumber += options.GroupGap > 0 ? options.GroupGap : 0;
                    lastGroup = first.GroupIndex;
                    groupIndex++;
                }

                // 债权方贷资产科目（合并各年度）
                MatrixRow assetRow = new MatrixRow();
                assetRow.RowNumber = rowNumber++;
                assetRow.Entity = first.Creditor;
                assetRow.Customer = first.Debtor;
                assetRow.Account = first.AssetAccount;
                assetRow.Adjustment = "往来抵消";
                assetRow.TemplateKey = "ReceivableAsset";
                assetRow.Note = "";
                foreach (EliminationDiffRow line in lines)
                    assetRow.Credit[line.Year] = AsReference(line.Offset, line.OffsetReference);
                result.Rows.Add(assetRow);

                // 坏账准备抵消（借坏账准备 + 贷管理费用，全额、静态值、紧跟债权方行）
                bool hasBadDebt = false;
                foreach (EliminationDiffRow line in lines) if (line.BadDebt != 0m) { hasBadDebt = true; break; }
                if (hasBadDebt)
                {
                    MatrixRow badRow = new MatrixRow();
                    badRow.RowNumber = rowNumber++;
                    badRow.Entity = first.Creditor;
                    badRow.Customer = first.Debtor;
                    badRow.Account = BadDebtAccountName;
                    badRow.Adjustment = BadDebtAdjustment;
                    badRow.TemplateKey = "BadDebt";
                    badRow.Note = "";
                    foreach (EliminationDiffRow line in lines)
                        if (line.BadDebt != 0m) badRow.Debit[line.Year] = MakeCell(line.BadDebt, null);
                    result.Rows.Add(badRow);

                    MatrixRow mgmtRow = new MatrixRow();
                    mgmtRow.RowNumber = rowNumber++;
                    mgmtRow.Entity = first.Creditor;
                    mgmtRow.Customer = BadDebtMgmtCustomer;
                    mgmtRow.Account = BadDebtMgmtAccountName;
                    mgmtRow.Adjustment = BadDebtAdjustment;
                    mgmtRow.TemplateKey = "BadDebtMgmt";
                    mgmtRow.Note = "";
                    foreach (EliminationDiffRow line in lines)
                        if (line.BadDebt != 0m) mgmtRow.Credit[line.Year] = MakeCell(line.BadDebt, null);
                    result.Rows.Add(mgmtRow);
                }

                // 债务方借负债科目（合并各年度）
                MatrixRow liabilityRow = new MatrixRow();
                liabilityRow.RowNumber = rowNumber++;
                liabilityRow.Entity = first.Debtor;
                liabilityRow.Customer = first.Creditor;
                liabilityRow.Account = first.LiabilityAccount;
                liabilityRow.Adjustment = "往来抵消";
                liabilityRow.TemplateKey = "ReceivableLiability";
                liabilityRow.Note = "";
                foreach (EliminationDiffRow line in lines)
                    liabilityRow.Debit[line.Year] = AsReference(line.Offset, line.OffsetReference);
                result.Rows.Add(liabilityRow);
            }

            // 结果表每个科目对 2 行（债权方贷资产 / 债务方借负债，多年度金额同列分栏），坏账准备抵消额外两行；
            // 主体对之间的空行已在 rowNumber 里加过（GroupStride 仅供收入成本场景的恒等式校验使用）
            result.TemplateCount = 2;
            result.GroupCount = groupIndex + 1;
            result.GroupGap = options.GroupGap;
            result.GroupStride = 2;
        }

        // ---------------- 取数 ----------------

        /// <summary>单向合计：主体=from、对方=to、指定年度、指定科目的审定数之和（精确匹配）。</summary>
        private static decimal DirectionalSum(Dictionary<string, decimal> sums,
            string from, string to, string year, string account)
        {
            if (account == null || account.Length == 0) return 0m;
            decimal total = 0m;
            foreach (KeyValuePair<string, decimal> entry in sums)
            {
                EliminationCancellation.Check();
                string[] parts = entry.Key.Split('\u0001');
                if (parts.Length < 4) continue;
                if (parts[0] == from && parts[1] == to && parts[2] == year && parts[3] == account)
                    total += entry.Value;
            }
            return total;
        }

        /// <summary>确定源表实际使用的科目名：优先输出名，其次别名；都不存在返回空串（金额为 0）。</summary>
        private static string SourceAccount(HashSet<string> accountValues, string name, string alias)
        {
            if (accountValues.Contains(name)) return name;
            if (alias != null && alias.Length > 0 && accountValues.Contains(alias)) return alias;
            return "";
        }

        // ---------------- 备注 ----------------

        /// <summary>
        /// 备注四分支。差额统一取「资产端账面净额 − 负债端账面净额」的绝对值。
        /// 建议按方向区分：资产方大=对方账上少记 → 核查对方；负债方大=我方账上少记 → 核查本单位。
        /// 依据合并实务：内部往来差异主因为未达账项（单据在途、入账时间差）、漏记/暂估、
        /// 串户/科目错挂、重分类错误。
        /// </summary>
        private static string NoteFor(decimal asset, decimal liability, decimal difference)
        {
            if (asset == 0m && liability == 0m) return "未查询到相关账户，余额为0";
            if (asset == liability) return "以小抵大：双方余额相等，全额抵消";
            string gap = Text(difference);   // |资产 − 负债|
            if (asset > liability)
                return "资产方大于负债方，差额" + gap + "为对方应收超额，建议核查对方未达账项（单据在途、入账时间差）、对方漏记入账及预收账款未重分类";
            return "负债方大于资产方，差额" + gap + "为对方应付超额，建议核查本单位未达账项（单据在途、入账时间差）、暂估未入账及预付账款未重分类";
        }

        private static string Text(decimal value)
        { return Math.Abs(value).ToString("#,##0.00", CultureInfo.InvariantCulture); }

        // ---------------- 单元格与公式 ----------------

        /// <summary>沿用金额值、但把公式换成跨表引用（引用缺失时退回原金额）。</summary>
        private static MatrixAmount AsReference(MatrixAmount source, string reference)
        {
            if (source == null) return null;
            if (string.IsNullOrEmpty(reference)) return source;
            MatrixAmount copy = new MatrixAmount();
            copy.Value = source.Value;
            copy.Formula = reference;
            return copy;
        }

        private static MatrixAmount MakeCell(decimal value, string formula)
        {
            MatrixAmount amount = new MatrixAmount();
            amount.Value = Math.Round(value, 2, MidpointRounding.AwayFromZero);
            amount.Formula = formula;
            return amount;
        }

        /// <summary>本行引用：抵消 = MIN(资产端,负债端)。差异表资产端在 I 列、负债端在 L 列（1 起：9、12）。</summary>
        private static string OffsetFormula(int rowNumber)
        { return "=MIN(I" + rowNumber + ",L" + rowNumber + ")"; }

        /// <summary>差异表表名（未指定时用默认名）。</summary>
        private static string SheetNameOf(MatrixOptions options)
        {
            string name = options == null ? "" : (options.DiffSheetName ?? "").Trim();
            return name.Length > 0 ? name : EliminationGateway.DiffDefaultSheetName;
        }

        /// <summary>
        /// 结果表金额用的跨表引用：='差异表'!M&lt;行号&gt;。
        /// 与 Python 参考实现一致（过程表 → 分录金额链接），避免结果表重算 SUMPRODUCT。
        /// 表名含中文/空格故加单引号；表名内的单引号按 Excel 规则双写。
        /// </summary>
        private static string OffsetRef(string sheetName, int rowNumber)
        {
            if (string.IsNullOrEmpty(sheetName)) return null;
            return "='" + sheetName.Replace("'", "''") + "'!M" + rowNumber;
        }

        /// <summary>差额 = 资产端账面净额 − 负债端账面净额（I 列资产、L 列负债）。</summary>
        private static string DifferenceFormula(int rowNumber)
        { return "=I" + rowNumber + "-L" + rowNumber; }

        /// <summary>
        /// 单向合计的活公式（带前导 =）：=SUMPRODUCT(...)；科目在源表不存在时返回 null（回退静态值）。
        /// 用于净额计算过程四列（债权方/债务方的资产/负债方向合计）。
        /// </summary>
        private static string DirectionalSumFormula(MatrixOptions options, Letters letters,
            string year, string account, string fromName, string toName)
        {
            string term = DirectionalSumTerm(options, letters, year, account, fromName, toName);
            return term == null ? null : "=" + term;
        }

        /// <summary>净额 = 左列 − 右列（如 =G3-H3）。资产端 = 债权方资产−债权方负债；负债端 = 债务方负债−债务方资产。</summary>
        private static string NetSubFormula(int rowNumber, string leftCol, string rightCol)
        { return "=" + leftCol + rowNumber + "-" + rightCol + rowNumber; }

        /// <summary>
        /// 单向合计的活公式（不带前导 =）：
        /// SUMPRODUCT((主体=from)*(对方=to)*(科目=account)*(LEFT(截止日,4)=year)*审定数)。
        /// 对方单位严格按实际名称精确匹配（不做别名归一化，避免食锦/食锦北站被误并）。
        /// 条件数组与金额因子同区间（维度一致），避免 #N/A（实机验收教训）。
        /// </summary>
        private static string DirectionalSumTerm(MatrixOptions options, Letters letters,
            string year, string account, string fromName, string toName)
        {
            if (account == null || account.Length == 0) return null;
            FormulaKit kit = new FormulaKit(options);
            string entity = kit.ColData(letters.Entity);
            string party = kit.ColData(letters.Counterparty);
            string acc = kit.ColData(letters.Account);
            string deadline = kit.ColData(letters.Deadline);
            string amount = kit.ColData(letters.Amount);
            if (entity.Length == 0 || party.Length == 0 || acc.Length == 0
                || deadline.Length == 0 || amount.Length == 0) return null;

            StringBuilder sb = new StringBuilder("SUMPRODUCT(");
            sb.Append("(").Append(entity).Append("=\"").Append(fromName.Replace("\"", "\"\"")).Append("\")");
            sb.Append("*").Append(PartyMatchClause(party, toName));
            sb.Append("*(").Append(acc).Append("=\"").Append(account.Replace("\"", "\"\"")).Append("\")");
            sb.Append("*(LEFT(").Append(deadline).Append(",4)=\"").Append(year).Append("\")");
            sb.Append("*").Append(amount);
            sb.Append(")");
            return sb.ToString();
        }

        /// <summary>对方单位列的匹配子句：严格按实际名称精确匹配（不做别名归一化）。</summary>
        private static string PartyMatchClause(string partyCol, string name)
        {
            return "(" + partyCol + "=\"" + name.Replace("\"", "\"\"") + "\")";
        }

        // ---------------- 工具 ----------------

        internal static string Text(EliminationRow row, EliminationRole role)
        {
            string value;
            return row.Values.TryGetValue(role, out value) ? (value ?? "").Trim() : "";
        }

        internal static int CompareYearDesc(string a, string b)
        {
            int ia, ib;
            bool oa = int.TryParse(a, NumberStyles.Integer, CultureInfo.InvariantCulture, out ia);
            bool ob = int.TryParse(b, NumberStyles.Integer, CultureInfo.InvariantCulture, out ib);
            if (oa && ob) return ib.CompareTo(ia);
            if (oa) return -1;
            if (ob) return 1;
            return string.Compare(b, a, StringComparison.Ordinal);
        }
    }
}
