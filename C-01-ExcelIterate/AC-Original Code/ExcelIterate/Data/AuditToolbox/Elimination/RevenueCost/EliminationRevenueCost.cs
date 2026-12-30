using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace Excel_Iterate
{
    /// <summary>保留原有行模板登记表接口以兼容外部静态调用。</summary>
    public static class MatrixTemplates
    {
        public static IList<MatrixRowTemplate> RevenueCost()
        {
            List<MatrixRowTemplate> list = new List<MatrixRowTemplate>();

            MatrixRowTemplate revenue = new MatrixRowTemplate();
            revenue.Key = "Revenue";
            revenue.Account = EliminationEngine.AccRevenue;
            revenue.IsDebit = true;
            revenue.Adjustment = "收入成本抵消";
            revenue.NoteTemplate = "{Entity} → {Customer}：收入抵消";
            revenue.Terms.Add(new MatrixTerm { Plus = true, Kind = MatrixCellKind.Measure, Key = "Revenue" });
            list.Add(revenue);

            MatrixRowTemplate cost = new MatrixRowTemplate();
            cost.Key = "Cost";
            cost.Account = EliminationEngine.AccCost;
            cost.IsDebit = false;
            cost.Adjustment = "收入成本抵消";
            cost.NoteTemplate = "{Customer} → {Entity}：成本抵消";
            cost.Terms.Add(new MatrixTerm { Plus = true, Kind = MatrixCellKind.Measure, Key = "Cost" });
            list.Add(cost);

            MatrixRowTemplate unrealized = new MatrixRowTemplate();
            unrealized.Key = "Unrealized";
            unrealized.Account = EliminationEngine.AccInventory;
            unrealized.IsDebit = false;
            unrealized.Adjustment = "未实现内部交易损益";
            unrealized.NoteTemplate = "{Customer}：期末存货未实现内部交易损益";
            unrealized.Terms.Add(new MatrixTerm { Plus = true, Kind = MatrixCellKind.Measure, Key = "Unrealized" });
            list.Add(unrealized);

            return list;
        }
    }

    /// <summary>
    /// 收入成本抵消双表构建器（纯核，零 COM 零 WinForms，对齐往来抵消体系）：
    ///   ① 按有向交易对（销售方 A → 采购方 B）× 年度双向归集：
    ///      销售方收入 = 主体 A 对客商 B 的营业收入合计；
    ///      采购方成本 = 优先取反向行（主体 B 对客商 A）的营业成本合计；若反向无成本行且卖方同行填有成本，则兼容取卖方同行成本；
    ///      以小抵大抵消金额 = MAX(0, MIN(销售方收入, 采购方成本))，差额 = 销售方收入 − 采购方成本。
    ///   ② 未实现内部交易损益 U：
    ///      优先取已映射的「未实现内部交易损益」列汇总值；
    ///      仅映射「未对外销售比例」且无损益列值时：若卖方同行填有卖方成本按 (卖方收入−卖方同行成本)×比例 加权计算，否则按 抵消金额×比例 计算；
    ///      两者均未映射或无值时 U = 0。
    ///   ③ 同时产出「收入抵消差异」表与「收入抵消结果」矩阵表（U=0 输出 2 行：借营业收入/贷营业成本；U≠0 输出 3 行：借营业收入/贷营业成本(抵消额−U)/贷存货 U）。
    ///   ④ 支持集团多级合并层级模式（LCP 逐级抵消一次 + 集团收入差异汇总表）与源表「合并抵消金额」买卖双方对称按行分摊回写。
    /// </summary>
    public static class EliminationRevenueDiffBuilder
    {
        private sealed class ParsedRevenueRow
        {
            internal int SourceRow;
            internal string Entity = "";
            internal string Party = "";
            internal string Year = "";
            internal decimal Revenue;
            internal decimal Cost;
            internal bool HasProfit;
            internal decimal Profit;
            internal bool HasRatio;
            internal decimal Ratio;
        }

        private sealed class DirectionBucket
        {
            internal decimal Revenue;
            internal decimal Cost;
            internal int RevenueRows;
            internal int CostRows;
            internal int ProfitRows;
            internal decimal ProfitSum;
            internal int RatioRows;
            internal decimal RatioPlainSum;
            internal decimal RatioRevenueWeight;
            internal decimal RatioRevenueWeightedSum;
            internal decimal GrossMarginWeightedProfit;
        }

        public static void Build(IList<EliminationRow> rows, IList<EliminationColumn> columns,
            MatrixOptions options, out EliminationDiffTable diff, out EliminationMatrix result)
        {
            diff = new EliminationDiffTable();
            diff.Kind = EliminationKind.RevenueCost;
            diff.RowsPerYear = 1;
            result = new EliminationMatrix();
            if (rows == null || columns == null) return;
            if (options == null) options = new MatrixOptions();

            Letters letters = new Letters(columns);
            bool hasProfitCol = EliminationEngine.HasRole(columns, EliminationRole.UnrealizedProfit);
            bool hasRatioCol = EliminationEngine.HasRole(columns, EliminationRole.UnsoldRatio);

            if (!options.HasConditionColumn)
                AddWarning(diff, result, "未指定「参与抵消条件列」，全部数据行参与计算。");

            List<ParsedRevenueRow> validRows = new List<ParsedRevenueRow>();
            Dictionary<string, DirectionBucket> buckets = new Dictionary<string, DirectionBucket>(StringComparer.Ordinal);
            List<string> years = new List<string>();

            for (int i = 0; i < rows.Count; i++)
            {
                EliminationCancellation.Check();
                EliminationRow row = rows[i];
                if (options.HasConditionColumn)
                {
                    string actual = Text(row, EliminationRole.Condition);
                    if (!EliminationEngine.IsConditionIncluded(actual))
                    {
                        diff.FilteredRows++;
                        result.FilteredRows++;
                        continue;
                    }
                }

                string entity = Text(row, EliminationRole.Entity);
                string party = Text(row, EliminationRole.Counterparty);
                string year = EliminationMatrixBuilder.ParseYear(Text(row, EliminationRole.Year));
                if (entity.Length == 0)
                {
                    diff.SkippedRows++; result.SkippedRows++;
                    AddWarning(diff, result, "第 " + row.SourceRow + " 行缺少核算主体，已跳过。");
                    continue;
                }
                if (party.Length == 0)
                {
                    diff.SkippedRows++; result.SkippedRows++;
                    AddWarning(diff, result, "第 " + row.SourceRow + " 行缺少对方单位/客商名称，已跳过。");
                    continue;
                }
                if (entity == party)
                {
                    diff.SkippedRows++; result.SkippedRows++;
                    AddWarning(diff, result, "第 " + row.SourceRow + " 行核算主体与对方单位相同（「" + entity + "」），已跳过。");
                    continue;
                }
                if (year == null)
                {
                    diff.SkippedRows++; result.SkippedRows++;
                    AddWarning(diff, result, "第 " + row.SourceRow + " 行年份无法识别（需含 4 位年份如 2025），已跳过。");
                    continue;
                }

                decimal revenue, cost;
                if (!TryParseOptionalAmount(Text(row, EliminationRole.Revenue), out revenue)
                    || !TryParseOptionalAmount(Text(row, EliminationRole.Cost), out cost))
                {
                    diff.SkippedRows++; result.SkippedRows++;
                    AddWarning(diff, result, "第 " + row.SourceRow + " 行营业收入或营业成本无法解析，已跳过。");
                    continue;
                }

                ParsedRevenueRow parsed = new ParsedRevenueRow();
                parsed.SourceRow = row.SourceRow;
                parsed.Entity = entity;
                parsed.Party = party;
                parsed.Year = year;
                parsed.Revenue = revenue;
                parsed.Cost = cost;

                if (hasProfitCol)
                {
                    string rawProfit = Text(row, EliminationRole.UnrealizedProfit);
                    decimal profit;
                    if (!IsBlankOrDash(rawProfit) && EliminationEngine.TryParseAmount(rawProfit, out profit))
                    {
                        parsed.HasProfit = true;
                        parsed.Profit = profit;
                    }
                }
                if (hasRatioCol)
                {
                    string rawRatio = Text(row, EliminationRole.UnsoldRatio);
                    decimal ratio;
                    if (!IsBlankOrDash(rawRatio))
                    {
                        if (EliminationEngine.TryParseRatio(rawRatio, out ratio))
                        {
                            parsed.HasRatio = true;
                            parsed.Ratio = ratio;
                        }
                        else
                        {
                            AddWarning(diff, result, "第 " + row.SourceRow + " 行未对外销售比例「" + rawRatio + "」格式无效（请填如 20% 或 0.2），该行比例按 0 处理。");
                        }
                    }
                }

                validRows.Add(parsed);
                if (!years.Contains(year)) years.Add(year);

                string bKey = entity + "\u0001" + party + "\u0001" + year;
                DirectionBucket bucket;
                if (!buckets.TryGetValue(bKey, out bucket))
                {
                    bucket = new DirectionBucket();
                    buckets[bKey] = bucket;
                }
                bucket.Revenue += revenue;
                bucket.Cost += cost;
                if (revenue != 0m) bucket.RevenueRows++;
                if (cost != 0m) bucket.CostRows++;
                if (parsed.HasProfit)
                {
                    bucket.ProfitRows++;
                    bucket.ProfitSum += parsed.Profit;
                }
                if (parsed.HasRatio)
                {
                    bucket.RatioRows++;
                    bucket.RatioPlainSum += parsed.Ratio;
                    if (revenue != 0m)
                    {
                        bucket.RatioRevenueWeight += Math.Abs(revenue);
                        bucket.RatioRevenueWeightedSum += Math.Abs(revenue) * parsed.Ratio;
                    }
                    if (revenue != 0m && cost != 0m)
                        bucket.GrossMarginWeightedProfit += (revenue - cost) * parsed.Ratio;
                }

                diff.MatchedRows++;
                result.MatchedRows++;
            }

            years.Sort(EliminationDiffBuilder.CompareYearDesc);
            diff.Years = years;
            result.Years = years;

            if (years.Count > options.MaxYears)
            {
                string err = "年度数量 " + years.Count + " 超过上限 " + options.MaxYears + "，请确认是否选错了年份列。";
                diff.Errors.Add(err);
                result.Errors.Add(err);
                return;
            }

            // 识别真实出现的有向销售交易对 (销售方 Seller → 采购方 Buyer)
            List<string[]> directedPairs = CollectDirectedPairs(validRows, buckets);
            if (directedPairs.Count == 0 || years.Count == 0)
            {
                string err = "没有符合条件的内部收入成本交易对，无法生成抵消底稿。";
                diff.Errors.Add(err);
                result.Errors.Add(err);
                return;
            }

            diff.GapRows = options.GroupGap;
            int startRow = options.StartRow > 0 ? options.StartRow : 1;
            int startCol = options.StartColumn > 0 ? options.StartColumn : 1;
            int rowNumber = startRow; // 差异表首行为表头，第 1 条数据为 startRow + 1
            int sequence = 0;
            int groupIndex = 0;

            string colRev = EliminationMatrixBuilder.Letter(startCol + 4);
            string colCost = EliminationMatrixBuilder.Letter(startCol + 5);
            string colOffset = EliminationMatrixBuilder.Letter(startCol + 6);
            string colUnreal = EliminationMatrixBuilder.Letter(startCol + 9);
            string colOffsetCost = EliminationMatrixBuilder.Letter(startCol + 10);
            string diffSheetName = SheetNameOf(options);

            for (int p = 0; p < directedPairs.Count; p++)
            {
                EliminationCancellation.Check();
                string seller = directedPairs[p][0];
                string buyer = directedPairs[p][1];
                bool emittedForPair = false;

                for (int y = 0; y < years.Count; y++)
                {
                    EliminationCancellation.Check();
                    string year = years[y];
                    DirectionBucket sellSide;
                    buckets.TryGetValue(seller + "\u0001" + buyer + "\u0001" + year, out sellSide);
                    DirectionBucket buySide;
                    buckets.TryGetValue(buyer + "\u0001" + seller + "\u0001" + year, out buySide);

                    // 某有向交易对在该年度双方均无任何发生额行时跳过该年度行；若至少单边有记录则完整列示差异
                    bool sellPresent = sellSide != null && (sellSide.RevenueRows > 0 || sellSide.CostRows > 0 || sellSide.ProfitRows > 0);
                    bool buyCostPresent = buySide != null && buySide.CostRows > 0;
                    if (!sellPresent && !buyCostPresent) continue;

                    decimal sellerRevenue = sellSide != null ? sellSide.Revenue : 0m;
                    bool useReverseBuyerCost = buySide != null && buySide.CostRows > 0;
                    bool singleRowFallback = !useReverseBuyerCost && sellSide != null && sellSide.RevenueRows > 0 && sellSide.CostRows > 0;
                    decimal buyerCost = useReverseBuyerCost
                        ? buySide.Cost
                        : (singleRowFallback ? sellSide.Cost : 0m);

                    decimal offset = Math.Max(0m, Math.Min(sellerRevenue, buyerCost));
                    decimal difference = sellerRevenue - buyerCost;

                    decimal ratioValue = 0m;
                    bool hasRatioValue = false;
                    if (sellSide != null && sellSide.RatioRows > 0)
                    {
                        hasRatioValue = true;
                        ratioValue = sellSide.RatioRevenueWeight > 0m
                            ? sellSide.RatioRevenueWeightedSum / sellSide.RatioRevenueWeight
                            : sellSide.RatioPlainSum / sellSide.RatioRows;
                    }
                    else if (buySide != null && buySide.RevenueRows == 0 && buySide.RatioRows > 0)
                    {
                        hasRatioValue = true;
                        ratioValue = buySide.RatioPlainSum / buySide.RatioRows;
                    }

                    decimal unrealized = 0m;
                    bool usedProfitCol = false;
                    if (sellSide != null && sellSide.ProfitRows > 0)
                    {
                        unrealized = Money2(sellSide.ProfitSum);
                        usedProfitCol = true;
                    }
                    else if (buySide != null && buySide.RevenueRows == 0 && buySide.ProfitRows > 0)
                    {
                        unrealized = Money2(buySide.ProfitSum);
                        usedProfitCol = true;
                    }
                    else if (hasRatioValue)
                    {
                        if (sellSide != null && sellSide.CostRows > 0)
                            unrealized = Money2(sellSide.GrossMarginWeightedProfit);
                        else
                            unrealized = Money2(offset * ratioValue);
                    }

                    decimal offsetCost = Money2(offset - unrealized);

                    sequence++;
                    rowNumber++;
                    emittedForPair = true;

                    EliminationDiffRow line = new EliminationDiffRow();
                    line.Index = sequence;
                    line.Year = year;
                    line.Creditor = seller;
                    line.Debtor = buyer;
                    line.AssetAccount = EliminationEngine.AccRevenue;
                    line.LiabilityAccount = EliminationEngine.AccCost;
                    line.RowNumber = rowNumber;
                    line.GroupIndex = groupIndex;
                    line.Asset = MakeCell(sellerRevenue, DirectionalAmountFormula(options, letters, letters.Revenue, year, seller, buyer));
                    line.Liability = MakeCell(buyerCost, singleRowFallback
                        ? DirectionalAmountFormula(options, letters, letters.Cost, year, seller, buyer)
                        : DirectionalAmountFormula(options, letters, letters.Cost, year, buyer, seller));
                    line.Offset = MakeCell(offset, "=MAX(0,MIN(" + colRev + rowNumber + "," + colCost + rowNumber + "))");
                    line.Difference = MakeCell(difference, "=" + colRev + rowNumber + "-" + colCost + rowNumber);
                    line.RatioDisplay = hasRatioValue ? FormatRatio(ratioValue) : "—";
                    line.Unrealized = MakeCell(unrealized, usedProfitCol
                        ? DirectionalAmountFormula(options, letters, letters.Profit, year, seller, buyer)
                        : null);
                    line.OffsetCost = MakeCell(offsetCost, "=" + colOffset + rowNumber + "-" + colUnreal + rowNumber);
                    line.OffsetReference = SheetCellRef(diffSheetName, colOffset, rowNumber);
                    line.UnrealizedReference = SheetCellRef(diffSheetName, colUnreal, rowNumber);
                    line.OffsetCostReference = SheetCellRef(diffSheetName, colOffsetCost, rowNumber);
                    line.Note = NoteForRevenue(sellerRevenue, buyerCost, difference, unrealized);
                    diff.Rows.Add(line);
                }

                if (emittedForPair)
                {
                    groupIndex++;
                    rowNumber += options.GroupGap > 0 ? options.GroupGap : 0;
                }
            }
            diff.GroupCount = groupIndex;
            if (groupIndex > 0 && options.GroupGap > 0 && diff.Rows.Count > 0)
            {
                // 末尾多加的组间空行不计入最后一行 RowNumber（RowNumber 已按真实行号保存）
            }

            BuildResult(result, diff, options);
        }

        internal static EliminationScopeSet BuildScopes(IList<EliminationRow> rows,
            IList<EliminationColumn> columns, MatrixOptions options)
        {
            return EliminationDiffBuilder.BuildScopesCore(rows, columns, options, Build,
                "该合并主体范围内没有符合条件的内部收入成本行。",
                EliminationGateway.RevenueGroupSummaryDefaultSheetName);
        }

        /// <summary>
        /// 收入成本抵消逐行「合并抵消金额」对称分摊计算：
        /// 对每个有向交易对（销售方 A → 采购方 B, 年度）的抵消金额 Offset，
        /// 销售方收入行按源表行顺序分摊回写抵消收入额，采购方对账成本行按源表行顺序分摊回写抵消成本额
        /// （单侧同行填报时仅回写该销售方行）；未参与或超额未抵消部分为 0。
        /// </summary>
        internal static Dictionary<int, decimal> ComputeRowOffsets(IList<EliminationRow> rows,
            IList<EliminationColumn> columns, MatrixOptions options)
        {
            Dictionary<int, decimal> result = new Dictionary<int, decimal>();
            if (rows == null || columns == null) return result;
            if (options == null) options = new MatrixOptions();
            foreach (EliminationRow row in rows)
                if (!result.ContainsKey(row.SourceRow)) result[row.SourceRow] = 0m;

            List<ParsedRevenueRow> validRows = new List<ParsedRevenueRow>();
            Dictionary<string, DirectionBucket> buckets = new Dictionary<string, DirectionBucket>(StringComparer.Ordinal);
            foreach (EliminationRow row in rows)
            {
                EliminationCancellation.Check();
                if (options.HasConditionColumn)
                {
                    string actual = Text(row, EliminationRole.Condition);
                    if (!EliminationEngine.IsConditionIncluded(actual)) continue;
                }
                string entity = Text(row, EliminationRole.Entity);
                string party = Text(row, EliminationRole.Counterparty);
                if (entity.Length == 0 || party.Length == 0 || entity == party) continue;
                string year = EliminationMatrixBuilder.ParseYear(Text(row, EliminationRole.Year));
                if (year == null) continue;
                decimal revenue, cost;
                if (!TryParseOptionalAmount(Text(row, EliminationRole.Revenue), out revenue)
                    || !TryParseOptionalAmount(Text(row, EliminationRole.Cost), out cost))
                    continue;
                ParsedRevenueRow parsed = new ParsedRevenueRow
                {
                    SourceRow = row.SourceRow, Entity = entity, Party = party, Year = year,
                    Revenue = revenue, Cost = cost
                };
                validRows.Add(parsed);
                string key = entity + "\u0001" + party + "\u0001" + year;
                DirectionBucket bucket;
                if (!buckets.TryGetValue(key, out bucket))
                {
                    bucket = new DirectionBucket();
                    buckets[key] = bucket;
                }
                bucket.Revenue += revenue;
                bucket.Cost += cost;
                if (revenue != 0m) bucket.RevenueRows++;
                if (cost != 0m) bucket.CostRows++;
            }
            if (validRows.Count == 0) return result;

            validRows.Sort(delegate(ParsedRevenueRow a, ParsedRevenueRow b) { return a.SourceRow.CompareTo(b.SourceRow); });
            List<string[]> directedPairs = CollectDirectedPairs(validRows, buckets);

            foreach (string[] pair in directedPairs)
            {
                EliminationCancellation.Check();
                string seller = pair[0], buyer = pair[1];
                HashSet<string> pairYears = new HashSet<string>(StringComparer.Ordinal);
                foreach (ParsedRevenueRow r in validRows)
                {
                    if ((r.Entity == seller && r.Party == buyer) || (r.Entity == buyer && r.Party == seller))
                        pairYears.Add(r.Year);
                }
                foreach (string year in pairYears)
                {
                    DirectionBucket sellSide;
                    buckets.TryGetValue(seller + "\u0001" + buyer + "\u0001" + year, out sellSide);
                    DirectionBucket buySide;
                    buckets.TryGetValue(buyer + "\u0001" + seller + "\u0001" + year, out buySide);

                    decimal sellerRev = sellSide != null ? sellSide.Revenue : 0m;
                    bool useReverse = buySide != null && buySide.CostRows > 0;
                    bool singleFallback = !useReverse && sellSide != null && sellSide.RevenueRows > 0 && sellSide.CostRows > 0;
                    decimal buyerCost = useReverse ? buySide.Cost : (singleFallback ? sellSide.Cost : 0m);
                    decimal offset = Math.Max(0m, Math.Min(sellerRev, buyerCost));
                    if (offset <= 0m) continue;

                    decimal remRev = offset;
                    for (int i = 0; i < validRows.Count && remRev > 0m; i++)
                    {
                        ParsedRevenueRow r = validRows[i];
                        if (r.Entity != seller || r.Party != buyer || r.Year != year || r.Revenue <= 0m) continue;
                        decimal take = Math.Min(r.Revenue, remRev);
                        decimal prior;
                        result.TryGetValue(r.SourceRow, out prior);
                        result[r.SourceRow] = Money2(prior + take);
                        remRev -= take;
                    }

                    if (useReverse)
                    {
                        decimal remCost = offset;
                        for (int i = 0; i < validRows.Count && remCost > 0m; i++)
                        {
                            ParsedRevenueRow r = validRows[i];
                            if (r.Entity != buyer || r.Party != seller || r.Year != year || r.Cost <= 0m) continue;
                            decimal take = Math.Min(r.Cost, remCost);
                            decimal prior;
                            result.TryGetValue(r.SourceRow, out prior);
                            result[r.SourceRow] = Money2(prior + take);
                            remCost -= take;
                        }
                    }
                }
            }
            return result;
        }

        internal static Dictionary<int, decimal> ComputeHierarchyRowOffsets(IList<EliminationRow> rows,
            IList<EliminationColumn> columns, MatrixOptions options)
        {
            Dictionary<int, decimal> result = new Dictionary<int, decimal>();
            if (rows == null || columns == null) return result;
            if (options == null) options = new MatrixOptions();
            foreach (EliminationRow row in rows)
                if (!result.ContainsKey(row.SourceRow)) result[row.SourceRow] = 0m;

            List<EliminationDiffBuilder.HierarchyOffsetPartition> ordered =
                EliminationDiffBuilder.PartitionHierarchyRows(rows, columns, options);
            foreach (EliminationDiffBuilder.HierarchyOffsetPartition partition in ordered)
            {
                EliminationCancellation.Check();
                Dictionary<int, decimal> subset = ComputeRowOffsets(partition.Rows, columns, options);
                foreach (KeyValuePair<int, decimal> entry in subset)
                    if (result.ContainsKey(entry.Key)) result[entry.Key] = entry.Value;
            }
            return result;
        }

        private static List<string[]> CollectDirectedPairs(IList<ParsedRevenueRow> validRows,
            Dictionary<string, DirectionBucket> buckets)
        {
            HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
            List<string[]> list = new List<string[]>();
            for (int i = 0; i < validRows.Count; i++)
            {
                ParsedRevenueRow r = validRows[i];
                if (r.Revenue != 0m || r.HasProfit)
                {
                    string key = r.Entity + "\u0001" + r.Party;
                    if (seen.Add(key)) list.Add(new[] { r.Entity, r.Party });
                }
            }
            // 再补充「仅买方填报了采购成本行、卖方漏报收入行」的单边异常对账方向 (卖方=r.Party → 买方=r.Entity)
            for (int i = 0; i < validRows.Count; i++)
            {
                ParsedRevenueRow r = validRows[i];
                if (r.Revenue == 0m && r.Cost != 0m)
                {
                    string sellerToBuyer = r.Party + "\u0001" + r.Entity;
                    if (seen.Add(sellerToBuyer)) list.Add(new[] { r.Party, r.Entity });
                }
            }
            list.Sort(delegate(string[] x, string[] y)
            {
                int c = string.Compare(x[0], y[0], StringComparison.Ordinal);
                return c != 0 ? c : string.Compare(x[1], y[1], StringComparison.Ordinal);
            });
            return list;
        }

        private static void BuildResult(EliminationMatrix result, EliminationDiffTable diff, MatrixOptions options)
        {
            result.Columns = EliminationMatrixBuilder.BuildColumns(diff.Years, options.StartColumn);
            int firstHeaderRow = options.StartRow + (options.TotalRow ? 1 : 0);
            int dataTop = firstHeaderRow + 2;
            int rowNumber = dataTop;
            int resultGroup = 0;

            Dictionary<int, List<EliminationDiffRow>> byGroup = new Dictionary<int, List<EliminationDiffRow>>();
            List<int> groupOrder = new List<int>();
            foreach (EliminationDiffRow line in diff.Rows)
            {
                EliminationCancellation.Check();
                bool hasOffset = line.Offset != null && line.Offset.Value != 0m;
                bool hasUnreal = line.Unrealized != null && line.Unrealized.Value != 0m;
                if (!hasOffset && !hasUnreal) continue;
                List<EliminationDiffRow> lines;
                if (!byGroup.TryGetValue(line.GroupIndex, out lines))
                {
                    lines = new List<EliminationDiffRow>();
                    byGroup[line.GroupIndex] = lines;
                    groupOrder.Add(line.GroupIndex);
                }
                lines.Add(line);
            }

            for (int g = 0; g < groupOrder.Count; g++)
            {
                EliminationCancellation.Check();
                if (g > 0) rowNumber += options.GroupGap > 0 ? options.GroupGap : 0;
                List<EliminationDiffRow> lines = byGroup[groupOrder[g]];
                EliminationDiffRow first = lines[0];
                bool anyUnrealized = false;
                for (int i = 0; i < lines.Count; i++)
                {
                    if (lines[i].Unrealized != null && lines[i].Unrealized.Value != 0m)
                    { anyUnrealized = true; break; }
                }

                // 第 1 行：销售方 借 营业收入 = 抵消金额
                MatrixRow revRow = new MatrixRow();
                revRow.RowNumber = rowNumber++;
                revRow.GroupIndex = resultGroup;
                revRow.Entity = first.Creditor;
                revRow.Customer = first.Debtor;
                revRow.Account = EliminationEngine.AccRevenue;
                revRow.Adjustment = "收入成本抵消";
                revRow.TemplateKey = "Revenue";
                revRow.Note = "";
                for (int i = 0; i < lines.Count; i++)
                {
                    EliminationDiffRow line = lines[i];
                    revRow.Debit[line.Year] = AsRef(line.Offset, line.OffsetReference);
                }
                result.Rows.Add(revRow);

                // 第 2 行：采购方 贷 营业成本 = 抵消金额（U=0）或 抵消金额 − U（U≠0）
                MatrixRow costRow = new MatrixRow();
                costRow.RowNumber = rowNumber++;
                costRow.GroupIndex = resultGroup;
                costRow.Entity = first.Debtor;
                costRow.Customer = first.Creditor;
                costRow.Account = EliminationEngine.AccCost;
                costRow.Adjustment = "收入成本抵消";
                costRow.TemplateKey = "Cost";
                costRow.Note = "";
                for (int i = 0; i < lines.Count; i++)
                {
                    EliminationDiffRow line = lines[i];
                    costRow.Credit[line.Year] = anyUnrealized
                        ? AsRef(line.OffsetCost, line.OffsetCostReference)
                        : AsRef(line.Offset, line.OffsetReference);
                }
                result.Rows.Add(costRow);

                // 第 3 行（仅当存在未实现内部交易损益 U≠0 时输出）：采购方 贷 存货 = U
                if (anyUnrealized)
                {
                    MatrixRow invRow = new MatrixRow();
                    invRow.RowNumber = rowNumber++;
                    invRow.GroupIndex = resultGroup;
                    invRow.Entity = first.Debtor;
                    invRow.Customer = first.Creditor;
                    invRow.Account = EliminationEngine.AccInventory;
                    invRow.Adjustment = "未实现内部交易损益";
                    invRow.TemplateKey = "Unrealized";
                    invRow.Note = "";
                    for (int i = 0; i < lines.Count; i++)
                    {
                        EliminationDiffRow line = lines[i];
                        if (line.Unrealized != null && line.Unrealized.Value != 0m)
                            invRow.Credit[line.Year] = AsRef(line.Unrealized, line.UnrealizedReference);
                    }
                    result.Rows.Add(invRow);
                }

                resultGroup++;
            }

            result.TemplateCount = 2;
            result.GroupCount = resultGroup;
            result.GroupGap = options.GroupGap;
            result.GroupStride = 2 + (options.GroupGap > 0 ? options.GroupGap : 0);

            if (!result.Balanced)
                result.Errors.Add("收入成本抵消结果恒等式校验未通过（存在借贷不平分组），请核对源表数据。");
        }

        private static string DirectionalAmountFormula(MatrixOptions options, Letters letters,
            string amountLetter, string year, string fromName, string toName)
        {
            if (string.IsNullOrEmpty(amountLetter) || string.IsNullOrEmpty(letters.Entity)
                || string.IsNullOrEmpty(letters.Counterparty) || string.IsNullOrEmpty(letters.Year))
                return null;
            FormulaKit kit = new FormulaKit(options);
            string entityCol = kit.ColData(letters.Entity);
            string partyCol = kit.ColData(letters.Counterparty);
            string yearCol = kit.ColData(letters.Year);
            string valueCol = kit.ColData(amountLetter);
            if (entityCol.Length == 0 || partyCol.Length == 0 || yearCol.Length == 0 || valueCol.Length == 0)
                return null;
            StringBuilder sb = new StringBuilder("=SUMPRODUCT(");
            sb.Append("(").Append(entityCol).Append("=\"").Append(fromName.Replace("\"", "\"\"")).Append("\")");
            sb.Append("*(").Append(partyCol).Append("=\"").Append(toName.Replace("\"", "\"\"")).Append("\")");
            sb.Append("*(LEFT(").Append(yearCol).Append(",4)=\"").Append(year).Append("\")");
            if (options.HasConditionColumn && !string.IsNullOrEmpty(letters.Condition))
            {
                string condCol = kit.ColData(letters.Condition);
                sb.Append("*((");
                for (int i = 0; i < EliminationEngine.ConditionIncludeValues.Length; i++)
                {
                    if (i > 0) sb.Append(")+(");
                    sb.Append(condCol).Append("=\"").Append(EliminationEngine.ConditionIncludeValues[i]).Append("\"");
                }
                sb.Append("))");
            }
            sb.Append("*IFERROR(").Append(valueCol).Append(",0))");
            return sb.ToString();
        }

        private static string NoteForRevenue(decimal revenue, decimal cost, decimal difference, decimal unrealized)
        {
            string suffix = unrealized != 0m
                ? "（含期末存货未实现损益" + MoneyAbs(unrealized) + (unrealized < 0m ? "，冲减" : "") + "）"
                : "";
            if (revenue == 0m && cost == 0m)
                return "未查询到内部收入与成本发生额，金额为0" + suffix;
            if (revenue == cost)
                return "以小抵大：双方发生额相等，全额抵消" + suffix;
            string gap = MoneyAbs(difference);
            if (revenue > cost)
                return "收入方大于成本方，差额" + gap + "为销售方收入超额，建议核查采购方暂估未入账、跨期在途存货或计入固定资产/在建工程/费用科目" + suffix;
            return "成本方大于收入方，差额" + gap + "为采购方成本超额，建议核查销售方收入跨期未确认、税额口径差异或采购方串户多记" + suffix;
        }

        private static string SheetNameOf(MatrixOptions options)
        {
            string name = options == null ? "" : (options.DiffSheetName ?? "").Trim();
            return name.Length > 0 ? name : EliminationGateway.RevenueDiffDefaultSheetName;
        }

        private static string SheetCellRef(string sheetName, string colLetter, int rowNumber)
        {
            if (string.IsNullOrEmpty(sheetName)) return null;
            return "='" + sheetName.Replace("'", "''") + "'!" + colLetter + rowNumber;
        }

        private static MatrixAmount AsRef(MatrixAmount source, string reference)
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
            MatrixAmount cell = new MatrixAmount();
            cell.Value = Money2(value);
            cell.Formula = formula;
            return cell;
        }

        private static bool IsBlankOrDash(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return true;
            string s = text.Trim();
            return s == "-" || s == "—" || s == "–";
        }

        private static bool TryParseOptionalAmount(string text, out decimal value)
        {
            value = 0m;
            if (IsBlankOrDash(text)) return true;
            return EliminationEngine.TryParseAmount(text, out value);
        }

        private static string FormatRatio(decimal ratio)
        {
            return (ratio * 100m).ToString("0.##", CultureInfo.InvariantCulture) + "%";
        }

        private static decimal Money2(decimal value)
        {
            return Math.Round(value, 2, MidpointRounding.AwayFromZero);
        }

        private static string MoneyAbs(decimal value)
        {
            return Math.Abs(Money2(value)).ToString("#,##0.00", CultureInfo.InvariantCulture);
        }

        private static string Text(EliminationRow row, EliminationRole role)
        {
            string value;
            return row.Values.TryGetValue(role, out value) ? (value ?? "").Trim() : "";
        }

        private static void AddWarning(EliminationDiffTable diff, EliminationMatrix result, string text)
        {
            if (!diff.Warnings.Contains(text) && diff.Warnings.Count < 200) diff.Warnings.Add(text);
            if (!result.Warnings.Contains(text) && result.Warnings.Count < 200) result.Warnings.Add(text);
        }
    }

    /// <summary>矩阵底稿构建器入口（转发至重构后的双表构建核以保持调用一致）。</summary>
    public static partial class EliminationMatrixBuilder
    {
        public static EliminationMatrix Build(IList<EliminationRow> rows,
            IList<EliminationColumn> columns, MatrixOptions options)
        {
            EliminationDiffTable diff;
            EliminationMatrix result;
            EliminationRevenueDiffBuilder.Build(rows, columns, options, out diff, out result);
            return result;
        }
    }
}
