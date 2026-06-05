using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text.RegularExpressions;
using WeyuCore_H5.Models;
using WeyuCore_H5.Models.JSR;

namespace SPCQualitySystem
{
    /// <summary>
    /// SPC 公式計算器 - 支援依賴項目數據處理和多層公式引用
    /// </summary>
    public class SpcFormulaCalculator
    {
        #region 主要計算方法

        /// <summary>
        /// 依據公式內容計算數值 - 支援多層依賴關係
        /// </summary>
        /// <param name="spcFunctionDescription">公式內容</param>
        /// <param name="uploadItems">上傳項目列表</param>
        /// <param name="allSpcControls">所有 SPC 控制項資訊（用於查找依賴項的公式）</param>
        /// <returns>計算結果，如果無法計算則返回 null</returns>
        public static string CalculateFormulaValue(
            string spcFunctionDescription,
     List<JsrSpcUploadInfoItem> uploadItems,
            List<SpcFileCtrlInfo> allSpcControls = null)
        {
            try
            {
                if (string.IsNullOrEmpty(spcFunctionDescription) || uploadItems == null || uploadItems.Count == 0)
                {
                    return null;
                }

                // 建立計算快取,避免重複計算
                var calculationCache = new Dictionary<string, double>();

                // 先將已有值的項目加入快取
                foreach (var item in uploadItems)
                {
                    if (!string.IsNullOrEmpty(item.DcItemValue) &&
                double.TryParse(item.DcItemValue, out double value))
                    {
                        calculationCache[item.DcItemName] = value;
                    }
                }

                // 使用正則表達式擷取所有 [項目名稱] 格式的變數
                var pattern = @"\[([^\]]+)\]";
                var matches = Regex.Matches(spcFunctionDescription, pattern);

                if (matches.Count == 0)
                {
                    return null;
                }

                // 建立項目名稱與數值的對應表
                var itemValueMap = new Dictionary<string, double>();

                foreach (Match match in matches)
                {
                    string itemName = match.Groups[1].Value;

                    // 如果快取中已有此項目的值，直接使用
                    if (calculationCache.ContainsKey(itemName))
                    {
                        itemValueMap[itemName] = calculationCache[itemName];
                        continue;
                    }

                    // 在 uploadItems 中尋找該項目
                    var foundItem = uploadItems.FirstOrDefault(item => item.DcItemName == itemName);

                    if (foundItem != null && !string.IsNullOrEmpty(foundItem.DcItemValue))
                    {
                        // 嘗試解析數值
                        if (double.TryParse(foundItem.DcItemValue, out double value))
                        {
                            itemValueMap[itemName] = value;
                            calculationCache[itemName] = value;
                        }
                        else
                        {
                            return null;
                        }
                    }
                    else if (allSpcControls != null)
                    {
                        // 項目不存在或數值為空，檢查是否有對應的公式可以計算
                        var dependentCtrl = allSpcControls.FirstOrDefault(ctrl => ctrl.CtrlName == itemName);

                        if (dependentCtrl != null && !string.IsNullOrEmpty(dependentCtrl.SpcFunctionDescription))
                        {
                            // 遞迴計算依賴項目的值
                            string calculatedValue = CalculateFormulaValue(
                               dependentCtrl.SpcFunctionDescription,
                            uploadItems,
                                 allSpcControls);

                            if (!string.IsNullOrEmpty(calculatedValue) &&
                       double.TryParse(calculatedValue, out double dependentValue))
                            {
                                itemValueMap[itemName] = dependentValue;
                                calculationCache[itemName] = dependentValue;

                                // 更新 uploadItems 中的值,讓後續可以直接使用
                                var itemToUpdate = uploadItems.FirstOrDefault(item => item.DcItemName == itemName);

                                if (itemToUpdate == null)
                                {
                                    // 如果不存在,創建一個新的項目
                                    uploadItems.Add(new JsrSpcUploadInfoItem
                                    {
                                        DcItemName = itemName,
                                        DcItemValue = calculatedValue,
                                        SpcItemValue = calculatedValue
                                    });
                                }
                                else
                                {
                                    itemToUpdate.DcItemValue = calculatedValue;
                                    itemToUpdate.SpcItemValue = calculatedValue;
                                }
                            }
                            else
                            {
                                return null;
                            }
                        }
                        else
                        {
                            return null;
                        }
                    }
                    else
                    {
                        return null;
                    }
                }

                // 檢查是否有足夠數據進行計算
                if (itemValueMap.Count == 0)
                {
                    return null;
                }

                // 解析並執行公式
                return EvaluateFormula(spcFunctionDescription, itemValueMap);
            }
            catch (Exception ex)
            {
                throw new Exception($"計算公式時發生錯誤：{spcFunctionDescription} - {ex.Message}", ex);
            }
        }

        /// <summary>
        /// 批次計算所有有公式的項目 - 自動處理依賴順序
        /// </summary>
        /// <param name="allSpcControls">所有 SPC 控制項資訊</param>
        /// <param name="uploadItems">已有值的項目列表</param>
        /// <returns>更新後的項目列表</returns>
        public static List<JsrSpcUploadInfoItem> CalculateAllFormulas(
    List<SpcFileCtrlInfo> allSpcControls,
            List<JsrSpcUploadInfoItem> uploadItems)
        {
            try
            {
                // 建立依賴關係圖
                var dependencyGraph = BuildDependencyGraph(allSpcControls);

                // 進行拓撲排序,獲取計算順序
                var calculationOrder = TopologicalSort(dependencyGraph);

                // 按照順序計算每個公式項目
                foreach (var ctrlName in calculationOrder)
                {
                    var ctrl = allSpcControls.FirstOrDefault(c => c.CtrlName == ctrlName);

                    if (ctrl != null && !string.IsNullOrEmpty(ctrl.SpcFunctionDescription))
                    {
                        // 檢查是否已經有計算結果
                        var existingItem = uploadItems.FirstOrDefault(item => item.DcItemName == ctrlName);

                        if (existingItem == null || string.IsNullOrEmpty(existingItem.DcItemValue))
                        {
                            // 計算公式值
                            string calculatedValue = CalculateFormulaValue(
                   ctrl.SpcFunctionDescription,
                     uploadItems,
                       allSpcControls);

                            if (!string.IsNullOrEmpty(calculatedValue))
                            {
                                if (existingItem == null)
                                {
                                    // 創建新項目
                                    uploadItems.Add(new JsrSpcUploadInfoItem
                                    {
                                        DcItemName = ctrlName,
                                        DcItemValue = calculatedValue,
                                        SpcItemValue = calculatedValue
                                    });
                                }
                                else
                                {
                                    // 更新現有項目
                                    existingItem.DcItemValue = calculatedValue;
                                    existingItem.SpcItemValue = calculatedValue;
                                }
                            }
                        }
                    }
                }

                return uploadItems;
            }
            catch (Exception ex)
            {
                throw new Exception($"批次計算公式時發生錯誤：{ex.Message}", ex);
            }
        }

        #endregion

        #region 依賴關係處理

        /// <summary>
        /// 建立依賴關係圖
        /// </summary>
        /// <param name="allSpcControls">所有 SPC 控制項</param>
        /// <returns>依賴關係圖（項目名稱 -> 依賴的項目列表）</returns>
        private static Dictionary<string, List<string>> BuildDependencyGraph(List<SpcFileCtrlInfo> allSpcControls)
        {
            var graph = new Dictionary<string, List<string>>();
            var pattern = @"\[([^\]]+)\]";

            foreach (var ctrl in allSpcControls)
            {
                if (string.IsNullOrEmpty(ctrl.SpcFunctionDescription))
                {
                    // 沒有公式的項目也要加入圖中，但沒有依賴
                    if (!graph.ContainsKey(ctrl.CtrlName))
                    {
                        graph[ctrl.CtrlName] = new List<string>();
                    }
                    continue;
                }

                var dependencies = new List<string>();
                var matches = Regex.Matches(ctrl.SpcFunctionDescription, pattern);

                foreach (Match match in matches)
                {
                    string dependencyName = match.Groups[1].Value;
                    dependencies.Add(dependencyName);
                }

                graph[ctrl.CtrlName] = dependencies;
            }

            return graph;
        }

        /// <summary>
        /// 拓撲排序 - 獲取正確的計算順序
        /// </summary>
        /// <param name="graph">依賴關係圖</param>
        /// <returns>排序後的項目名稱列表</returns>
        private static List<string> TopologicalSort(Dictionary<string, List<string>> graph)
        {
            var result = new List<string>();
            var visited = new HashSet<string>();
            var visiting = new HashSet<string>();

            void Visit(string node)
            {
                if (visited.Contains(node))
                    return;

                if (visiting.Contains(node))
                    throw new Exception($"偵測到循環依賴：{node}");

                visiting.Add(node);

                if (graph.ContainsKey(node))
                {
                    foreach (var dependency in graph[node])
                    {
                        Visit(dependency);
                    }
                }

                visiting.Remove(node);
                visited.Add(node);
                result.Add(node);
            }

            foreach (var node in graph.Keys)
            {
                Visit(node);
            }

            return result;
        }

        #endregion

        #region 公式評估

        /// <summary>
        /// 評估並執行公式
        /// </summary>
        /// <param name="formula">原始公式字串</param>
        /// <param name="itemValueMap">項目名稱與數值的對應表</param>
        /// <returns>計算結果</returns>
        private static string EvaluateFormula(string formula, Dictionary<string, double> itemValueMap)
        {
            try
            {
                // 將公式中的項目名稱替換為實際數值
                string processedFormula = formula;

                foreach (var kvp in itemValueMap)
                {
                    string itemName = kvp.Key;
                    double value = kvp.Value;

                    // 替換 [項目名稱] 為實際數值
                    processedFormula = processedFormula.Replace($"[{itemName}]", value.ToString());
                }

                // 處理不同類型的函數
                var trimmedFormula = processedFormula.Trim();

                if (trimmedFormula.StartsWith("Avg(", StringComparison.OrdinalIgnoreCase))
                {
                    return CalculateAverage(processedFormula);
                }
                else if (trimmedFormula.StartsWith("Max(", StringComparison.OrdinalIgnoreCase))
                {
                    return CalculateMaximum(processedFormula);
                }
                else if (trimmedFormula.StartsWith("Min(", StringComparison.OrdinalIgnoreCase))
                {
                    return CalculateMinimum(processedFormula);
                }
                else if (trimmedFormula.StartsWith("Round(", StringComparison.OrdinalIgnoreCase))
                {
                    return CalculateRound(processedFormula);
                }
                else if (trimmedFormula.StartsWith("Sum(", StringComparison.OrdinalIgnoreCase))
                {
                    return CalculateSum(processedFormula);
                }
                else if (trimmedFormula.StartsWith("Abs(", StringComparison.OrdinalIgnoreCase))
                {
                    return CalculateAbsolute(processedFormula);
                }
                else
                {
                    // 處理簡單的數學表達式（加、減、乘、除）
                    return EvaluateComplexExpression(processedFormula);
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"評估公式時發生錯誤：{ex.Message}", ex);
            }
        }

        #endregion

        #region 函數計算

        private static string CalculateAverage(string avgFormula)
        {
            try
            {
                var values = ExtractFunctionParameters(avgFormula, "Avg");
                if (values.Count == 0)
                {
                    return null;
                }

                double average = values.Average();
                return Math.Round(average, 4).ToString();
            }
            catch (Exception ex)
            {
                throw new Exception($"計算平均值時發生錯誤：{ex.Message}", ex);
            }
        }

        private static string CalculateMaximum(string maxFormula)
        {
            try
            {
                var values = ExtractFunctionParameters(maxFormula, "Max");
                if (values.Count == 0)
                {
                    return null;
                }

                double maximum = values.Max();
                return maximum.ToString();
            }
            catch (Exception ex)
            {
                throw new Exception($"計算最大值時發生錯誤：{ex.Message}", ex);
            }
        }

        private static string CalculateMinimum(string minFormula)
        {
            try
            {
                var values = ExtractFunctionParameters(minFormula, "Min");
                if (values.Count == 0)
                {
                    return null;
                }

                double minimum = values.Min();
                return minimum.ToString();
            }
            catch (Exception ex)
            {
                throw new Exception($"計算最小值時發生錯誤：{ex.Message}", ex);
            }
        }

        private static string CalculateRound(string roundFormula)
        {
            try
            {
                string content = roundFormula.Trim();
                if (content.StartsWith("Round(", StringComparison.OrdinalIgnoreCase))
                {
                    content = content.Substring(6);
                }

                if (content.EndsWith(")"))
                {
                    content = content.Substring(0, content.Length - 1);
                }

                var expressions = SplitExpressions(content);

                if (expressions.Count < 1)
                {
                    return null;
                }

                double value = EvaluateExpression(expressions[0]);

                int decimals = 0;
                if (expressions.Count > 1)
                {
                    decimals = (int)EvaluateExpression(expressions[1]);
                }

                double rounded = Math.Round(value, decimals, MidpointRounding.AwayFromZero);
                return rounded.ToString();
            }
            catch (Exception ex)
            {
                throw new Exception($"計算四捨五入時發生錯誤：{ex.Message}", ex);
            }
        }

        private static string CalculateSum(string sumFormula)
        {
            try
            {
                var values = ExtractFunctionParameters(sumFormula, "Sum");
                if (values.Count == 0)
                {
                    return null;
                }

                double sum = values.Sum();
                return sum.ToString();
            }
            catch (Exception ex)
            {
                throw new Exception($"計算總和時發生錯誤：{ex.Message}", ex);
            }
        }

        private static string CalculateAbsolute(string absFormula)
        {
            try
            {
                string content = absFormula.Trim();
                if (content.StartsWith("Abs(", StringComparison.OrdinalIgnoreCase))
                {
                    content = content.Substring(4);
                }

                if (content.EndsWith(")"))
                {
                    content = content.Substring(0, content.Length - 1);
                }

                double value = EvaluateExpression(content.Trim());
                double absolute = Math.Abs(value);
                return absolute.ToString();
            }
            catch (Exception ex)
            {
                throw new Exception($"計算絕對值時發生錯誤：{ex.Message}", ex);
            }
        }

        #endregion

        #region 輔助方法

        private static List<double> ExtractFunctionParameters(string functionFormula, string functionName)
        {
            var results = new List<double>();

            string content = functionFormula.Trim();
            string prefix = $"{functionName}(";

            if (content.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                content = content.Substring(prefix.Length);
            }

            if (content.EndsWith(")"))
            {
                content = content.Substring(0, content.Length - 1);
            }

            var expressions = SplitExpressions(content);

            foreach (string expression in expressions)
            {
                double result = EvaluateExpression(expression.Trim());
                results.Add(result);
            }

            return results;
        }

        private static string EvaluateComplexExpression(string expression)
        {
            try
            {
                double result = EvaluateExpression(expression);
                return result.ToString();
            }
            catch (Exception ex)
            {
                throw new Exception($"評估複雜表達式時發生錯誤：{ex.Message}", ex);
            }
        }

        private static List<string> SplitExpressions(string content)
        {
            var expressions = new List<string>();
            var currentExpression = "";
            int parenthesesLevel = 0;

            for (int i = 0; i < content.Length; i++)
            {
                char c = content[i];

                if (c == '(')
                {
                    parenthesesLevel++;
                    currentExpression += c;
                }
                else if (c == ')')
                {
                    parenthesesLevel--;
                    currentExpression += c;
                }
                else if (c == ',' && parenthesesLevel == 0)
                {
                    if (!string.IsNullOrWhiteSpace(currentExpression))
                    {
                        expressions.Add(currentExpression.Trim());
                    }
                    currentExpression = "";
                }
                else
                {
                    currentExpression += c;
                }
            }

            if (!string.IsNullOrWhiteSpace(currentExpression))
            {
                expressions.Add(currentExpression.Trim());
            }

            return expressions;
        }

        private static double EvaluateExpression(string expression)
        {
            try
            {
                expression = expression.Trim();
                if (expression.StartsWith("(") && expression.EndsWith(")"))
                {
                    expression = expression.Substring(1, expression.Length - 2).Trim();
                }

                return EvaluateSimpleExpression(expression);
            }
            catch (Exception ex)
            {
                throw new Exception($"評估表達式 '{expression}' 時發生錯誤：{ex.Message}", ex);
            }
        }

        private static double EvaluateSimpleExpression(string expression)
        {
            try
            {
                expression = expression.Replace(" ", "");

                // 處理括號
                while (expression.Contains("("))
                {
                    int startIndex = expression.LastIndexOf('(');
                    int endIndex = expression.IndexOf(')', startIndex);

                    if (endIndex == -1)
                    {
                        throw new Exception("括號不匹配");
                    }

                    string innerExpression = expression.Substring(startIndex + 1, endIndex - startIndex - 1);
                    double innerResult = EvaluateArithmetic(innerExpression);

                    expression = expression.Substring(0, startIndex) +
                  innerResult.ToString() +
             expression.Substring(endIndex + 1);
                }

                return EvaluateArithmetic(expression);
            }
            catch (Exception ex)
            {
                throw new Exception($"評估簡單表達式時發生錯誤：{ex.Message}", ex);
            }
        }

        private static double EvaluateArithmetic(string expression)
        {
            try
            {
                // 使用 DataTable.Compute 來計算表達式
                var dataTable = new DataTable();
                var result = dataTable.Compute(expression, "");
                return Convert.ToDouble(result);
            }
            catch (Exception ex)
            {
                throw new Exception($"評估四則運算時發生錯誤：{ex.Message}", ex);
            }
        }

        #endregion
    }
}
