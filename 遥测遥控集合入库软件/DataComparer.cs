using MongoDB.Bson;
using System;
using System.Collections.Generic;
using System.Linq;

namespace 遥测遥控集合入库软件
{
    public static class DataComparer
    {
        // 比较遥测数据
        public static List<string> Compare遥测Data(BsonDocument excelDoc, BsonDocument dbDoc)
        {
            var differences = new List<string>();
            
            // 比较所有字段
            var fields = new[] { "遥测代号", "遥测名称", "数值类型", "转换公式", "上限", "下限", "上下限条件", "单位", "长度", "进制显示" };
            
            foreach (var field in fields)
            {
                string excelValue = excelDoc.Contains(field) ? excelDoc[field].ToString() : "";
                string dbValue = dbDoc.Contains(field) ? dbDoc[field].ToString() : "";
                
                if (excelValue != dbValue)
                {
                    differences.Add($"  {field}: Excel='{excelValue}' vs DB='{dbValue}'");
                }
            }
            
            return differences;
        }

        // 比较遥控指令数据（复杂结构）
        public static List<string> Compare遥控指令Data(BsonDocument excelDoc, BsonDocument dbDoc)
        {
            var differences = new List<string>();
            
            // 比较基本字段
            var basicFields = new[] { "指令代号", "指令名称", "指令类型", "令后判断" };
            
            foreach (var field in basicFields)
            {
                string excelValue = excelDoc.Contains(field) ? excelDoc[field].ToString() : "";
                string dbValue = dbDoc.Contains(field) ? dbDoc[field].ToString() : "";
                
                if (excelValue != dbValue)
                {
                    differences.Add($"  {field}: Excel='{excelValue}' vs DB='{dbValue}'");
                }
            }

            // 比较指令参数数组
            if (excelDoc.Contains("指令参数") && dbDoc.Contains("指令参数"))
            {
                var excelParams = excelDoc["指令参数"].AsBsonArray;
                var dbParams = dbDoc["指令参数"].AsBsonArray;

                if (excelParams.Count != dbParams.Count)
                {
                    differences.Add($"  指令参数数量不同: Excel有{excelParams.Count}个参数, DB有{dbParams.Count}个参数");
                }
                else
                {
                    for (int i = 0; i < excelParams.Count; i++)
                    {
                        var excelParam = excelParams[i].AsBsonDocument;
                        var dbParam = dbParams[i].AsBsonDocument;
                        
                        var paramDiff = CompareParameter(excelParam, dbParam, i);
                        if (paramDiff.Count > 0)
                        {
                            differences.Add($"  参数[{i}]不同:");
                            differences.AddRange(paramDiff.Select(d => "    " + d));
                        }
                    }
                }
            }
            else if (excelDoc.Contains("指令参数") != dbDoc.Contains("指令参数"))
            {
                differences.Add("  指令参数存在性不同");
            }

            return differences;
        }

        // 比较单个参数
        private static List<string> CompareParameter(BsonDocument excelParam, BsonDocument dbParam, int index)
        {
            var differences = new List<string>();
            
            // 获取所有可能的字段
            var allFields = new HashSet<string>();
            foreach (var elem in excelParam.Elements)
            {
                allFields.Add(elem.Name);
            }
            foreach (var elem in dbParam.Elements)
            {
                allFields.Add(elem.Name);
            }

            foreach (var field in allFields)
            {
                if (field == "_id") continue; // 跳过MongoDB的_id字段

                bool excelHas = excelParam.Contains(field);
                bool dbHas = dbParam.Contains(field);

                if (!excelHas && !dbHas) continue;

                if (!excelHas)
                {
                    differences.Add($"{field}: Excel中缺失, DB='{dbParam[field]}'");
                }
                else if (!dbHas)
                {
                    differences.Add($"{field}: DB中缺失, Excel='{excelParam[field]}'");
                }
                else
                {
                    // 两者都有，比较值
                    string excelValue = SerializeBsonValue(excelParam[field]);
                    string dbValue = SerializeBsonValue(dbParam[field]);

                    if (excelValue != dbValue)
                    {
                        differences.Add($"{field}: Excel='{excelValue}' vs DB='{dbValue}'");
                    }
                }
            }

            return differences;
        }

        // 序列化BSON值为字符串（用于比较）
        private static string SerializeBsonValue(BsonValue value)
        {
            if (value.IsBsonNull)
                return "";
            
            if (value.IsBsonArray)
            {
                var arr = value.AsBsonArray;
                return "[" + string.Join(", ", arr.Select(v => SerializeBsonValue(v))) + "]";
            }
            
            if (value.IsBsonDocument)
            {
                var doc = value.AsBsonDocument;
                return "{" + string.Join(", ", doc.Elements.Select(e => $"{e.Name}:{SerializeBsonValue(e.Value)}")) + "}";
            }
            
            return value.ToString();
        }

        // 检查两个文档是否完全一致
        public static bool AreDocumentsEqual(BsonDocument doc1, BsonDocument doc2, string dataType)
        {
            if (dataType == "遥测" || dataType == "方阵遥测")
            {
                return Compare遥测Data(doc1, doc2).Count == 0;
            }
            else if (dataType == "遥控指令" || dataType == "方阵遥控")
            {
                return Compare遥控指令Data(doc1, doc2).Count == 0;
            }
            
            return false;
        }
    }
}
