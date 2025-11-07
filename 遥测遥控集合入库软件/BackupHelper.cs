using MongoDB.Bson;
using MongoDB.Driver;
using OfficeOpenXml;
using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace 遥测遥控集合入库软件
{
    /// <summary>
    /// 备份辅助类 - 在入库前自动生成Excel备份文件
    /// </summary>
    public static class BackupHelper
    {
        /// <summary>
        /// 备份遥控集合到Excel文件
        /// </summary>
        public static bool 备份遥控集合(IMongoDatabase database)
        {
            try
            {
                ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
                using (var package = new ExcelPackage())
                {
                    var collectionNames = database.ListCollectionNames().ToList();
                    if (collectionNames.Count == 0)
                    {
                        MessageBox.Show("数据库为空，无需备份。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return true;
                    }

                    foreach (var collectionName in collectionNames)
                    {
                        var collection = database.GetCollection<BsonDocument>(collectionName);
                        var documents = collection.Find(new BsonDocument()).ToList();
                        var worksheet = package.Workbook.Worksheets.Add(collectionName);

                        const int COL_MARKER = 1;
                        const int COL_CODE = 2;
                        const int COL_NAME = 4;
                        const int COL_TYPE = 6;
                        const int COL_PARAM_NAME = 7;
                        const int COL_BYTE_LEN = 8;
                        const int COL_PARAM_TYPE = 9;
                        const int COL_VALUE = 10;
                        const int COL_UNIT = 11;
                        const int COL_JUDGE = 13;
                        const int COL_FORMULA = 14;
                        const int COL_UPPER = 15;
                        const int COL_LOWER = 16;

                        int headerRow = 4;
                        worksheet.Cells[1, 1].Value = "东升宇航";
                        worksheet.Cells[2, 1].Value = "东升宇航";
                        worksheet.Cells[3, 1].Value = "东升宇航";
                        worksheet.Cells[headerRow, COL_MARKER].Value = "序号";
                        worksheet.Cells[headerRow, COL_CODE].Value = "指令代号";
                        worksheet.Cells[headerRow, COL_NAME].Value = "指令名称";
                        worksheet.Cells[headerRow, COL_TYPE].Value = "指令类型";
                        worksheet.Cells[headerRow, COL_PARAM_NAME].Value = "参数名称";
                        worksheet.Cells[headerRow, COL_BYTE_LEN].Value = "字节数";
                        worksheet.Cells[headerRow, COL_PARAM_TYPE].Value = "参数类型";
                        worksheet.Cells[headerRow, COL_VALUE].Value = "数值";
                        worksheet.Cells[headerRow, COL_UNIT].Value = "单位";
                        worksheet.Cells[headerRow, COL_JUDGE].Value = "令后判断/枚举后判";
                        worksheet.Cells[headerRow, COL_FORMULA].Value = "公式";
                        worksheet.Cells[headerRow, COL_UPPER].Value = "上限";
                        worksheet.Cells[headerRow, COL_LOWER].Value = "下限";

                        int row = 5;
                        int seq = 1;

                        foreach (var doc in documents)
                        {
                            string 指令代号 = doc.Contains("指令代号") ? doc["指令代号"].AsString : string.Empty;
                            string 指令名称 = doc.Contains("指令名称") ? doc["指令名称"].AsString : string.Empty;
                            string 指令类型 = doc.Contains("指令类型") ? doc["指令类型"].AsString : string.Empty;
                            string 令后判断 = doc.Contains("令后判断") ? doc["令后判断"].AsString : string.Empty;
                            var 参数数组 = doc.Contains("指令参数") ? doc["指令参数"].AsBsonArray : new BsonArray();
                            bool isFirstParamRowForInstruction = true;

                            foreach (var 参数Item in 参数数组)
                            {
                                var 参数Doc = 参数Item.AsBsonDocument;
                                string 参数名称 = 参数Doc.Contains("名称") ? 参数Doc["名称"].ToString() : string.Empty;
                                string 字节数Str = string.Empty;
                                if (参数Doc.Contains("字节数"))
                                {
                                    try
                                    {
                                        var d = 参数Doc["字节数"].ToDouble();
                                        字节数Str = d % 1 == 0 ? ((long)d).ToString() : d.ToString();
                                    }
                                    catch { 字节数Str = 参数Doc["字节数"].ToString(); }
                                }
                                string 参数类型 = 参数Doc.Contains("参数类型") ? 参数Doc["参数类型"].ToString() : string.Empty;
                                string 公式 = 参数Doc.Contains("公式") ? 参数Doc["公式"].ToString() : string.Empty;
                                string 单位 = 参数Doc.Contains("单位") ? 参数Doc["单位"].ToString() : string.Empty;
                                string 上限 = 参数Doc.Contains("上限") ? 参数Doc["上限"].ToString() : string.Empty;
                                string 下限 = 参数Doc.Contains("下限") ? 参数Doc["下限"].ToString() : string.Empty;
                                var 数值数组 = 参数Doc.Contains("数值") ? 参数Doc["数值"].AsBsonArray : new BsonArray();
                                var 枚举后判数组 = 参数Doc.Contains("枚举后判") ? 参数Doc["枚举后判"].AsBsonArray : new BsonArray();

                                if (isFirstParamRowForInstruction)
                                {
                                    worksheet.Cells[row, COL_MARKER].Value = seq;
                                    worksheet.Cells[row, COL_CODE].Value = 指令代号;
                                    worksheet.Cells[row, COL_NAME].Value = 指令名称;
                                    worksheet.Cells[row, COL_TYPE].Value = 指令类型;
                                    worksheet.Cells[row, COL_JUDGE].Value = 令后判断;
                                    worksheet.Cells[row, COL_PARAM_NAME].Value = 参数名称;
                                    worksheet.Cells[row, COL_BYTE_LEN].Value = 字节数Str;
                                    worksheet.Cells[row, COL_PARAM_TYPE].Value = 参数类型;
                                    worksheet.Cells[row, COL_FORMULA].Value = 公式;
                                    if (数值数组.Count > 0) worksheet.Cells[row, COL_VALUE].Value = 数值数组[0].ToString();
                                    row++;
                                    isFirstParamRowForInstruction = false;
                                    seq++;
                                    for (int i = 1; i < 数值数组.Count; i++)
                                    {
                                        worksheet.Cells[row, COL_VALUE].Value = 数值数组[i].ToString();
                                        string enumJudge = (i < 枚举后判数组.Count) ? 枚举后判数组[i].ToString() : string.Empty;
                                        worksheet.Cells[row, COL_JUDGE].Value = enumJudge;
                                        row++;
                                    }
                                }
                                else
                                {
                                    worksheet.Cells[row, COL_PARAM_NAME].Value = 参数名称;
                                    worksheet.Cells[row, COL_BYTE_LEN].Value = 字节数Str;
                                    worksheet.Cells[row, COL_PARAM_TYPE].Value = 参数类型;
                                    worksheet.Cells[row, COL_FORMULA].Value = 公式;
                                    worksheet.Cells[row, COL_UNIT].Value = 单位;
                                    if (数值数组.Count > 0) worksheet.Cells[row, COL_VALUE].Value = 数值数组[0].ToString();
                                    if (枚举后判数组.Count > 0) worksheet.Cells[row, COL_JUDGE].Value = 枚举后判数组[0].ToString();
                                    else
                                    {
                                        worksheet.Cells[row, COL_UPPER].Value = 上限;
                                        worksheet.Cells[row, COL_LOWER].Value = 下限;
                                    }
                                    row++;
                                    for (int i = 1; i < 数值数组.Count; i++)
                                    {
                                        worksheet.Cells[row, COL_VALUE].Value = 数值数组[i].ToString();
                                        if (枚举后判数组.Count > 0)
                                        {
                                            string enumJudge = (i < 枚举后判数组.Count) ? 枚举后判数组[i].ToString() : string.Empty;
                                            worksheet.Cells[row, COL_JUDGE].Value = enumJudge;
                                        }
                                        row++;
                                    }
                                }
                            }
                            if (参数数组.Count == 0)
                            {
                                worksheet.Cells[row, COL_MARKER].Value = seq;
                                worksheet.Cells[row, COL_CODE].Value = 指令代号;
                                worksheet.Cells[row, COL_NAME].Value = 指令名称;
                                worksheet.Cells[row, COL_TYPE].Value = 指令类型;
                                worksheet.Cells[row, COL_JUDGE].Value = 令后判断;
                                row++;
                                seq++;
                            }
                        }
                        if (worksheet.Dimension != null)
                            worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();
                    }

                    // 自动保存到程序所在目录的"备份"文件夹
                    string exePath = AppDomain.CurrentDomain.BaseDirectory;
                    string backupFolder = Path.Combine(exePath, "备份");
                    
                    // 如果备份文件夹不存在，则创建
                    if (!Directory.Exists(backupFolder))
                    {
                        Directory.CreateDirectory(backupFolder);
                    }
                    
                    string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                    string backupPath = Path.Combine(backupFolder, $"遥控集合备份_{timestamp}.xlsx");
                    package.SaveAs(new FileInfo(backupPath));
                    MessageBox.Show($"遥控集合备份已保存至：\n{backupPath}", "备份成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"备份遥控集合失败：{ex.Message}", "备份错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        /// <summary>
        /// 备份遥测集合到Excel文件
        /// </summary>
        public static bool 备份遥测集合(IMongoDatabase database)
        {
            try
            {
                ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
                using (var package = new ExcelPackage())
                {
                    var collectionNames = database.ListCollectionNames().ToList();
                    if (collectionNames.Count == 0)
                    {
                        MessageBox.Show("数据库为空，无需备份。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return true;
                    }

                    foreach (var collectionName in collectionNames)
                    {
                        var collection = database.GetCollection<BsonDocument>(collectionName);
                        var documents = collection.Find(new BsonDocument()).ToList();
                        var worksheet = package.Workbook.Worksheets.Add(collectionName);
                        worksheet.Cells[1, 1].Value = "东升宇航";
                        worksheet.Cells[2, 1].Value = "东升宇航";
                        worksheet.Cells[3, 1].Value = "东升宇航";
                        worksheet.Cells[4, 1].Value = "东升宇航";
                        worksheet.Cells[5, 2].Value = "遥测代号";
                        worksheet.Cells[5, 3].Value = "遥测名称";
                        worksheet.Cells[5, 4].Value = "数值类型";
                        worksheet.Cells[5, 5].Value = "转换公式";
                        worksheet.Cells[5, 7].Value = "上限";
                        worksheet.Cells[5, 8].Value = "下限";
                        worksheet.Cells[5, 9].Value = "上下限条件";
                        worksheet.Cells[5, 10].Value = "单位";
                        worksheet.Cells[5, 11].Value = "长度";
                        worksheet.Cells[5, 12].Value = "进制显示";

                        int row = 6;
                        foreach (var document in documents)
                        {
                            worksheet.Cells[row, 2].Value = document["遥测代号"].AsString;
                            worksheet.Cells[row, 3].Value = document["遥测名称"].AsString;
                            worksheet.Cells[row, 4].Value = document["数值类型"].AsString;
                            worksheet.Cells[row, 5].Value = document["转换公式"].AsString;
                            worksheet.Cells[row, 7].Value = document["上限"].AsString;
                            worksheet.Cells[row, 8].Value = document["下限"].AsString;
                            worksheet.Cells[row, 9].Value = document["上下限条件"].AsString;
                            worksheet.Cells[row, 10].Value = document["单位"].AsString;
                            worksheet.Cells[row, 11].Value = document["长度"].AsString;
                            worksheet.Cells[row, 12].Value = document["进制显示"].AsString;
                            row++;
                        }
                    }

                    // 自动保存到程序所在目录的"备份"文件夹
                    string exePath = AppDomain.CurrentDomain.BaseDirectory;
                    string backupFolder = Path.Combine(exePath, "备份");
                    
                    // 如果备份文件夹不存在，则创建
                    if (!Directory.Exists(backupFolder))
                    {
                        Directory.CreateDirectory(backupFolder);
                    }
                    
                    string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                    string backupPath = Path.Combine(backupFolder, $"遥测集合备份_{timestamp}.xlsx");
                    package.SaveAs(new FileInfo(backupPath));
                    MessageBox.Show($"遥测集合备份已保存至：\n{backupPath}", "备份成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"备份遥测集合失败：{ex.Message}", "备份错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        /// <summary>
        /// 备份方阵遥控到Excel文件
        /// </summary>
        public static bool 备份方阵遥控(IMongoDatabase database)
        {
            try
            {
                ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
                using (var package = new ExcelPackage())
                {
                    var collectionNames = database.ListCollectionNames().ToList();
                    if (collectionNames.Count == 0)
                    {
                        MessageBox.Show("数据库为空，无需备份。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return true;
                    }

                    foreach (var collectionName in collectionNames)
                    {
                        var collection = database.GetCollection<BsonDocument>(collectionName);
                        var documents = collection.Find(new BsonDocument()).ToList();
                        var worksheet = package.Workbook.Worksheets.Add(collectionName);

                        const int COL_MARKER = 1;
                        const int COL_CODE = 2;
                        const int COL_NAME = 4;
                        const int COL_TYPE = 6;
                        const int COL_PARAM_NAME = 7;
                        const int COL_BYTE_LEN = 8;
                        const int COL_PARAM_TYPE = 9;
                        const int COL_VALUE = 10;
                        const int COL_UNIT = 11;
                        const int COL_JUDGE = 13;
                        const int COL_FORMULA = 14;
                        const int COL_UPPER = 15;
                        const int COL_LOWER = 16;

                        int headerRow = 4;
                        worksheet.Cells[1, 1].Value = "东升宇航";
                        worksheet.Cells[2, 1].Value = "东升宇航";
                        worksheet.Cells[3, 1].Value = "东升宇航";
                        worksheet.Cells[headerRow, COL_MARKER].Value = "序号";
                        worksheet.Cells[headerRow, COL_CODE].Value = "指令代号";
                        worksheet.Cells[headerRow, COL_NAME].Value = "指令名称";
                        worksheet.Cells[headerRow, COL_TYPE].Value = "指令类型";
                        worksheet.Cells[headerRow, COL_PARAM_NAME].Value = "参数名称";
                        worksheet.Cells[headerRow, COL_BYTE_LEN].Value = "字节数";
                        worksheet.Cells[headerRow, COL_PARAM_TYPE].Value = "参数类型";
                        worksheet.Cells[headerRow, COL_VALUE].Value = "数值";
                        worksheet.Cells[headerRow, COL_UNIT].Value = "单位";
                        worksheet.Cells[headerRow, COL_JUDGE].Value = "令后判断/枚举后判";
                        worksheet.Cells[headerRow, COL_FORMULA].Value = "公式";
                        worksheet.Cells[headerRow, COL_UPPER].Value = "上限";
                        worksheet.Cells[headerRow, COL_LOWER].Value = "下限";

                        int row = 5;
                        int seq = 1;

                        foreach (var doc in documents)
                        {
                            string 指令代号 = doc.Contains("指令代号") ? doc["指令代号"].AsString : string.Empty;
                            string 指令名称 = doc.Contains("指令名称") ? doc["指令名称"].AsString : string.Empty;
                            string 指令类型 = doc.Contains("指令类型") ? doc["指令类型"].AsString : string.Empty;
                            string 令后判断 = doc.Contains("令后判断") ? doc["令后判断"].AsString : string.Empty;
                            var 参数数组 = doc.Contains("指令参数") ? doc["指令参数"].AsBsonArray : new BsonArray();
                            bool isFirstParamRowForInstruction = true;

                            foreach (var 参数Item in 参数数组)
                            {
                                var 参数Doc = 参数Item.AsBsonDocument;
                                string 参数名称 = 参数Doc.Contains("名称") ? 参数Doc["名称"].ToString() : string.Empty;
                                string 字节数Str = string.Empty;
                                if (参数Doc.Contains("字节数"))
                                {
                                    try
                                    {
                                        var d = 参数Doc["字节数"].ToDouble();
                                        字节数Str = d % 1 == 0 ? ((long)d).ToString() : d.ToString();
                                    }
                                    catch { 字节数Str = 参数Doc["字节数"].ToString(); }
                                }
                                string 参数类型 = 参数Doc.Contains("参数类型") ? 参数Doc["参数类型"].ToString() : string.Empty;
                                string 公式 = 参数Doc.Contains("公式") ? 参数Doc["公式"].ToString() : string.Empty;
                                string 单位 = 参数Doc.Contains("单位") ? 参数Doc["单位"].ToString() : string.Empty;
                                string 上限 = 参数Doc.Contains("上限") ? 参数Doc["上限"].ToString() : string.Empty;
                                string 下限 = 参数Doc.Contains("下限") ? 参数Doc["下限"].ToString() : string.Empty;
                                var 数值数组 = 参数Doc.Contains("数值") ? 参数Doc["数值"].AsBsonArray : new BsonArray();
                                var 枚举后判数组 = 参数Doc.Contains("枚举后判") ? 参数Doc["枚举后判"].AsBsonArray : new BsonArray();

                                if (isFirstParamRowForInstruction)
                                {
                                    worksheet.Cells[row, COL_MARKER].Value = seq;
                                    worksheet.Cells[row, COL_CODE].Value = 指令代号;
                                    worksheet.Cells[row, COL_NAME].Value = 指令名称;
                                    worksheet.Cells[row, COL_TYPE].Value = 指令类型;
                                    worksheet.Cells[row, COL_JUDGE].Value = 令后判断;
                                    worksheet.Cells[row, COL_PARAM_NAME].Value = 参数名称;
                                    worksheet.Cells[row, COL_BYTE_LEN].Value = 字节数Str;
                                    worksheet.Cells[row, COL_PARAM_TYPE].Value = 参数类型;
                                    worksheet.Cells[row, COL_FORMULA].Value = 公式;
                                    if (数值数组.Count > 0) worksheet.Cells[row, COL_VALUE].Value = 数值数组[0].ToString();
                                    row++;
                                    isFirstParamRowForInstruction = false;
                                    seq++;
                                    for (int i = 1; i < 数值数组.Count; i++)
                                    {
                                        worksheet.Cells[row, COL_VALUE].Value = 数值数组[i].ToString();
                                        string enumJudge = (i < 枚举后判数组.Count) ? 枚举后判数组[i].ToString() : string.Empty;
                                        worksheet.Cells[row, COL_JUDGE].Value = enumJudge;
                                        row++;
                                    }
                                }
                                else
                                {
                                    worksheet.Cells[row, COL_PARAM_NAME].Value = 参数名称;
                                    worksheet.Cells[row, COL_BYTE_LEN].Value = 字节数Str;
                                    worksheet.Cells[row, COL_PARAM_TYPE].Value = 参数类型;
                                    worksheet.Cells[row, COL_FORMULA].Value = 公式;
                                    worksheet.Cells[row, COL_UNIT].Value = 单位;
                                    if (数值数组.Count > 0) worksheet.Cells[row, COL_VALUE].Value = 数值数组[0].ToString();
                                    if (枚举后判数组.Count > 0) worksheet.Cells[row, COL_JUDGE].Value = 枚举后判数组[0].ToString();
                                    else
                                    {
                                        worksheet.Cells[row, COL_UPPER].Value = 上限;
                                        worksheet.Cells[row, COL_LOWER].Value = 下限;
                                    }
                                    row++;
                                    for (int i = 1; i < 数值数组.Count; i++)
                                    {
                                        worksheet.Cells[row, COL_VALUE].Value = 数值数组[i].ToString();
                                        if (枚举后判数组.Count > 0)
                                        {
                                            string enumJudge = (i < 枚举后判数组.Count) ? 枚举后判数组[i].ToString() : string.Empty;
                                            worksheet.Cells[row, COL_JUDGE].Value = enumJudge;
                                        }
                                        row++;
                                    }
                                }
                            }
                            if (参数数组.Count == 0)
                            {
                                worksheet.Cells[row, COL_MARKER].Value = seq;
                                worksheet.Cells[row, COL_CODE].Value = 指令代号;
                                worksheet.Cells[row, COL_NAME].Value = 指令名称;
                                worksheet.Cells[row, COL_TYPE].Value = 指令类型;
                                worksheet.Cells[row, COL_JUDGE].Value = 令后判断;
                                row++;
                                seq++;
                            }
                        }
                        if (worksheet.Dimension != null)
                            worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();
                    }

                    // 自动保存到程序所在目录的"备份"文件夹
                    string exePath = AppDomain.CurrentDomain.BaseDirectory;
                    string backupFolder = Path.Combine(exePath, "备份");
                    
                    // 如果备份文件夹不存在，则创建
                    if (!Directory.Exists(backupFolder))
                    {
                        Directory.CreateDirectory(backupFolder);
                    }
                    
                    string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                    string backupPath = Path.Combine(backupFolder, $"方阵遥控备份_{timestamp}.xlsx");
                    package.SaveAs(new FileInfo(backupPath));
                    MessageBox.Show($"方阵遥控备份已保存至：\n{backupPath}", "备份成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"备份方阵遥控失败：{ex.Message}", "备份错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        /// <summary>
        /// 备份方阵遥测到Excel文件
        /// </summary>
        public static bool 备份方阵遥测(IMongoDatabase database)
        {
            try
            {
                ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
                using (var package = new ExcelPackage())
                {
                    var collectionNames = database.ListCollectionNames().ToList();
                    if (collectionNames.Count == 0)
                    {
                        MessageBox.Show("数据库为空，无需备份。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return true;
                    }

                    foreach (var collectionName in collectionNames)
                    {
                        var collection = database.GetCollection<BsonDocument>(collectionName);
                        var documents = collection.Find(new BsonDocument()).ToList();
                        var worksheet = package.Workbook.Worksheets.Add(collectionName);
                        worksheet.Cells[1, 1].Value = "东升宇航";
                        worksheet.Cells[2, 1].Value = "东升宇航";
                        worksheet.Cells[3, 1].Value = "东升宇航";
                        worksheet.Cells[4, 1].Value = "东升宇航";
                        worksheet.Cells[5, 2].Value = "遥测代号";
                        worksheet.Cells[5, 3].Value = "遥测名称";
                        worksheet.Cells[5, 4].Value = "数值类型";
                        worksheet.Cells[5, 5].Value = "转换公式";
                        worksheet.Cells[5, 7].Value = "上限";
                        worksheet.Cells[5, 8].Value = "下限";
                        worksheet.Cells[5, 9].Value = "上下限条件";
                        worksheet.Cells[5, 10].Value = "单位";
                        worksheet.Cells[5, 11].Value = "长度";
                        worksheet.Cells[5, 12].Value = "进制显示";

                        int row = 6;
                        foreach (var document in documents)
                        {
                            worksheet.Cells[row, 2].Value = document["遥测代号"].AsString;
                            worksheet.Cells[row, 3].Value = document["遥测名称"].AsString;
                            worksheet.Cells[row, 4].Value = document["数值类型"].AsString;
                            worksheet.Cells[row, 5].Value = document["转换公式"].AsString;
                            worksheet.Cells[row, 7].Value = document["上限"].AsString;
                            worksheet.Cells[row, 8].Value = document["下限"].AsString;
                            worksheet.Cells[row, 9].Value = document["上下限条件"].AsString;
                            worksheet.Cells[row, 10].Value = document["单位"].AsString;
                            worksheet.Cells[row, 11].Value = document["长度"].AsString;
                            worksheet.Cells[row, 12].Value = document["进制显示"].AsString;
                            row++;
                        }
                    }

                    // 自动保存到程序所在目录的"备份"文件夹
                    string exePath = AppDomain.CurrentDomain.BaseDirectory;
                    string backupFolder = Path.Combine(exePath, "备份");
                    
                    // 如果备份文件夹不存在，则创建
                    if (!Directory.Exists(backupFolder))
                    {
                        Directory.CreateDirectory(backupFolder);
                    }
                    
                    string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                    string backupPath = Path.Combine(backupFolder, $"方阵遥测备份_{timestamp}.xlsx");
                    package.SaveAs(new FileInfo(backupPath));
                    MessageBox.Show($"方阵遥测备份已保存至：\n{backupPath}", "备份成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"备份方阵遥测失败：{ex.Message}", "备份错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }
    }
}
