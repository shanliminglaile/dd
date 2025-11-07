using MongoDB.Bson;
using MongoDB.Driver;
using OfficeOpenXml;
using System;
using System.IO;
using System.Windows.Forms;

namespace 遥测遥控集合入库软件
{
    public partial class Form1
    {
        // 处理遥控指令Excel文件导入（供拖放使用）
        private void ProcessExcelImport遥控指令(string filePath)
        {
            // 创建并显示记录窗体
            var logForm = new ImportLogForm();
            logForm.Show();
            logForm.AddInfoLog("开始导入遥控指令...");

            // 入库前先备份数据库
            if (!BackupHelper.备份遥控集合(database遥控指令))
            {
                MessageBox.Show("备份取消，入库操作终止。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                logForm.Close();
                return;
            }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            try
            {
                using (var package = new ExcelPackage(new FileInfo(filePath)))
                {
                    for (int i = 0; i < package.Workbook.Worksheets.Count; i++)
                    {
                        var worksheet = package.Workbook.Worksheets[i];
                        var collectionName = worksheet.Name;
                        var collection = database遥控指令.GetCollection<BsonDocument>(collectionName);
                        int rowCount = worksheet.Dimension.Rows;
                        var document = new BsonDocument { };
                        var 指令参数矩阵 = new BsonArray();
                        string 指令代号 = "";
                        string 指令名称 = "";
                        string 令后判断 = "";
                        string 指令类型 = "";
                        int row = 5;
                        try
                        {
                            for (; row <= rowCount;)
                            {
                                if (worksheet.Cells[row, 1].Text != "")//新一条指令
                                {
                                    指令参数矩阵 = new BsonArray();
                                    指令代号 = worksheet.Cells[row, 2].Text;
                                    指令名称 = worksheet.Cells[row, 4].Text;
                                    令后判断 = worksheet.Cells[row, 13].Text;
                                    指令类型 = worksheet.Cells[row, 6].Text;
                                    var filter = Builders<BsonDocument>.Filter.Eq("指令代号", 指令代号);
                                    var existingDocument = collection.Find(filter).FirstOrDefault();
                                    if (existingDocument != null)
                                    {
                                        // 记录发现重复的指令代号
                                        logForm.AddDuplicateRecord(collectionName, "指令代号", 指令代号);
                                        
                                        row++;
                                        while (worksheet.Cells[row, 1].Text == "" && worksheet.Cells[row, 10].Text != "")
                                        {
                                            row++;
                                        }
                                        continue;
                                    }
                                    var 参数名称 = worksheet.Cells[row, 7].Text;
                                    var 字节数 = 0.0;
                                    if (worksheet.Cells[row, 7 + 1].Text.Contains("/"))
                                    {
                                        字节数 = double.Parse(worksheet.Cells[row, 7 + 1].Text.Split('/')[0]) / double.Parse(worksheet.Cells[row, 7 + 1].Text.Split('/')[1]);
                                    }
                                    else
                                    {
                                        字节数 = double.Parse(worksheet.Cells[row, 7 + 1].Text);
                                    }

                                    var 参数类型 = worksheet.Cells[row, 7 + 2].Text;
                                    var 数值 = worksheet.Cells[row, 7 + 3].Text;
                                    var 公式 = worksheet.Cells[row, 7 + 7].Text;
                                    var 数值矩阵 = new BsonArray();
                                    数值矩阵.Add(数值);
                                    var 指令参数 = new BsonDocument
                                    {
                                        { "名称", 参数名称 },
                                        { "字节数", 字节数 },
                                        { "参数类型", 参数类型 },
                                        { "公式", 公式 },
                                        { "数值", 数值矩阵 },
                                    };
                                    指令参数矩阵.Add(指令参数);
                                    row++;
                                }
                                else if (worksheet.Cells[row, 9].Text != "")//新一条指令参数
                                {
                                    var 枚举后判矩阵 = new BsonArray();
                                    var 参数名称 = worksheet.Cells[row, 7].Text;
                                    var 字节数 = 0.0;
                                    if (worksheet.Cells[row, 7 + 1].Text.Contains("/"))
                                    {
                                        字节数 = double.Parse(worksheet.Cells[row, 7 + 1].Text.Split('/')[0]) / double.Parse(worksheet.Cells[row, 7 + 1].Text.Split('/')[1]);
                                    }
                                    else
                                    {
                                        字节数 = double.Parse(worksheet.Cells[row, 7 + 1].Text);
                                    }

                                    var 参数类型 = worksheet.Cells[row, 7 + 2].Text;
                                    var 公式 = worksheet.Cells[row, 7 + 7].Text;
                                    var 数值矩阵 = new BsonArray();
                                    var 数值 = worksheet.Cells[row, 7 + 3].Text;
                                    var 枚举后判 = worksheet.Cells[row, 13].Text;
                                    var 上限 = worksheet.Cells[row, 7 + 8].Text;
                                    var 下限 = worksheet.Cells[row, 7 + 9].Text;
                                    var 单位 = worksheet.Cells[row, 7 + 4].Text;
                                    数值矩阵.Add(数值);
                                    枚举后判矩阵.Add(枚举后判);
                                    row++;

                                    while (worksheet.Cells[row, 9].Text == "" && worksheet.Cells[row, 10].Text != "")
                                    {
                                        数值 = worksheet.Cells[row, 7 + 3].Text;
                                        数值矩阵.Add(数值);
                                        枚举后判 = worksheet.Cells[row, 13].Text;
                                        row++;
                                        枚举后判矩阵.Add(枚举后判);
                                    }
                                    if (枚举后判矩阵[0] == "/" || 枚举后判矩阵[0] == "")
                                    {
                                        var 指令参数 = new BsonDocument
                                        {
                                            { "名称", 参数名称 },
                                            { "字节数", 字节数 },
                                            { "参数类型", 参数类型 },
                                            { "公式", 公式 },
                                            { "数值", 数值矩阵 },
                                            { "上限", 上限 },
                                            { "下限", 下限 },
                                            { "单位", 单位 },
                                        };
                                        指令参数矩阵.Add(指令参数);
                                    }
                                    else
                                    {
                                        var 指令参数 = new BsonDocument
                                        {
                                            { "名称", 参数名称 },
                                            { "字节数", 字节数 },
                                            { "参数类型", 参数类型 },
                                            { "枚举后判", 枚举后判矩阵 },
                                            { "公式", 公式 },
                                            { "数值", 数值矩阵 },
                                            { "单位", 单位 },
                                        };
                                        指令参数矩阵.Add(指令参数);
                                    }
                                }
                                if (worksheet.Cells[row, 1].Text != "")
                                {
                                    document = new BsonDocument
                                    {
                                        { "指令代号",指令代号 },
                                        { "指令名称", 指令名称 },
                                        { "指令参数", 指令参数矩阵 },
                                        { "指令类型", 指令类型 },
                                        { "令后判断", 令后判断 },
                                        { "地面延时", "2006-01-01 00:00:00 0" },
                                        { "星上延时", "2006-01-01 00:00:00 0" },
                                    };
                                    collection.InsertOne(document);
                                }

                                if (worksheet.Cells[row, 8].Text == "" && worksheet.Cells[row, 9].Text == "")
                                {
                                    document = new BsonDocument
                                    {
                                        { "指令代号",指令代号 },
                                        { "指令名称", 指令名称 },
                                        { "指令参数", 指令参数矩阵 },
                                        { "指令类型", 指令类型 },
                                        { "令后判断", 令后判断 },
                                        { "地面延时", "2006-01-01 00:00:00 0" },
                                        { "星上延时", "2006-01-01 00:00:00 0" },
                                    };
                                    collection.InsertOne(document);
                                    break;
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show($"遥控集合入库发生错误：工作表\"{collectionName}\"，指令代号\"{指令代号}\"，指令名称\"{指令名称}\"，行 {row}。错误信息：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }
                    }
                }
                LoadDataToTreeView();
                logForm.AddInfoLog("遥控指令导入完成！");
                MessageBox.Show("遥控指令导入成功！", "成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"导入失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // 处理遥测Excel文件导入（供拖放使用）
        private void ProcessExcelImport遥测(string filePath)
        {
            // 创建并显示记录窗体
            var logForm = new ImportLogForm();
            logForm.Show();
            logForm.AddInfoLog("开始导入遥测...");

            // 入库前先备份数据库
            if (!BackupHelper.备份遥测集合(database遥测))
            {
                MessageBox.Show("备份取消，入库操作终止。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                logForm.Close();
                return;
            }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            try
            {
                using (var package = new ExcelPackage(new FileInfo(filePath)))
                {
                    for (int i = 0; i < package.Workbook.Worksheets.Count; i++)
                    {
                        var worksheet = package.Workbook.Worksheets[i];
                        var collectionName = worksheet.Name;
                        var collection = database遥测.GetCollection<BsonDocument>(collectionName);
                        int rowCount = worksheet.Dimension.Rows;
                        var document = new BsonDocument { };

                        for (int row = 6; row <= rowCount; row++)
                        {
                            if (worksheet.Cells[row, 2].Text == "")
                            {
                                break;
                            }
                            string 遥测代号 = worksheet.Cells[row, 2].Text;
                            string 遥测名称 = worksheet.Cells[row, 3].Text;
                            string 数值类型 = worksheet.Cells[row, 4].Text;
                            string 转换公式 = worksheet.Cells[row, 5].Text;
                            string 上限 = worksheet.Cells[row, 7].Text;
                            string 下限 = worksheet.Cells[row, 8].Text;
                            string 上下限条件 = worksheet.Cells[row, 9].Text;
                            string 单位 = worksheet.Cells[row, 10].Text;
                            string 长度 = worksheet.Cells[row, 11].Text;
                            string 进制显示 = worksheet.Cells[row, 12].Text;
                            if (遥测代号 == "")
                                break;
                            var filter = Builders<BsonDocument>.Filter.Eq("遥测代号", 遥测代号);
                            var existingDocument = collection.Find(filter).FirstOrDefault();
                            if (existingDocument != null)
                            {
                                // 构建Excel中的文档用于比较
                                var excelDocument = new BsonDocument
                                {
                                    { "遥测代号", 遥测代号 },
                                    { "遥测名称", 遥测名称 },
                                    { "数值类型", 数值类型 },
                                    { "转换公式", 转换公式 },
                                    { "上限", 上限 },
                                    { "下限", 下限 },
                                    { "上下限条件", 上下限条件 },
                                    { "单位", 单位 },
                                    { "长度", 长度 },
                                    { "进制显示", 进制显示 },
                                };
                                
                                // 比较数据
                                var differences = DataComparer.Compare遥测Data(excelDocument, existingDocument);
                                
                                if (differences.Count == 0)
                                {
                                    // 完全相同
                                    logForm.AddDuplicateRecord(collectionName, "遥测代号", 遥测代号);
                                }
                                else
                                {
                                    // 有不一致，需要用户决定
                                    bool shouldReplace = false;
                                    logForm.AddConflictRecord(collectionName, "遥测代号", 遥测代号, differences, 
                                        excelDocument, existingDocument, (replace) => { shouldReplace = replace; });
                                    
                                    // 等待用户决定
                                    shouldReplace = logForm.WaitForDecision(collectionName, 遥测代号);
                                    
                                    if (shouldReplace)
                                    {
                                        // 替换数据库中的数据
                                        collection.ReplaceOne(filter, excelDocument);
                                        logForm.AddInfoLog($"已替换 {collectionName} 中的遥测代号: {遥测代号}");
                                    }
                                }
                                
                                continue;
                            }
                            document = new BsonDocument
                            {
                                { "遥测代号",遥测代号 },
                                { "遥测名称", 遥测名称 },
                                { "数值类型", 数值类型 },
                                { "转换公式", 转换公式 },
                                { "上限", 上限 },
                                { "下限", 下限 },
                                { "上下限条件", 上下限条件 },
                                { "单位", 单位 },
                                { "长度", 长度 },
                                { "进制显示", 进制显示 },
                            };
                            collection.InsertOne(document);
                        }
                    }
                }
                LoadDataToTreeView2();
                logForm.AddInfoLog("遥测导入完成！");
                MessageBox.Show("遥测数据导入成功！", "成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"导入失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // 处理方阵遥控Excel文件导入（供拖放使用）
        private void ProcessExcelImport方阵遥控(string filePath)
        {
            // 创建并显示记录窗体
            var logForm = new ImportLogForm();
            logForm.Show();
            logForm.AddInfoLog("开始导入方阵遥控...");

            // 入库前先备份数据库
            if (!BackupHelper.备份方阵遥控(方阵遥控))
            {
                MessageBox.Show("备份取消，入库操作终止。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                logForm.Close();
                return;
            }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            try
            {
                using (var package = new ExcelPackage(new FileInfo(filePath)))
                {
                    for (int i = 0; i < package.Workbook.Worksheets.Count; i++)
                    {
                        var worksheet = package.Workbook.Worksheets[i];
                        var collectionName = worksheet.Name;
                        var collection = 方阵遥控.GetCollection<BsonDocument>(collectionName);
                        int rowCount = worksheet.Dimension.Rows;
                        var document = new BsonDocument { };
                        var 指令参数矩阵 = new BsonArray();
                        string 指令代号 = "";
                        string 指令名称 = "";
                        string 令后判断 = "";
                        string 指令类型 = "";
                        int row = 5;
                        try
                        {
                            for (; row <= rowCount;)
                            {
                                if (worksheet.Cells[row, 1].Text != "")//新一条指令
                                {
                                    指令参数矩阵 = new BsonArray();
                                    指令代号 = worksheet.Cells[row, 2].Text;
                                    指令名称 = worksheet.Cells[row, 4].Text;
                                    令后判断 = worksheet.Cells[row, 13].Text;
                                    指令类型 = worksheet.Cells[row, 6].Text;
                                    var filter = Builders<BsonDocument>.Filter.Eq("指令代号", 指令代号);
                                    var existingDocument = collection.Find(filter).FirstOrDefault();
                                    if (existingDocument != null)
                                    {
                                        // 记录发现重复的指令代号
                                        logForm.AddDuplicateRecord(collectionName, "指令代号", 指令代号);
                                        
                                        row++;
                                        while (worksheet.Cells[row, 1].Text == "" && worksheet.Cells[row, 10].Text != "")
                                        {
                                            row++;
                                        }
                                        continue;
                                    }
                                    var 参数名称 = worksheet.Cells[row, 7].Text;
                                    var 字节数 = 0.0;
                                    if (worksheet.Cells[row, 7 + 1].Text.Contains("/"))
                                    {
                                        字节数 = double.Parse(worksheet.Cells[row, 7 + 1].Text.Split('/')[0]) / double.Parse(worksheet.Cells[row, 7 + 1].Text.Split('/')[1]);
                                    }
                                    else
                                    {
                                        字节数 = double.Parse(worksheet.Cells[row, 7 + 1].Text);
                                    }

                                    var 参数类型 = worksheet.Cells[row, 7 + 2].Text;
                                    var 数值 = worksheet.Cells[row, 7 + 3].Text;
                                    var 公式 = worksheet.Cells[row, 7 + 7].Text;
                                    var 数值矩阵 = new BsonArray();
                                    数值矩阵.Add(数值);
                                    var 指令参数 = new BsonDocument
                                    {
                                        { "名称", 参数名称 },
                                        { "字节数", 字节数 },
                                        { "参数类型", 参数类型 },
                                        { "公式", 公式 },
                                        { "数值", 数值矩阵 },
                                    };
                                    指令参数矩阵.Add(指令参数);
                                    row++;
                                }
                                else if (worksheet.Cells[row, 9].Text != "")//新一条指令参数
                                {
                                    var 枚举后判矩阵 = new BsonArray();
                                    var 参数名称 = worksheet.Cells[row, 7].Text;
                                    var 字节数 = 0.0;
                                    if (worksheet.Cells[row, 7 + 1].Text.Contains("/"))
                                    {
                                        字节数 = double.Parse(worksheet.Cells[row, 7 + 1].Text.Split('/')[0]) / double.Parse(worksheet.Cells[row, 7 + 1].Text.Split('/')[1]);
                                    }
                                    else
                                    {
                                        字节数 = double.Parse(worksheet.Cells[row, 7 + 1].Text);
                                    }

                                    var 参数类型 = worksheet.Cells[row, 7 + 2].Text;
                                    var 公式 = worksheet.Cells[row, 7 + 7].Text;
                                    var 数值矩阵 = new BsonArray();
                                    var 数值 = worksheet.Cells[row, 7 + 3].Text;
                                    var 枚举后判 = worksheet.Cells[row, 13].Text;
                                    var 上限 = worksheet.Cells[row, 7 + 8].Text;
                                    var 下限 = worksheet.Cells[row, 7 + 9].Text;
                                    var 单位 = worksheet.Cells[row, 7 + 4].Text;
                                    数值矩阵.Add(数值);
                                    枚举后判矩阵.Add(枚举后判);
                                    row++;

                                    while (worksheet.Cells[row, 9].Text == "" && worksheet.Cells[row, 10].Text != "")
                                    {
                                        数值 = worksheet.Cells[row, 7 + 3].Text;
                                        数值矩阵.Add(数值);
                                        枚举后判 = worksheet.Cells[row, 13].Text;
                                        row++;
                                        枚举后判矩阵.Add(枚举后判);
                                    }
                                    if (枚举后判矩阵[0] == "/" || 枚举后判矩阵[0] == "")
                                    {
                                        var 指令参数 = new BsonDocument
                                        {
                                            { "名称", 参数名称 },
                                            { "字节数", 字节数 },
                                            { "参数类型", 参数类型 },
                                            { "公式", 公式 },
                                            { "数值", 数值矩阵 },
                                            { "上限", 上限 },
                                            { "下限", 下限 },
                                            { "单位", 单位 },
                                        };
                                        指令参数矩阵.Add(指令参数);
                                    }
                                    else
                                    {
                                        var 指令参数 = new BsonDocument
                                        {
                                            { "名称", 参数名称 },
                                            { "字节数", 字节数 },
                                            { "参数类型", 参数类型 },
                                            { "枚举后判", 枚举后判矩阵 },
                                            { "公式", 公式 },
                                            { "数值", 数值矩阵 },
                                            { "单位", 单位 },
                                        };
                                        指令参数矩阵.Add(指令参数);
                                    }
                                }
                                if (worksheet.Cells[row, 1].Text != "" || row == rowCount + 1)
                                {
                                    document = new BsonDocument
                                    {
                                        { "指令代号",指令代号 },
                                        { "指令名称", 指令名称 },
                                        { "指令参数", 指令参数矩阵 },
                                        { "指令类型", 指令类型 },
                                        { "令后判断", 令后判断 },
                                        { "地面延时", "2006-01-01 00:00:00 0" },
                                        { "星上延时", "2006-01-01 00:00:00 0" },
                                    };
                                    collection.InsertOne(document);
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show($"方阵遥控入库发生错误：工作表\"{collectionName}\"，指令代号\"{指令代号}\"，指令名称\"{指令名称}\"，行 {row}。错误信息：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }
                    }
                }
                LoadDataToTreeView3();
                logForm.AddInfoLog("方阵遥控导入完成！");
                MessageBox.Show("方阵遥控导入成功！", "成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"导入失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // 处理方阵遥测Excel文件导入（供拖放使用）
        private void ProcessExcelImport方阵遥测(string filePath)
        {
            // 创建并显示记录窗体
            var logForm = new ImportLogForm();
            logForm.Show();
            logForm.AddInfoLog("开始导入方阵遥测...");

            // 入库前先备份数据库
            if (!BackupHelper.备份方阵遥测(方阵遥测))
            {
                MessageBox.Show("备份取消，入库操作终止。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                logForm.Close();
                return;
            }

            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            try
            {
                using (var package = new ExcelPackage(new FileInfo(filePath)))
                {
                    for (int i = 0; i < package.Workbook.Worksheets.Count; i++)
                    {
                        var worksheet = package.Workbook.Worksheets[i];
                        var collectionName = worksheet.Name;
                        var collection = 方阵遥测.GetCollection<BsonDocument>(collectionName);
                        int rowCount = worksheet.Dimension.Rows;
                        var document = new BsonDocument { };

                        for (int row = 6; row <= rowCount; row++)
                        {
                            string 遥测代号 = worksheet.Cells[row, 2].Text;
                            string 遥测名称 = worksheet.Cells[row, 3].Text;
                            string 数值类型 = worksheet.Cells[row, 4].Text;
                            string 转换公式 = worksheet.Cells[row, 5].Text;
                            string 上限 = worksheet.Cells[row, 7].Text;
                            string 下限 = worksheet.Cells[row, 8].Text;
                            string 上下限条件 = worksheet.Cells[row, 9].Text;
                            string 单位 = worksheet.Cells[row, 10].Text;
                            string 长度 = worksheet.Cells[row, 11].Text;
                            string 进制显示 = worksheet.Cells[row, 12].Text;
                            if (遥测代号 == "")
                                break;
                            var filter = Builders<BsonDocument>.Filter.Eq("遥测代号", 遥测代号);
                            var existingDocument = collection.Find(filter).FirstOrDefault();
                            if (existingDocument != null)
                            {
                                // 构建Excel中的文档用于比较
                                var excelDocument = new BsonDocument
                                {
                                    { "遥测代号", 遥测代号 },
                                    { "遥测名称", 遥测名称 },
                                    { "数值类型", 数值类型 },
                                    { "转换公式", 转换公式 },
                                    { "上限", 上限 },
                                    { "下限", 下限 },
                                    { "上下限条件", 上下限条件 },
                                    { "单位", 单位 },
                                    { "长度", 长度 },
                                    { "进制显示", 进制显示 },
                                };
                                
                                // 比较数据
                                var differences = DataComparer.Compare遥测Data(excelDocument, existingDocument);
                                
                                if (differences.Count == 0)
                                {
                                    // 完全相同
                                    logForm.AddDuplicateRecord(collectionName, "遥测代号", 遥测代号);
                                }
                                else
                                {
                                    // 有不一致，需要用户决定
                                    bool shouldReplace = false;
                                    logForm.AddConflictRecord(collectionName, "遥测代号", 遥测代号, differences, 
                                        excelDocument, existingDocument, (replace) => { shouldReplace = replace; });
                                    
                                    // 等待用户决定
                                    shouldReplace = logForm.WaitForDecision(collectionName, 遥测代号);
                                    
                                    if (shouldReplace)
                                    {
                                        // 替换数据库中的数据
                                        collection.ReplaceOne(filter, excelDocument);
                                        logForm.AddInfoLog($"已替换 {collectionName} 中的遥测代号: {遥测代号}");
                                    }
                                }
                                
                                continue;
                            }
                            document = new BsonDocument
                            {
                                { "遥测代号",遥测代号 },
                                { "遥测名称", 遥测名称 },
                                { "数值类型", 数值类型 },
                                { "转换公式", 转换公式 },
                                { "上限", 上限 },
                                { "下限", 下限 },
                                { "上下限条件", 上下限条件 },
                                { "单位", 单位 },
                                { "长度", 长度 },
                                { "进制显示", 进制显示 },
                            };
                            collection.InsertOne(document);
                        }
                    }
                }
                LoadDataToTreeView4();
                logForm.AddInfoLog("方阵遥测导入完成！");
                MessageBox.Show("方阵遥测导入成功！", "成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"导入失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
