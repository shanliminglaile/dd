using Microsoft.VisualBasic;
using MongoDB.Bson;
using MongoDB.Bson.IO;
using MongoDB.Bson.Serialization;
using MongoDB.Driver;
using OfficeOpenXml; // 确保已安装 EPPlus
using SharpCompress.Common;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Linq.Expressions;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using Button = System.Windows.Forms.Button;
using ComboBox = System.Windows.Forms.ComboBox;
using LicenseContext = OfficeOpenXml.LicenseContext;
using TextBox = System.Windows.Forms.TextBox;

namespace 遥测遥控集合入库软件
{
    public partial class Form1 : Form
    {
        
        private ContextMenuStrip contextMenuStrip;
        private ToolStripMenuItem deleteMenuItem;
        private ToolStripMenuItem renameMenuItem;
        private readonly IMongoDatabase database遥控指令;
        private readonly IMongoDatabase database遥测;
        private readonly IMongoDatabase 方阵遥控;
        private readonly IMongoDatabase 方阵遥测;
        System.Windows.Forms.TreeView treeView1;
        System.Windows.Forms.TreeView treeView2;
        private static readonly CompareInfo ZhCompare = CultureInfo.GetCultureInfo("zh-CN").CompareInfo;
        private static int CompareChinese(string a, string b) => ZhCompare.Compare(a, b, CompareOptions.StringSort);

        // 备份数据库方法 - 在入库前自动调用对应的出库逻辑生成备份文件
       
        // Multi-select state for both TreeViews
        private readonly HashSet<TreeNode> selectedNodes1 = new HashSet<TreeNode>();
        private readonly HashSet<TreeNode> selectedNodes2 = new HashSet<TreeNode>();
        private TreeNode lastAnchorNode1 = null; // for Shift range selection
        private TreeNode lastAnchorNode2 = null;
        System.Windows.Forms.TreeView treeView3;
        System.Windows.Forms.TreeView treeView4;
        private readonly HashSet<TreeNode> selectedNodes3 = new HashSet<TreeNode>();
        private readonly HashSet<TreeNode> selectedNodes4 = new HashSet<TreeNode>();
        private TreeNode lastAnchorNode3 = null;
        private TreeNode lastAnchorNode4 = null;
        public Form1()
        {
            InitializeComponent();
            string defaultConnectionString = "mongodb://192.168.3.13:27017";
            string inputConnectionString = Interaction.InputBox("请输入 MongoDB 地址", "MongoDB 连接", defaultConnectionString);
            if (string.IsNullOrWhiteSpace(inputConnectionString)) inputConnectionString = defaultConnectionString;
            var client = new MongoClient(inputConnectionString);
            database遥控指令 = client.GetDatabase("遥控指令数据库");
            database遥测 = client.GetDatabase("遥测数据库");
            方阵遥控 = client.GetDatabase("方阵遥控数据库");
            方阵遥测= client.GetDatabase("方阵遥测数据库");
            treeView1 = new System.Windows.Forms.TreeView();
            treeView1.Dock = DockStyle.Fill;
            treeView1.NodeMouseDoubleClick += DocumentNode_DoubleClick;
            // Enable custom drawing and multi-select interactions
            treeView1.DrawMode = TreeViewDrawMode.OwnerDrawText;
            treeView1.HideSelection = false;
            treeView1.FullRowSelect = true;
            treeView1.DrawNode += TreeView_DrawNode;
            treeView1.NodeMouseClick += TreeView_NodeMouseClick;
            treeView1.BeforeSelect += (s, e) => { e.Cancel = true; }; // cancel default single selection
            treeView1.AllowDrop = true;
            treeView1.DragEnter += TreeView_DragEnter;
            treeView1.DragDrop += TreeView1_DragDrop;
          

            treeView2 = new System.Windows.Forms.TreeView();
            treeView2.Dock = DockStyle.Fill;
            treeView2.NodeMouseDoubleClick += DocumentNode_DoubleClick;
            treeView2.DrawMode = TreeViewDrawMode.OwnerDrawText;
            treeView2.HideSelection = false;
            treeView2.FullRowSelect = true;
            treeView2.DrawNode += TreeView_DrawNode;
            treeView2.NodeMouseClick += TreeView_NodeMouseClick;
            treeView2.BeforeSelect += (s, e) => { e.Cancel = true; };
            treeView2.AllowDrop = true;
            treeView2.DragEnter += TreeView_DragEnter;
            treeView2.DragDrop += TreeView2_DragDrop;
            // 在 Form1 构造函数中，treeView1、treeView2 初始化后添加
            treeView3 = new System.Windows.Forms.TreeView();
            treeView3.Dock = DockStyle.Fill;
            treeView3.NodeMouseDoubleClick += DocumentNode_DoubleClick;
            treeView3.DrawMode = TreeViewDrawMode.OwnerDrawText;
            treeView3.HideSelection = false;
            treeView3.FullRowSelect = true;
            treeView3.DrawNode += TreeView_DrawNode;
            treeView3.NodeMouseClick += TreeView_NodeMouseClick;
            treeView3.BeforeSelect += (s, e) => { e.Cancel = true; };
            treeView3.AllowDrop = true;
            treeView3.DragEnter += TreeView_DragEnter;
            treeView3.DragDrop += TreeView3_DragDrop;
       

            treeView4 = new System.Windows.Forms.TreeView();
            treeView4.Dock = DockStyle.Fill;
            treeView4.NodeMouseDoubleClick += DocumentNode_DoubleClick;
            treeView4.DrawMode = TreeViewDrawMode.OwnerDrawText;
            treeView4.HideSelection = false;
            treeView4.FullRowSelect = true;
            treeView4.DrawNode += TreeView_DrawNode;
            treeView4.NodeMouseClick += TreeView_NodeMouseClick;
            treeView4.BeforeSelect += (s, e) => { e.Cancel = true; };
            treeView4.AllowDrop = true;
            treeView4.DragEnter += TreeView_DragEnter;
            treeView4.DragDrop += TreeView4_DragDrop;
     

            contextMenuStrip = new ContextMenuStrip();
            deleteMenuItem = new ToolStripMenuItem("删除");
            renameMenuItem = new ToolStripMenuItem("重命名");

            deleteMenuItem.Click += DeleteMenuItem_Click;
            renameMenuItem.Click += RenameMenuItem_Click;

            contextMenuStrip.Items.AddRange(new ToolStripItem[] { deleteMenuItem, renameMenuItem });
            treeView1.ContextMenuStrip = contextMenuStrip;
            treeView3.ContextMenuStrip = contextMenuStrip;
            treeView2.ContextMenuStrip = contextMenuStrip;
            treeView4.ContextMenuStrip = contextMenuStrip;

            // 创建TableLayoutPanel
            // 修改 tableLayoutPanel 的行列数为4列2行

            // 创建按钮面板
            var buttonPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                AutoSize = true
            };

            // 添加按钮
            var btn遥控入库 = new Button { Text = "遥控集合入库" };
            btn遥控入库.Click += 遥控集合入库_Click;
            buttonPanel.Controls.Add(btn遥控入库);

            var btn遥控出库 = new Button { Text = "遥控集合出库" };
            btn遥控出库.Click += 遥控集合出库_Click;
            buttonPanel.Controls.Add(btn遥控出库);

            var btn遥测入库 = new Button { Text = "遥测集合入库" };
            btn遥测入库.Click += 遥测集合入库_Click;
            buttonPanel.Controls.Add(btn遥测入库);

            var btn遥测出库 = new Button { Text = "遥测集合出库" };
            btn遥测出库.Click += 遥测集合出库_Click;
            buttonPanel.Controls.Add(btn遥测出库);
            var btn方阵遥控入库 = new Button { Text = "方阵遥控入库" };
            btn方阵遥控入库.Click += 方阵遥控入库_Click;
            buttonPanel.Controls.Add(btn方阵遥控入库);

            var btn方阵遥控出库 = new Button { Text = "方阵遥控出库" };
            btn方阵遥控出库.Click += 方阵遥控出库_Click;
            buttonPanel.Controls.Add(btn方阵遥控出库);

            var btn方阵遥测入库 = new Button { Text = "方阵遥测入库" };
            btn方阵遥测入库.Click += 方阵遥测入库_Click;
            buttonPanel.Controls.Add(btn方阵遥测入库);

            var btn方阵遥测出库 = new Button { Text = "方阵遥测出库" };
            btn方阵遥测出库.Click += 方阵遥测出库_Click;
            buttonPanel.Controls.Add(btn方阵遥测出库);
            
            var btn刷新 = new Button { Text = "刷新" };
            btn刷新.Click += 刷新按钮_Click;
            buttonPanel.Controls.Add(btn刷新);
            var tableLayoutPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                RowCount = 2,
            };
            tableLayoutPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tableLayoutPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tableLayoutPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tableLayoutPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tableLayoutPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 50F)); // 按钮行
            tableLayoutPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100F)); // treeview行

            // 按钮面板横跨4列
            tableLayoutPanel.Controls.Add(buttonPanel, 0, 0);
            tableLayoutPanel.SetColumnSpan(buttonPanel, 4);

            // 添加四个 TreeView 到第二行
            tableLayoutPanel.Controls.Add(treeView1, 0, 1);
            tableLayoutPanel.Controls.Add(treeView2, 1, 1);
            tableLayoutPanel.Controls.Add(treeView3, 2, 1);
            tableLayoutPanel.Controls.Add(treeView4, 3, 1);
            // 添加到布局
            tableLayoutPanel.Controls.Add(buttonPanel, 0, 0);
            tableLayoutPanel.SetColumnSpan(buttonPanel, 2); // 按钮横跨两列
            tableLayoutPanel.Controls.Add(treeView1, 0, 1);
            tableLayoutPanel.Controls.Add(treeView2, 1, 1);

            // 清空原有控件并添加主布局
            this.Controls.Clear();
            this.Controls.Add(tableLayoutPanel);
            LoadDataToTreeView();
            LoadDataToTreeView2();
            LoadDataToTreeView3();
            LoadDataToTreeView4();
        }
        // 新增方阵遥测 TreeView 加载方法
        private void LoadDataToTreeView4()
        {
            treeView4.Nodes.Clear();
            selectedNodes4.Clear();
            var collectionNames = 方阵遥测.ListCollectionNames().ToList();
            collectionNames = collectionNames.OrderBy(n => n, Comparer<string>.Create(CompareChinese)).ToList();
            foreach (var collectionName in collectionNames)
            {
                var collection = 方阵遥测.GetCollection<BsonDocument>(collectionName);
                var documents = collection.Find(new BsonDocument()).ToList();

                var rootNode = new TreeNode(collectionName);
                var childNodes = new List<TreeNode>();
                foreach (var document in documents)
                {
                    var 遥测代号 = document.Contains("遥测代号") ? document["遥测代号"].AsString : "";
                    var 遥测名称 = document.Contains("遥测名称") ? document["遥测名称"].AsString : "";
                    var childNode = new TreeNode($"{遥测代号} - {遥测名称}")
                    {
                        Tag = document
                    };
                    childNodes.Add(childNode);
                }
                childNodes.Sort((x, y) => CompareChinese(x.Text, y.Text));
                rootNode.Nodes.AddRange(childNodes.ToArray());
                treeView4.Nodes.Add(rootNode);
            }
        }
        // 新增方阵遥控 TreeView 加载方法
        private void LoadDataToTreeView3()
        {
            treeView3.Nodes.Clear();
            selectedNodes3.Clear();
            var collectionNames = 方阵遥控.ListCollectionNames().ToList();
            collectionNames = collectionNames.OrderBy(n => n, Comparer<string>.Create(CompareChinese)).ToList();
            foreach (var collectionName in collectionNames)
            {
                var collection = 方阵遥控.GetCollection<BsonDocument>(collectionName);
                var documents = collection.Find(new BsonDocument()).ToList();

                var rootNode = new TreeNode(collectionName);
                var childNodes = new List<TreeNode>();
                foreach (var document in documents)
                {
                    var 指令代号 = document.Contains("指令代号") ? document["指令代号"].AsString : "";
                    var 指令名称 = document.Contains("指令名称") ? document["指令名称"].AsString : "";
                    var childNode = new TreeNode($"{指令代号} - {指令名称}")
                    {
                        Tag = document
                    };
                    childNodes.Add(childNode);
                }
                childNodes.Sort((x, y) => CompareChinese(x.Text, y.Text));
                rootNode.Nodes.AddRange(childNodes.ToArray());
                treeView3.Nodes.Add(rootNode);
            }
        }
        private void 方阵遥控入库_Click(object sender, EventArgs e)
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
            using (var openDialog = new OpenFileDialog
            {
                Title = "选择方阵遥控 Excel 文件",
                Filter = "Excel 文件 (*.xlsx)|*.xlsx",
                CheckFileExists = true,
                Multiselect = false
            })
            {
                if (openDialog.ShowDialog() != DialogResult.OK)
                    return;

                using (var package = new ExcelPackage(new FileInfo(openDialog.FileName)))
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
                                        continue; // 跳过已有的指令代号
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
                                    //var 字节数 = int.Parse(worksheet.Cells[row, 7 + 1].Text);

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
                            MessageBox.Show($"方阵遥控入库发生错误：工作表“{collectionName}”，指令代号“{指令代号}”，指令名称“{指令名称}”，行 {row}。错误信息：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }
                    }
                }
            }
            // 可选：刷新显示
            LoadDataToTreeView3();
        }
        private void 方阵遥测入库_Click(object sender, EventArgs e)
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

            // 先按照出库格式生成Excel模板
            using (var templatePackage = new ExcelPackage())
            {
                var collectionNames = 方阵遥测.ListCollectionNames().ToList();
                foreach (var collectionName in collectionNames)
                {
                    var collection = 方阵遥测.GetCollection<BsonDocument>(collectionName);
                    var documents = collection.Find(new BsonDocument()).ToList();
                    var worksheet = templatePackage.Workbook.Worksheets.Add(collectionName);

                    worksheet.Cells[1, 1].Value = "东升宇航";
                    worksheet.Cells[2, 1].Value = "东升宇航";
                    worksheet.Cells[3, 1].Value = "东升宇航";
                    worksheet.Cells[4, 1].Value = "东升宇航";
                    // 添加表头
                    worksheet.Cells[5, 1 + 1].Value = "遥测代号";
                    worksheet.Cells[5, 2 + 1].Value = "遥测名称";
                    worksheet.Cells[5, 3 + 1].Value = "数值类型";
                    worksheet.Cells[5, 4 + 1].Value = "转换公式";
                    worksheet.Cells[5, 6 + 1].Value = "上限";
                    worksheet.Cells[5, 7 + 1].Value = "下限";
                    worksheet.Cells[5, 8 + 1].Value = "上下限条件";
                    worksheet.Cells[5, 9 + 1].Value = "单位";
                    worksheet.Cells[5, 10 + 1].Value = "长度";
                    worksheet.Cells[5, 11 + 1].Value = "进制显示";

                    int row = 6;

                    foreach (var document in documents)
                    {
                        worksheet.Cells[row, 1 + 1].Value = document["遥测代号"].AsString;
                        worksheet.Cells[row, 2 + 1].Value = document["遥测名称"].AsString;
                        worksheet.Cells[row, 3 + 1].Value = document["数值类型"].AsString;
                        worksheet.Cells[row, 4 + 1].Value = document["转换公式"].AsString;
                        worksheet.Cells[row, 6 + 1].Value = document["上限"].AsString;
                        worksheet.Cells[row, 7 + 1].Value = document["下限"].AsString;
                        worksheet.Cells[row, 8 + 1].Value = document["上下限条件"].AsString;
                        worksheet.Cells[row, 9 + 1].Value = document["单位"].AsString;
                        worksheet.Cells[row, 10 + 1].Value = document["长度"].AsString;
                        worksheet.Cells[row, 11 + 1].Value = document["进制显示"].AsString;
                        row++;
                    }
                }

                // 保存模板 Excel 文件
                var templateSaveFileDialog = new SaveFileDialog
                {
                    Filter = "Excel 文件 (*.xlsx)|*.xlsx",
                    FileName = "方阵遥测模板.xlsx"
                };

                if (templateSaveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    templatePackage.SaveAs(new FileInfo(templateSaveFileDialog.FileName));
                    MessageBox.Show("方阵遥测模板已成功生成！", "模板生成成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    return; // 如果用户取消保存模板，退出入库流程
                }
            }

            using (var openDialog = new OpenFileDialog
            {
                Title = "选择方阵遥测 Excel 文件",
                Filter = "Excel 文件 (*.xlsx)|*.xlsx",
                CheckFileExists = true,
                Multiselect = false
            })
            {
                if (openDialog.ShowDialog() != DialogResult.OK)
                    return;

                using (var package = new ExcelPackage(new FileInfo(openDialog.FileName)))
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
            }
            // 可选：刷新显示
            LoadDataToTreeView4();
        }
        private void 方阵遥控出库_Click(object sender, EventArgs e)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            using (var package = new ExcelPackage())
            {
                var collectionNames = 方阵遥控.ListCollectionNames().ToList();
                foreach (var collectionName in collectionNames)
                {
                    var collection = 方阵遥控.GetCollection<BsonDocument>(collectionName);
                    var documents = collection.Find(new BsonDocument()).ToList();
                    var worksheet = package.Workbook.Worksheets.Add(collectionName);

                    // 列索引常量，对齐入库时读取的列号
                    const int COL_MARKER = 1;    // 指令起始标记（任意非空）
                    const int COL_CODE = 2;      // 指令代号
                    const int COL_NAME = 4;      // 指令名称
                    const int COL_TYPE = 6;      // 指令类型
                    const int COL_PARAM_NAME = 7; // 参数名称
                    const int COL_BYTE_LEN = 8;   // 字节数
                    const int COL_PARAM_TYPE = 9; // 参数类型
                    const int COL_VALUE = 10;     // 数值
                    const int COL_UNIT = 11;      // 单位
                    const int COL_JUDGE = 13;     // 令后判断 or 枚举后判
                    const int COL_FORMULA = 14;   // 公式
                    const int COL_UPPER = 15;     // 上限
                    const int COL_LOWER = 16;     // 下限

                    // 写表头（第4行），第5行开始为数据，匹配入库函数从第5行开始读取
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
                    int seq = 1; // 序号计数

                    foreach (var doc in documents)
                    {
                        // 基本字段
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

                            // 字节数导出为字符串（入库支持纯数字或 a/b 形式，这里用纯数字描述）
                            string 字节数Str = string.Empty;
                            if (参数Doc.Contains("字节数"))
                            {
                                try
                                {
                                    // 以不丢失精度的方式输出（尽量避免科学计数法）
                                    var d = 参数Doc["字节数"].ToDouble();
                                    字节数Str = d % 1 == 0 ? ((long)d).ToString() : d.ToString();
                                }
                                catch
                                {
                                    字节数Str = 参数Doc["字节数"].ToString();
                                }
                            }

                            string 参数类型 = 参数Doc.Contains("参数类型") ? 参数Doc["参数类型"].ToString() : string.Empty;
                            string 公式 = 参数Doc.Contains("公式") ? 参数Doc["公式"].ToString() : string.Empty;
                            string 单位 = 参数Doc.Contains("单位") ? 参数Doc["单位"].ToString() : string.Empty;
                            string 上限 = 参数Doc.Contains("上限") ? 参数Doc["上限"].ToString() : string.Empty;
                            string 下限 = 参数Doc.Contains("下限") ? 参数Doc["下限"].ToString() : string.Empty;

                            var 数值数组 = 参数Doc.Contains("数值") ? 参数Doc["数值"].AsBsonArray : new BsonArray();
                            var 枚举后判数组 = 参数Doc.Contains("枚举后判") ? 参数Doc["枚举后判"].AsBsonArray : new BsonArray();

                            // 写参数的首行
                            if (isFirstParamRowForInstruction)
                            {
                                worksheet.Cells[row, COL_MARKER].Value = seq; // 标记为新指令行
                                worksheet.Cells[row, COL_CODE].Value = 指令代号;
                                worksheet.Cells[row, COL_NAME].Value = 指令名称;
                                worksheet.Cells[row, COL_TYPE].Value = 指令类型;
                                worksheet.Cells[row, COL_JUDGE].Value = 令后判断; // 入库在首行读取令后判断

                                worksheet.Cells[row, COL_PARAM_NAME].Value = 参数名称;
                                worksheet.Cells[row, COL_BYTE_LEN].Value = 字节数Str;
                                worksheet.Cells[row, COL_PARAM_TYPE].Value = 参数类型;
                                worksheet.Cells[row, COL_FORMULA].Value = 公式;

                                // 首行（按入库逻辑）仅写一个数值
                                if (数值数组.Count > 0)
                                {
                                    worksheet.Cells[row, COL_VALUE].Value = 数值数组[0].ToString();
                                }

                                // 首参数行根据入库逻辑，不强制写单位/上下限（入库首分支不会读取这些列）

                                row++;
                                isFirstParamRowForInstruction = false;
                                seq++;

                                // 如果该参数还有更多数值，继续写同一参数的其余数值行（COL_PARAM_TYPE 需留空，COL_VALUE 非空）
                                for (int i = 1; i < 数值数组.Count; i++)
                                {
                                    worksheet.Cells[row, COL_VALUE].Value = 数值数组[i].ToString();
                                    // 对应的枚举后判写入同列；若不存在则留空或 "/"
                                    string enumJudge = (i < 枚举后判数组.Count) ? 枚举后判数组[i].ToString() : string.Empty;
                                    worksheet.Cells[row, COL_JUDGE].Value = enumJudge;
                                    row++;
                                }
                            }
                            else
                            {
                                // 新参数的首行（非首个参数）：入库逻辑走“新一条指令参数”分支
                                worksheet.Cells[row, COL_PARAM_NAME].Value = 参数名称;
                                worksheet.Cells[row, COL_BYTE_LEN].Value = 字节数Str;
                                worksheet.Cells[row, COL_PARAM_TYPE].Value = 参数类型;
                                worksheet.Cells[row, COL_FORMULA].Value = 公式;
                                worksheet.Cells[row, COL_UNIT].Value = 单位;

                                if (数值数组.Count > 0)
                                {
                                    worksheet.Cells[row, COL_VALUE].Value = 数值数组[0].ToString();
                                }

                                // 如果是枚举后判参数，则为首值设置对应的枚举后判
                                if (枚举后判数组.Count > 0)
                                {
                                    worksheet.Cells[row, COL_JUDGE].Value = 枚举后判数组[0].ToString();
                                }
                                else
                                {
                                    // 非枚举参数，支持上下限
                                    worksheet.Cells[row, COL_UPPER].Value = 上限;
                                    worksheet.Cells[row, COL_LOWER].Value = 下限;
                                }

                                row++;

                                // 写同一参数的其余数值行（COL_PARAM_TYPE 需留空，COL_VALUE 非空；若有枚举后判，同步写）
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

                        // 如果某条指令没有任何参数，仍然写一行以便入库识别（仅写指令基本信息）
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

                    // 简单自适应列宽
                    worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();
                }
                var saveFileDialog = new SaveFileDialog
                {
                    Filter = "Excel 文件 (*.xlsx)|*.xlsx",
                    FileName = "方阵遥控出库.xlsx"
                };
                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    package.SaveAs(new FileInfo(saveFileDialog.FileName));
                    MessageBox.Show("方阵遥控已成功导出！", "导出成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }
        private void 方阵遥测出库_Click(object sender, EventArgs e)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            using (var package = new ExcelPackage())
            {
                var collectionNames = 方阵遥测.ListCollectionNames().ToList();
                foreach (var collectionName in collectionNames)
                {
                    var collection = 方阵遥测.GetCollection<BsonDocument>(collectionName);
                    var documents = collection.Find(new BsonDocument()).ToList();
                    var worksheet = package.Workbook.Worksheets.Add(collectionName);
                    worksheet.Cells[1, 1].Value = "东升宇航";
                    worksheet.Cells[2, 1].Value = "东升宇航";
                    worksheet.Cells[3, 1].Value = "东升宇航";
                    worksheet.Cells[4, 1].Value = "东升宇航";
                    // 添加表头
                    worksheet.Cells[5, 1 + 1].Value = "遥测代号";
                    worksheet.Cells[5, 2 + 1].Value = "遥测名称";
                    worksheet.Cells[5, 3 + 1].Value = "数值类型";
                    worksheet.Cells[5, 4 + 1].Value = "转换公式";
                    worksheet.Cells[5, 6 + 1].Value = "上限";
                    worksheet.Cells[5, 7 + 1].Value = "下限";
                    worksheet.Cells[5, 8 + 1].Value = "上下限条件";
                    worksheet.Cells[5, 9 + 1].Value = "单位";
                    worksheet.Cells[5, 10 + 1].Value = "长度";
                    worksheet.Cells[5, 11 + 1].Value = "进制显示";

                    int row = 6;

                    foreach (var document in documents)
                    {
                        worksheet.Cells[row, 1 + 1].Value = document["遥测代号"].AsString;
                        worksheet.Cells[row, 2 + 1].Value = document["遥测名称"].AsString;
                        worksheet.Cells[row, 3 + 1].Value = document["数值类型"].AsString;
                        worksheet.Cells[row, 4 + 1].Value = document["转换公式"].AsString;
                        worksheet.Cells[row, 6 + 1].Value = document["上限"].AsString;
                        worksheet.Cells[row, 7 + 1].Value = document["下限"].AsString;
                        worksheet.Cells[row, 8 + 1].Value = document["上下限条件"].AsString;
                        worksheet.Cells[row, 9 + 1].Value = document["单位"].AsString;
                        worksheet.Cells[row, 10 + 1].Value = document["长度"].AsString;
                        worksheet.Cells[row, 11 + 1].Value = document["进制显示"].AsString;
                        row++;
                    }
                }
                var saveFileDialog = new SaveFileDialog
                {
                    Filter = "Excel 文件 (*.xlsx)|*.xlsx",
                    FileName = "方阵遥测出库.xlsx"
                };
                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    package.SaveAs(new FileInfo(saveFileDialog.FileName));
                    MessageBox.Show("方阵遥测已成功导出！", "导出成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }
        private void LoadDataToTreeView2()
        {
            treeView2.Nodes.Clear();
            selectedNodes2.Clear(); // reset selection when reloading
            var collectionNames = database遥测.ListCollectionNames().ToList();
            collectionNames = collectionNames.OrderBy(n => n, Comparer<string>.Create(CompareChinese)).ToList();
            foreach (var collectionName in collectionNames)
            {
                var collection = database遥测.GetCollection<BsonDocument>(collectionName);
                var documents = collection.Find(new BsonDocument()).ToList();

                var rootNode = new TreeNode(collectionName);
                var childNodes = new List<TreeNode>();
                foreach (var document in documents)
                {
                    var 遥测代号 = document.Contains("遥测代号") ? document["遥测代号"].AsString : "";
                    var 遥测名称 = document.Contains("遥测名称") ? document["遥测名称"].AsString : "";
                    var childNode = new TreeNode($"{遥测代号} - {遥测名称}")
                    {
                        Tag = document
                    };
                    childNodes.Add(childNode);
                }
                childNodes.Sort((x, y) => CompareChinese(x.Text, y.Text));
                rootNode.Nodes.AddRange(childNodes.ToArray());
                treeView2.Nodes.Add(rootNode);
            }
        }
        private void DeleteMenuItem_Click(object sender, EventArgs e)
        {
            // Determine which TreeView opened the context menu
            System.Windows.Forms.TreeView activeTreeView = null;
            if (sender is ToolStripMenuItem mi && mi.Owner is ContextMenuStrip cms && cms.SourceControl is System.Windows.Forms.TreeView srcTv)
            {
                activeTreeView = srcTv;
            }
            else
            {
                if (treeView1.Focused) activeTreeView = treeView1;
                else if (treeView2.Focused) activeTreeView = treeView2;
            }
            if (activeTreeView == null) return;

            var set = GetSelectionSet(activeTreeView);
            if (set.Count == 0 && activeTreeView.SelectedNode != null)
            {
                // Fallback: include the default SelectedNode if set is empty
                set.Add(activeTreeView.SelectedNode);
            }
            if (set.Count == 0) return;

            // Separate root collections and document nodes
            var rootCollections = set.Where(n => n.Parent == null && n.Tag == null).ToList();
            var documentNodes = set.Where(n => n.Tag is BsonDocument && n.Parent != null).ToList();

            if (rootCollections.Any())
            {
                string list = string.Join("\n", rootCollections.Select(n => "- " + n.Text));
                var result = MessageBox.Show($"确定要删除以下集合吗？此操作不可恢复！\n\n{list}", "确认删除", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (result == DialogResult.Yes)
                {
                    foreach (var node in rootCollections)
                    {
                        var collectionName = node.Text;
                       

                        if (activeTreeView == treeView1)
                        {
                            database遥控指令.DropCollection(collectionName);
                        }
                        else if (activeTreeView == treeView2)
                        {
                            database遥测.DropCollection(collectionName);
                        }
                        else if (activeTreeView == treeView3)
                        {
                            方阵遥控.DropCollection(collectionName);
                        }
                        else
                        {
                            方阵遥测.DropCollection(collectionName);
                        
                    }
                         
                        
                     
                           

                    }
                }
            }

            if (documentNodes.Any())
            {
                // Group by collection name
                var group = documentNodes.GroupBy(n => n.Parent.Text);
                foreach (var g in group)
                {
                    var ids = g.Select(n => ((BsonDocument)n.Tag)["_id"]).ToList();
                    var filter = Builders<BsonDocument>.Filter.In("_id", ids);
                    if (activeTreeView == treeView1)
                    {
                        var collection = database遥控指令.GetCollection<BsonDocument>(g.Key);
                        collection.DeleteMany(filter);
                    }
                    else
                    {
                        var collection = database遥测.GetCollection<BsonDocument>(g.Key);
                        collection.DeleteMany(filter);
                    }
                }
            }

            // Clear selection and refresh
            set.Clear();
            if (activeTreeView == treeView1)
                LoadDataToTreeView();
            else if (activeTreeView == treeView2)
                LoadDataToTreeView2();
           else if (activeTreeView == treeView3)
                LoadDataToTreeView3();
            else
                LoadDataToTreeView4();
        }

        private void RenameMenuItem_Click(object sender, EventArgs e)
        {
            // Determine which TreeView opened the context menu
            System.Windows.Forms.TreeView activeTreeView = null;
            if (sender is ToolStripMenuItem mi && mi.Owner is ContextMenuStrip cms && cms.SourceControl is System.Windows.Forms.TreeView srcTv)
            {
                activeTreeView = srcTv;
            }
            else
            {
                if (treeView1.Focused) activeTreeView = treeView1;
                else if (treeView2.Focused) activeTreeView = treeView2;
                else if (treeView3.Focused) activeTreeView = treeView3;
                else if (treeView4.Focused) activeTreeView = treeView4;
            }
            if (activeTreeView == null) return;

            // Determine target node to rename (only one)
            var set = GetSelectionSet(activeTreeView);
            TreeNode targetNode = null;
            if (set.Count > 1)
            {
                MessageBox.Show("一次只能重命名一个节点，请只选择一个节点。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            else if (set.Count == 1)
            {
                targetNode = set.First();
            }
            else if (activeTreeView.SelectedNode != null)
            {
                targetNode = activeTreeView.SelectedNode;
            }

            if (targetNode == null) return;

            // Root collection node rename
            if (targetNode.Parent == null && targetNode.Tag == null)
            {
                string oldName = targetNode.Text;
                string newName = Interaction.InputBox("请输入新的集合名称：", "重命名集合", oldName)?.Trim();
                if (string.IsNullOrEmpty(newName) || newName == oldName) return;

                try
                {
                    var db = database遥控指令;
                    if (activeTreeView == treeView1)
                    {
                         db = database遥控指令;
                    }
                    else if (activeTreeView == treeView2)
                    {
                         db = database遥测;
                    }
                    else if (activeTreeView == treeView3)
                    {
                         db = 方阵遥控;
                    }
                    else
                    {
                         db = 方阵遥测;


                    }


                        // Check conflict
                        var exists = db.ListCollectionNames().ToList().Any(n => n == newName);
                    if (exists)
                    {
                        MessageBox.Show($"已存在名为 '{newName}' 的集合，请更换名称。", "重命名失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    db.RenameCollection(oldName, newName);
                    
                    // 直接更新节点文本
                    targetNode.Text = newName;
                    activeTreeView.Invalidate(); // 触发重绘
                    MessageBox.Show("重命名成功！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"重命名集合失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            // Document node rename: change the display name field only
            else if (targetNode.Tag is BsonDocument doc && targetNode.Parent != null)
            {
                string collectionName = targetNode.Parent.Text;
                var id = doc.Contains("_id") ? doc["_id"] : BsonNull.Value;
                if (id == BsonNull.Value)
                {
                    MessageBox.Show("无法获取文档 _id，重命名取消。", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                if (activeTreeView == treeView1 || activeTreeView == treeView3)
                {
                    // 遥控指令或方阵遥控
                    string currentName = doc.Contains("指令名称") ? doc["指令名称"].AsString : string.Empty;
                    string newName = Interaction.InputBox("请输入新的指令名称：", "重命名", currentName)?.Trim();
                    if (string.IsNullOrEmpty(newName) || newName == currentName) return;

                    try
                    {
                        var db = activeTreeView == treeView1 ? database遥控指令 : 方阵遥控;
                        var collection = db.GetCollection<BsonDocument>(collectionName);
                        var filter = Builders<BsonDocument>.Filter.Eq("_id", id);
                        var update = Builders<BsonDocument>.Update.Set("指令名称", newName);
                        collection.UpdateOne(filter, update);
                        
                        // 更新节点文本和Tag中的数据
                        string 指令代号 = doc.Contains("指令代号") ? doc["指令代号"].AsString : string.Empty;
                        targetNode.Text = $"{指令代号} - {newName}";
                        doc["指令名称"] = newName;
                        activeTreeView.Invalidate(); // 触发重绘
                        
                        MessageBox.Show("重命名成功！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"重命名失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
                else if (activeTreeView == treeView2 || activeTreeView == treeView4)
                {
                    // 遥测或方阵遥测
                    string currentName = doc.Contains("遥测名称") ? doc["遥测名称"].AsString : string.Empty;
                    string newName = Interaction.InputBox("请输入新的遥测名称：", "重命名", currentName)?.Trim();
                    if (string.IsNullOrEmpty(newName) || newName == currentName) return;

                    try
                    {
                        var db = activeTreeView == treeView2 ? database遥测 : 方阵遥测;
                        var collection = db.GetCollection<BsonDocument>(collectionName);
                        var filter = Builders<BsonDocument>.Filter.Eq("_id", id);
                        var update = Builders<BsonDocument>.Update.Set("遥测名称", newName);
                        collection.UpdateOne(filter, update);
                        
                        // 更新节点文本和Tag中的数据
                        string 遥测代号 = doc.Contains("遥测代号") ? doc["遥测代号"].AsString : string.Empty;
                        targetNode.Text = $"{遥测代号} - {newName}";
                        doc["遥测名称"] = newName;
                        activeTreeView.Invalidate(); // 触发重绘
                        
                        MessageBox.Show("重命名成功！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"重命名失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
            }
            else
            {
                // Unsupported node type
                return;
            }
        }

        // 手动刷新按钮点击事件
        private void 刷新按钮_Click(object sender, EventArgs e)
        {
            LoadDataToTreeView();
            LoadDataToTreeView2();
            LoadDataToTreeView3();
            LoadDataToTreeView4();
            MessageBox.Show("所有树视图已刷新！", "刷新完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void LoadDataToTreeView()

        {
            treeView1.Nodes.Clear();
            selectedNodes1.Clear(); // reset selection when reloading
            var collectionNames = database遥控指令.ListCollectionNames().ToList();
            collectionNames = collectionNames.OrderBy(n => n, Comparer<string>.Create(CompareChinese)).ToList();
            foreach (var collectionName in collectionNames)
            {
                var collection = database遥控指令.GetCollection<BsonDocument>(collectionName);
                var documents = collection.Find(new BsonDocument()).ToList();

                var rootNode = new TreeNode(collectionName);
                var childNodes = new List<TreeNode>();
                foreach (var document in documents)
                {
                    var 指令代号 = document["指令代号"].AsString;
                    var 指令名称 = document["指令名称"].AsString;
                    var childNode = new TreeNode($"{指令代号} - {指令名称}")
                    {
                        Tag = document
                    };
                    childNodes.Add(childNode);
                }
                childNodes.Sort((x, y) => CompareChinese(x.Text, y.Text));
                rootNode.Nodes.AddRange(childNodes.ToArray());
                treeView1.Nodes.Add(rootNode);
            }
        }

        private void DocumentNode_DoubleClick(object sender, TreeNodeMouseClickEventArgs e)
        {
            if (e.Node?.Tag is not BsonDocument doc || e.Node.Parent == null)
            {
                return; // 仅处理二级文档节点
            }

            var tv = (System.Windows.Forms.TreeView)sender;
            var isLeft = tv == treeView1;
            var db = isLeft ? database遥控指令 : database遥测;
            string collectionName = e.Node.Parent.Text;

            // 使用 JSON 文本进行编辑
            var form = new Form
            {
                Text = $"编辑文档 - {collectionName}",
                Width = 900,
                Height = 700,
                StartPosition = FormStartPosition.CenterParent
            };

            var table = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2
            };
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
            table.RowStyles.Add(new RowStyle(SizeType.Absolute, 45f));

            var txt = new TextBox
            {
                Multiline = true,
                ScrollBars = ScrollBars.Both,
                WordWrap = false,
                Dock = DockStyle.Fill,
                Font = new Font("Consolas", 10f)
            };

            var json = doc.ToJson(new JsonWriterSettings { Indent = true });
            txt.Text = json;

            var btnPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft
            };

            var btnSave = new Button { Text = "保存", Width = 100, Height = 30, Margin = new Padding(8, 8, 8, 8) };
            var btnCancel = new Button { Text = "取消", Width = 100, Height = 30, Margin = new Padding(8, 8, 8, 8) };
            btnCancel.Click += (s, _) => form.Close();

            btnSave.Click += (s, _) =>
            {
                try
                {
                    var originalId = doc.Contains("_id") ? doc["_id"] : BsonNull.Value;
                    if (originalId == BsonNull.Value)
                    {
                        MessageBox.Show("无法获取文档 _id，保存取消。", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    // 解析编辑后的 JSON
                    BsonDocument editedDoc;
                    try
                    {
                        editedDoc = BsonSerializer.Deserialize<BsonDocument>(txt.Text);
                    }
                    catch (Exception parseEx)
                    {
                        MessageBox.Show($"JSON 解析失败：{parseEx.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }

                    // 强制保证 _id 不变
                    editedDoc["_id"] = originalId;

                    var collection = db.GetCollection<BsonDocument>(collectionName);
                    var filter = Builders<BsonDocument>.Filter.Eq("_id", originalId);
                    var result = collection.ReplaceOne(filter, editedDoc);

                    if (result.MatchedCount == 0)
                    {
                        MessageBox.Show("未找到要更新的文档，可能已被删除。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }

                    // 刷新对应树
                    //if (isLeft) LoadDataToTreeView(); else LoadDataToTreeView2();
                    form.Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"保存失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            };

            btnPanel.Controls.AddRange(new Control[] { btnSave, btnCancel });
            table.Controls.Add(txt, 0, 0);
            table.Controls.Add(btnPanel, 0, 1);
            form.Controls.Add(table);
            form.ShowDialog(this);
        }

        private void 遥控集合入库_Click(object sender, EventArgs e)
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

            using (var openDialog = new OpenFileDialog
            {
                Title = "选择遥控集合 Excel 文件",
                Filter = "Excel 文件 (*.xlsx)|*.xlsx",
                CheckFileExists = true,
                Multiselect = false
            })
            {
                if (openDialog.ShowDialog() != DialogResult.OK)
                {
                    return;
                }

                using (var package = new ExcelPackage(new FileInfo(openDialog.FileName)))
                {
                    for (int i = 0; i < package.Workbook.Worksheets.Count; i++)
                    {
                        var worksheet = package.Workbook.Worksheets[i];
                        var collectionName = worksheet.Name;
                        var collection = database遥控指令.GetCollection<BsonDocument>(collectionName);
                        int rowCount = worksheet.Dimension.Rows;
                        var document = new BsonDocument
                        { };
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
                                        continue; // 跳过已有的指令代号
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
                                    //var 字节数 = int.Parse(worksheet.Cells[row, 7 + 1].Text);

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
                            MessageBox.Show($"遥控集合入库发生错误：工作表“{collectionName}”，指令代号“{指令代号}”，指令名称“{指令名称}”，行 {row}。错误信息：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }
                    }
                }
                LoadDataToTreeView();
            }
        }

        private void 遥测集合入库_Click(object sender, EventArgs e)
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

            using (var openDialog = new OpenFileDialog
            {
                Title = "选择遥测集合 Excel 文件",
                Filter = "Excel 文件 (*.xlsx)|*.xlsx",
                CheckFileExists = true,
                Multiselect = false
            })
            {
                if (openDialog.ShowDialog() != DialogResult.OK)
                {
                    return;
                }

                using (var package = new ExcelPackage(new FileInfo(openDialog.FileName)))
                {
                    for (int i = 0; i < package.Workbook.Worksheets.Count; i++)
                    {
                        var worksheet = package.Workbook.Worksheets[i];
                        var collectionName = worksheet.Name;
                        var collection = database遥测.GetCollection<BsonDocument>(collectionName);
                        int rowCount = worksheet.Dimension.Rows;
                        var document = new BsonDocument
                        { };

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
            }
            LoadDataToTreeView2();
        }

        private void 遥控集合出库_Click(object sender, EventArgs e)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            using (var package = new ExcelPackage())
            {
                var collectionNames = database遥控指令.ListCollectionNames().ToList();
                foreach (var collectionName in collectionNames)
                {
                    var collection = database遥控指令.GetCollection<BsonDocument>(collectionName);
                    var documents = collection.Find(new BsonDocument()).ToList();
                    var worksheet = package.Workbook.Worksheets.Add(collectionName);

                    // 列索引常量，对齐入库时读取的列号
                    const int COL_MARKER = 1;    // 指令起始标记（任意非空）
                    const int COL_CODE = 2;      // 指令代号
                    const int COL_NAME = 4;      // 指令名称
                    const int COL_TYPE = 6;      // 指令类型
                    const int COL_PARAM_NAME = 7; // 参数名称
                    const int COL_BYTE_LEN = 8;   // 字节数
                    const int COL_PARAM_TYPE = 9; // 参数类型
                    const int COL_VALUE = 10;     // 数值
                    const int COL_UNIT = 11;      // 单位
                    const int COL_JUDGE = 13;     // 令后判断 or 枚举后判
                    const int COL_FORMULA = 14;   // 公式
                    const int COL_UPPER = 15;     // 上限
                    const int COL_LOWER = 16;     // 下限

                    // 写表头（第4行），第5行开始为数据，匹配入库函数从第5行开始读取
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
                    int seq = 1; // 序号计数

                    foreach (var doc in documents)
                    {
                        // 基本字段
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

                            // 字节数导出为字符串（入库支持纯数字或 a/b 形式，这里用纯数字描述）
                            string 字节数Str = string.Empty;
                            if (参数Doc.Contains("字节数"))
                            {
                                try
                                {
                                    // 以不丢失精度的方式输出（尽量避免科学计数法）
                                    var d = 参数Doc["字节数"].ToDouble();
                                    字节数Str = d % 1 == 0 ? ((long)d).ToString() : d.ToString();
                                }
                                catch
                                {
                                    字节数Str = 参数Doc["字节数"].ToString();
                                }
                            }

                            string 参数类型 = 参数Doc.Contains("参数类型") ? 参数Doc["参数类型"].ToString() : string.Empty;
                            string 公式 = 参数Doc.Contains("公式") ? 参数Doc["公式"].ToString() : string.Empty;
                            string 单位 = 参数Doc.Contains("单位") ? 参数Doc["单位"].ToString() : string.Empty;
                            string 上限 = 参数Doc.Contains("上限") ? 参数Doc["上限"].ToString() : string.Empty;
                            string 下限 = 参数Doc.Contains("下限") ? 参数Doc["下限"].ToString() : string.Empty;

                            var 数值数组 = 参数Doc.Contains("数值") ? 参数Doc["数值"].AsBsonArray : new BsonArray();
                            var 枚举后判数组 = 参数Doc.Contains("枚举后判") ? 参数Doc["枚举后判"].AsBsonArray : new BsonArray();

                            // 写参数的首行
                            if (isFirstParamRowForInstruction)
                            {
                                worksheet.Cells[row, COL_MARKER].Value = seq; // 标记为新指令行
                                worksheet.Cells[row, COL_CODE].Value = 指令代号;
                                worksheet.Cells[row, COL_NAME].Value = 指令名称;
                                worksheet.Cells[row, COL_TYPE].Value = 指令类型;
                                worksheet.Cells[row, COL_JUDGE].Value = 令后判断; // 入库在首行读取令后判断

                                worksheet.Cells[row, COL_PARAM_NAME].Value = 参数名称;
                                worksheet.Cells[row, COL_BYTE_LEN].Value = 字节数Str;
                                worksheet.Cells[row, COL_PARAM_TYPE].Value = 参数类型;
                                worksheet.Cells[row, COL_FORMULA].Value = 公式;

                                // 首行（按入库逻辑）仅写一个数值
                                if (数值数组.Count > 0)
                                {
                                    worksheet.Cells[row, COL_VALUE].Value = 数值数组[0].ToString();
                                }

                                // 首参数行根据入库逻辑，不强制写单位/上下限（入库首分支不会读取这些列）

                                row++;
                                isFirstParamRowForInstruction = false;
                                seq++;

                                // 如果该参数还有更多数值，继续写同一参数的其余数值行（COL_PARAM_TYPE 需留空，COL_VALUE 非空）
                                for (int i = 1; i < 数值数组.Count; i++)
                                {
                                    worksheet.Cells[row, COL_VALUE].Value = 数值数组[i].ToString();
                                    // 对应的枚举后判写入同列；若不存在则留空或 "/"
                                    string enumJudge = (i < 枚举后判数组.Count) ? 枚举后判数组[i].ToString() : string.Empty;
                                    worksheet.Cells[row, COL_JUDGE].Value = enumJudge;
                                    row++;
                                }
                            }
                            else
                            {
                                // 新参数的首行（非首个参数）：入库逻辑走“新一条指令参数”分支
                                worksheet.Cells[row, COL_PARAM_NAME].Value = 参数名称;
                                worksheet.Cells[row, COL_BYTE_LEN].Value = 字节数Str;
                                worksheet.Cells[row, COL_PARAM_TYPE].Value = 参数类型;
                                worksheet.Cells[row, COL_FORMULA].Value = 公式;
                                worksheet.Cells[row, COL_UNIT].Value = 单位;

                                if (数值数组.Count > 0)
                                {
                                    worksheet.Cells[row, COL_VALUE].Value = 数值数组[0].ToString();
                                }

                                // 如果是枚举后判参数，则为首值设置对应的枚举后判
                                if (枚举后判数组.Count > 0)
                                {
                                    worksheet.Cells[row, COL_JUDGE].Value = 枚举后判数组[0].ToString();
                                }
                                else
                                {
                                    // 非枚举参数，支持上下限
                                    worksheet.Cells[row, COL_UPPER].Value = 上限;
                                    worksheet.Cells[row, COL_LOWER].Value = 下限;
                                }

                                row++;

                                // 写同一参数的其余数值行（COL_PARAM_TYPE 需留空，COL_VALUE 非空；若有枚举后判，同步写）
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

                        // 如果某条指令没有任何参数，仍然写一行以便入库识别（仅写指令基本信息）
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

                    // 简单自适应列宽
                    worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();
                }

                // 保存 Excel 文件
                var saveFileDialog = new SaveFileDialog
                {
                    Filter = "Excel 文件 (*.xlsx)|*.xlsx",
                    FileName = "遥控集合出库.xlsx"
                };

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    package.SaveAs(new FileInfo(saveFileDialog.FileName));
                    MessageBox.Show("遥控集合已成功导出！", "导出成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void 遥测集合出库_Click(object sender, EventArgs e)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

            using (var package = new ExcelPackage())
            {
                var collectionNames = database遥测.ListCollectionNames().ToList();

                foreach (var collectionName in collectionNames)
                {
                    var collection = database遥测.GetCollection<BsonDocument>(collectionName);
                    var documents = collection.Find(new BsonDocument()).ToList();

                    var worksheet = package.Workbook.Worksheets.Add(collectionName);
                    worksheet.Cells[1, 1].Value = "东升宇航";
                    worksheet.Cells[2, 1].Value = "东升宇航";
                    worksheet.Cells[3, 1].Value = "东升宇航";
                    worksheet.Cells[4, 1].Value = "东升宇航";
                    // 添加表头
                    worksheet.Cells[5, 1+1].Value = "遥测代号";
                    worksheet.Cells[5, 2+1].Value = "遥测名称";
                    worksheet.Cells[5, 3 + 1].Value = "数值类型";
                    worksheet.Cells[5, 4 + 1].Value = "转换公式";
                    worksheet.Cells[5, 6 + 1].Value = "上限";
                    worksheet.Cells[5, 7 + 1].Value = "下限";
                    worksheet.Cells[5, 8 + 1].Value = "上下限条件";
                    worksheet.Cells[5, 9 + 1].Value = "单位";
                    worksheet.Cells[5, 10 + 1].Value = "长度";
                    worksheet.Cells[5, 11 + 1].Value = "进制显示";

                    int row =6;

                    foreach (var document in documents)
                    {
                        worksheet.Cells[row, 1 + 1].Value = document["遥测代号"].AsString;
                        worksheet.Cells[row, 2 + 1].Value = document["遥测名称"].AsString;
                        worksheet.Cells[row, 3 + 1].Value = document["数值类型"].AsString;
                        worksheet.Cells[row, 4 + 1].Value = document["转换公式"].AsString;
                        worksheet.Cells[row, 6 + 1].Value = document["上限"].AsString;
                        worksheet.Cells[row, 7  + 1].Value = document["下限"].AsString;
                        worksheet.Cells[row, 8 + 1].Value = document["上下限条件"].AsString;
                        worksheet.Cells[row, 9 + 1].Value = document["单位"].AsString;
                        worksheet.Cells[row, 10 + 1].Value = document["长度"].AsString;
                        worksheet.Cells[row,11 + 1].Value = document["进制显示"].AsString;
                        row++;
                    }
                }

                // 保存 Excel 文件
                var saveFileDialog = new SaveFileDialog
                {
                    Filter = "Excel 文件 (*.xlsx)|*.xlsx",
                    FileName = "遥测集合出库.xlsx"
                };

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    package.SaveAs(new FileInfo(saveFileDialog.FileName));
                    MessageBox.Show("遥测集合已成功导出！", "导出成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }
        // Helper: get the multi-selected set for a given tree
        private HashSet<TreeNode> GetSelectionSet(System.Windows.Forms.TreeView tv)
        {
            return tv == treeView1 ? selectedNodes1 : selectedNodes2;
        }

        // Helper: set anchor for shift selection
        private void SetAnchorNode(System.Windows.Forms.TreeView tv, TreeNode node)
        {
            if (tv == treeView1) lastAnchorNode1 = node; else lastAnchorNode2 = node;
        }

        private TreeNode GetAnchorNode(System.Windows.Forms.TreeView tv)
        {
            return tv == treeView1 ? lastAnchorNode1 : lastAnchorNode2;
        }

        // Custom draw to highlight multi-selected nodes
        private void TreeView_DrawNode(object sender, DrawTreeNodeEventArgs e)
        {
            var tv = (System.Windows.Forms.TreeView)sender;
            var set = GetSelectionSet(tv);
            bool isSelected = set.Contains(e.Node);
            var backColor = isSelected ? SystemColors.Highlight : tv.BackColor;
            var foreColor = isSelected ? SystemColors.HighlightText : tv.ForeColor;

            using (var backBrush = new SolidBrush(backColor))
            using (var foreBrush = new SolidBrush(foreColor))
            {
                e.Graphics.FillRectangle(backBrush, e.Bounds);
                TextRenderer.DrawText(e.Graphics, e.Node.Text, tv.Font, e.Bounds, foreColor, TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
            }
        }

        // Handle Ctrl/Shift/Click multi-select
        private void TreeView_NodeMouseClick(object sender, TreeNodeMouseClickEventArgs e)
        {
            var tv = (System.Windows.Forms.TreeView)sender;
            var set = GetSelectionSet(tv);

            // Always focus the clicked TreeView so context menu knows the active one
            tv.Focus();

            // Only change selection on LEFT click. Right-click should not clear existing multi-selection.
            if (e.Button != MouseButtons.Left)
            {
                // If nothing is selected yet, select the node under cursor to provide context.
                if (set.Count == 0 && e.Node != null)
                {
                    set.Add(e.Node);
                    SetAnchorNode(tv, e.Node);
                    tv.Invalidate();
                }
                return;
            }

            bool ctrl = (ModifierKeys & Keys.Control) == Keys.Control;
            bool shift = (ModifierKeys & Keys.Shift) == Keys.Shift;

            if (!ctrl && !shift)
            {
                // Single selection: clear and set only this node
                set.Clear();
                set.Add(e.Node);
                SetAnchorNode(tv, e.Node);
            }
            else if (ctrl)
            {
                // Toggle selection state
                if (set.Contains(e.Node)) set.Remove(e.Node); else set.Add(e.Node);
                SetAnchorNode(tv, e.Node);
            }
            else if (shift)
            {
                // Range selection within the same level (siblings) for simplicity
                var anchor = GetAnchorNode(tv) ?? e.Node;
                if (anchor.Parent == e.Node.Parent)
                {
                    var siblings = anchor.Parent == null ? tv.Nodes.Cast<TreeNode>().ToList() : anchor.Parent.Nodes.Cast<TreeNode>().ToList();
                    int i1 = siblings.IndexOf(anchor);
                    int i2 = siblings.IndexOf(e.Node);
                    if (i1 > -1 && i2 > -1)
                    {
                        int start = Math.Min(i1, i2);
                        int end = Math.Max(i1, i2);
                        set.Clear();
                        for (int i = start; i <= end; i++) set.Add(siblings[i]);
                    }
                }
                else
                {
                    // Different levels: just select the clicked one additionally
                    set.Add(e.Node);
                }
            }

            tv.Invalidate();
        }

        // 通用DragEnter事件处理器 - 检查拖入的是否为Excel文件
        private void TreeView_DragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length == 1 && files[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                {
                    e.Effect = DragDropEffects.Copy;
                    return;
                }
            }
            e.Effect = DragDropEffects.None;
        }

        // TreeView1 (遥控指令) 拖放处理
        private void TreeView1_DragDrop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length == 1 && files[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                {
                    ProcessExcelImport遥控指令(files[0]);
                }
            }
        }

        // TreeView2 (遥测) 拖放处理
        private void TreeView2_DragDrop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length == 1 && files[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                {
                    ProcessExcelImport遥测(files[0]);
                }
            }
        }

        // TreeView3 (方阵遥控) 拖放处理
        private void TreeView3_DragDrop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length == 1 && files[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                {
                    ProcessExcelImport方阵遥控(files[0]);
                }
            }
        }

        // TreeView4 (方阵遥测) 拖放处理
        private void TreeView4_DragDrop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files.Length == 1 && files[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                {
                    ProcessExcelImport方阵遥测(files[0]);
                }
            }
        }
    }
}
