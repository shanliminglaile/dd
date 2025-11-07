using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using MongoDB.Bson;

namespace 遥测遥控集合入库软件
{
    public class ImportLogForm : Form
    {
        private Panel mainPanel;
        private FlowLayoutPanel logPanel;
        private Dictionary<string, ConflictDecision> pendingDecisions = new Dictionary<string, ConflictDecision>();
        
        public ImportLogForm()
        {
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            this.Text = "导入记录窗体";
            this.Size = new Size(900, 600);
            this.StartPosition = FormStartPosition.CenterScreen;

            mainPanel = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Color.White
            };

            logPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoScroll = true,
                Padding = new Padding(10)
            };

            mainPanel.Controls.Add(logPanel);
            this.Controls.Add(mainPanel);
        }

        // 添加完全重复的记录
        public void AddDuplicateRecord(string worksheetName, string codeType, string code)
        {
            var logItem = new Panel
            {
                Width = logPanel.Width - 40,
                Height = 60,
                BorderStyle = BorderStyle.FixedSingle,
                Margin = new Padding(5),
                BackColor = Color.LightGreen
            };

            var label = new Label
            {
                Text = $"【完全重复】Worksheet: {worksheetName}, {codeType}: {code} - 数据与数据库完全一致",
                AutoSize = false,
                Width = logItem.Width - 20,
                Height = 50,
                Location = new Point(10, 5),
                Font = new Font("微软雅黑", 10)
            };

            logItem.Controls.Add(label);
            logPanel.Controls.Add(logItem);
            logPanel.ScrollControlIntoView(logItem);
        }

        // 添加不一致的记录，带按钮
        public void AddConflictRecord(string worksheetName, string codeType, string code, 
            List<string> differences, BsonDocument excelData, BsonDocument dbData, 
            Action<bool> onDecision)
        {
            var logItem = new Panel
            {
                Width = logPanel.Width - 40,
                AutoSize = true,
                MinimumSize = new Size(logPanel.Width - 40, 100),
                BorderStyle = BorderStyle.FixedSingle,
                Margin = new Padding(5),
                BackColor = Color.LightYellow
            };

            var contentPanel = new Panel
            {
                AutoSize = true,
                Width = logItem.Width - 20,
                Location = new Point(10, 10)
            };

            // 标题
            var titleLabel = new Label
            {
                Text = $"【数据不一致】Worksheet: {worksheetName}, {codeType}: {code}",
                AutoSize = false,
                Width = contentPanel.Width - 10,
                Height = 30,
                Location = new Point(0, 0),
                Font = new Font("微软雅黑", 10, FontStyle.Bold),
                ForeColor = Color.DarkRed
            };
            contentPanel.Controls.Add(titleLabel);

            // 不一致字段列表
            var diffText = new TextBox
            {
                Text = "不一致的字段：\r\n" + string.Join("\r\n", differences),
                Multiline = true,
                ReadOnly = true,
                Width = contentPanel.Width - 10,
                Height = Math.Min(150, differences.Count * 20 + 30),
                Location = new Point(0, 35),
                ScrollBars = ScrollBars.Vertical,
                Font = new Font("微软雅黑", 9)
            };
            contentPanel.Controls.Add(diffText);

            // 按钮面板
            var buttonPanel = new Panel
            {
                Width = contentPanel.Width - 10,
                Height = 40,
                Location = new Point(0, diffText.Bottom + 10)
            };

            var replaceButton = new Button
            {
                Text = "确认替代",
                Width = 100,
                Height = 35,
                Location = new Point(0, 0),
                BackColor = Color.FromArgb(0, 120, 215),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("微软雅黑", 9)
            };
            replaceButton.FlatAppearance.BorderSize = 0;

            var skipButton = new Button
            {
                Text = "不替代",
                Width = 100,
                Height = 35,
                Location = new Point(110, 0),
                BackColor = Color.Gray,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("微软雅黑", 9)
            };
            skipButton.FlatAppearance.BorderSize = 0;

            var statusLabel = new Label
            {
                Text = "等待决定...",
                AutoSize = true,
                Location = new Point(220, 10),
                Font = new Font("微软雅黑", 9),
                ForeColor = Color.Blue
            };

            string decisionKey = $"{worksheetName}_{code}";
            pendingDecisions[decisionKey] = new ConflictDecision { IsWaiting = true };

            replaceButton.Click += (s, e) =>
            {
                replaceButton.Enabled = false;
                skipButton.Enabled = false;
                statusLabel.Text = "已选择：替代";
                statusLabel.ForeColor = Color.Green;
                logItem.BackColor = Color.LightBlue;
                
                pendingDecisions[decisionKey] = new ConflictDecision { IsWaiting = false, ShouldReplace = true };
                onDecision?.Invoke(true);
            };

            skipButton.Click += (s, e) =>
            {
                replaceButton.Enabled = false;
                skipButton.Enabled = false;
                statusLabel.Text = "已选择：跳过";
                statusLabel.ForeColor = Color.Red;
                logItem.BackColor = Color.LightGray;
                
                pendingDecisions[decisionKey] = new ConflictDecision { IsWaiting = false, ShouldReplace = false };
                onDecision?.Invoke(false);
            };

            buttonPanel.Controls.Add(replaceButton);
            buttonPanel.Controls.Add(skipButton);
            buttonPanel.Controls.Add(statusLabel);
            contentPanel.Controls.Add(buttonPanel);

            contentPanel.Height = buttonPanel.Bottom + 10;
            logItem.Height = contentPanel.Height + 20;
            logItem.Controls.Add(contentPanel);

            logPanel.Controls.Add(logItem);
            logPanel.ScrollControlIntoView(logItem);
            Application.DoEvents(); // 确保UI更新
        }

        // 等待用户决定
        public bool WaitForDecision(string worksheetName, string code)
        {
            string decisionKey = $"{worksheetName}_{code}";
            
            // 等待用户做出决定
            while (pendingDecisions.ContainsKey(decisionKey) && pendingDecisions[decisionKey].IsWaiting)
            {
                Application.DoEvents();
                System.Threading.Thread.Sleep(100);
            }

            if (pendingDecisions.ContainsKey(decisionKey))
            {
                return pendingDecisions[decisionKey].ShouldReplace;
            }

            return false;
        }

        // 添加一般信息日志
        public void AddInfoLog(string message)
        {
            var logItem = new Panel
            {
                Width = logPanel.Width - 40,
                Height = 40,
                BorderStyle = BorderStyle.None,
                Margin = new Padding(5),
                BackColor = Color.WhiteSmoke
            };

            var label = new Label
            {
                Text = message,
                AutoSize = false,
                Width = logItem.Width - 20,
                Height = 30,
                Location = new Point(10, 5),
                Font = new Font("微软雅黑", 9)
            };

            logItem.Controls.Add(label);
            logPanel.Controls.Add(logItem);
        }

        private class ConflictDecision
        {
            public bool IsWaiting { get; set; }
            public bool ShouldReplace { get; set; }
        }
    }
}
