namespace SNBTransferTool.UI
{
    partial class MainForm
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(MainForm));
            SourceTenantGroupBox = new GroupBox();
            SourceTenantBearerTokenTextBox = new TextBox();
            SourceTenantBaseUrlTextBox = new TextBox();
            SourceTenantBearerTokenLabel = new Label();
            SourceTenantBaseUrlLabel = new Label();
            TargetTenantGroupBox = new GroupBox();
            chkAddHistory = new CheckBox();
            chkTrashRecreate = new CheckBox();
            chkSkipLinks = new CheckBox();
            chkOverwrite = new CheckBox();
            chkAddMissing = new CheckBox();
            chkCreateEmpty = new CheckBox();
            chkSkipCreate = new CheckBox();
            TemplateFieldsLabel = new Label();
            TargetTenantJournalTemplateTextBox = new TextBox();
            TargetTenantJournalTemplateLabel = new Label();
            TemplateFieldsDataGridView = new DataGridView();
            TemplateFieldNameColumn = new DataGridViewTextBoxColumn();
            TemplateFieldValueColumn = new DataGridViewComboBoxColumn();
            TargetTenantExperimentTemplateTextBox = new TextBox();
            TargetTenantExperimentTemplateLabel = new Label();
            TargetTenantBearerTokenTextBox = new TextBox();
            TargetTenantBaseUrlTextBox = new TextBox();
            TargetTenantBearerTokenLabel = new Label();
            TargetTenantBaseUrlLabel = new Label();
            ControlFileGroupBox = new GroupBox();
            BrowseControlFileButton = new Button();
            ControlFileTextBox = new TextBox();
            ControlFileLabel = new Label();
            LoggingGroupBox = new GroupBox();
            TransferProcessLogRichTextBox = new RichTextBox();
            TransferProcessButton = new Button();
            SNBTransferMainMenuStrip = new MenuStrip();
            FileToolStripMenuItem = new ToolStripMenuItem();
            ImportSettingsToolStripMenuItem = new ToolStripMenuItem();
            ExportSettingsToolStripMenuItem = new ToolStripMenuItem();
            toolStripSeparator1 = new ToolStripSeparator();
            ExitToolStripMenuItem = new ToolStripMenuItem();
            btnDelete = new Button();
            button1 = new Button();
            SourceTenantGroupBox.SuspendLayout();
            TargetTenantGroupBox.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)TemplateFieldsDataGridView).BeginInit();
            ControlFileGroupBox.SuspendLayout();
            LoggingGroupBox.SuspendLayout();
            SNBTransferMainMenuStrip.SuspendLayout();
            SuspendLayout();
            // 
            // SourceTenantGroupBox
            // 
            SourceTenantGroupBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            SourceTenantGroupBox.Controls.Add(SourceTenantBearerTokenTextBox);
            SourceTenantGroupBox.Controls.Add(SourceTenantBaseUrlTextBox);
            SourceTenantGroupBox.Controls.Add(SourceTenantBearerTokenLabel);
            SourceTenantGroupBox.Controls.Add(SourceTenantBaseUrlLabel);
            SourceTenantGroupBox.Location = new Point(14, 48);
            SourceTenantGroupBox.Margin = new Padding(3, 4, 3, 4);
            SourceTenantGroupBox.Name = "SourceTenantGroupBox";
            SourceTenantGroupBox.Padding = new Padding(3, 4, 3, 4);
            SourceTenantGroupBox.Size = new Size(960, 111);
            SourceTenantGroupBox.TabIndex = 0;
            SourceTenantGroupBox.TabStop = false;
            SourceTenantGroupBox.Text = "Source Tenant";
            // 
            // SourceTenantBearerTokenTextBox
            // 
            SourceTenantBearerTokenTextBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            SourceTenantBearerTokenTextBox.Location = new Point(152, 69);
            SourceTenantBearerTokenTextBox.Margin = new Padding(3, 4, 3, 4);
            SourceTenantBearerTokenTextBox.Name = "SourceTenantBearerTokenTextBox";
            SourceTenantBearerTokenTextBox.Size = new Size(801, 27);
            SourceTenantBearerTokenTextBox.TabIndex = 3;
            // 
            // SourceTenantBaseUrlTextBox
            // 
            SourceTenantBaseUrlTextBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            SourceTenantBaseUrlTextBox.Location = new Point(152, 31);
            SourceTenantBaseUrlTextBox.Margin = new Padding(3, 4, 3, 4);
            SourceTenantBaseUrlTextBox.Name = "SourceTenantBaseUrlTextBox";
            SourceTenantBaseUrlTextBox.Size = new Size(801, 27);
            SourceTenantBaseUrlTextBox.TabIndex = 2;
            // 
            // SourceTenantBearerTokenLabel
            // 
            SourceTenantBearerTokenLabel.AutoSize = true;
            SourceTenantBearerTokenLabel.Location = new Point(57, 73);
            SourceTenantBearerTokenLabel.Name = "SourceTenantBearerTokenLabel";
            SourceTenantBearerTokenLabel.Size = new Size(98, 20);
            SourceTenantBearerTokenLabel.TabIndex = 1;
            SourceTenantBearerTokenLabel.Text = "Bearer Token:";
            // 
            // SourceTenantBaseUrlLabel
            // 
            SourceTenantBaseUrlLabel.AutoSize = true;
            SourceTenantBaseUrlLabel.Location = new Point(86, 35);
            SourceTenantBaseUrlLabel.Name = "SourceTenantBaseUrlLabel";
            SourceTenantBaseUrlLabel.Size = new Size(66, 20);
            SourceTenantBaseUrlLabel.TabIndex = 0;
            SourceTenantBaseUrlLabel.Text = "Base Url:";
            // 
            // TargetTenantGroupBox
            // 
            TargetTenantGroupBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            TargetTenantGroupBox.Controls.Add(chkAddHistory);
            TargetTenantGroupBox.Controls.Add(chkTrashRecreate);
            TargetTenantGroupBox.Controls.Add(chkSkipLinks);
            TargetTenantGroupBox.Controls.Add(chkOverwrite);
            TargetTenantGroupBox.Controls.Add(chkAddMissing);
            TargetTenantGroupBox.Controls.Add(chkCreateEmpty);
            TargetTenantGroupBox.Controls.Add(chkSkipCreate);
            TargetTenantGroupBox.Controls.Add(TemplateFieldsLabel);
            TargetTenantGroupBox.Controls.Add(TargetTenantJournalTemplateTextBox);
            TargetTenantGroupBox.Controls.Add(TargetTenantJournalTemplateLabel);
            TargetTenantGroupBox.Controls.Add(TemplateFieldsDataGridView);
            TargetTenantGroupBox.Controls.Add(TargetTenantExperimentTemplateTextBox);
            TargetTenantGroupBox.Controls.Add(TargetTenantExperimentTemplateLabel);
            TargetTenantGroupBox.Controls.Add(TargetTenantBearerTokenTextBox);
            TargetTenantGroupBox.Controls.Add(TargetTenantBaseUrlTextBox);
            TargetTenantGroupBox.Controls.Add(TargetTenantBearerTokenLabel);
            TargetTenantGroupBox.Controls.Add(TargetTenantBaseUrlLabel);
            TargetTenantGroupBox.Location = new Point(14, 167);
            TargetTenantGroupBox.Margin = new Padding(3, 4, 3, 4);
            TargetTenantGroupBox.Name = "TargetTenantGroupBox";
            TargetTenantGroupBox.Padding = new Padding(3, 4, 3, 4);
            TargetTenantGroupBox.Size = new Size(960, 433);
            TargetTenantGroupBox.TabIndex = 1;
            TargetTenantGroupBox.TabStop = false;
            TargetTenantGroupBox.Text = "Target Tenant";
            // 
            // chkAddHistory
            // 
            chkAddHistory.AutoSize = true;
            chkAddHistory.Location = new Point(16, 242);
            chkAddHistory.Name = "chkAddHistory";
            chkAddHistory.Size = new Size(136, 24);
            chkAddHistory.TabIndex = 18;
            chkAddHistory.Text = "AddHistoryOnly";
            chkAddHistory.UseVisualStyleBackColor = true;
            // 
            // chkTrashRecreate
            // 
            chkTrashRecreate.AutoSize = true;
            chkTrashRecreate.Location = new Point(785, 196);
            chkTrashRecreate.Name = "chkTrashRecreate";
            chkTrashRecreate.Size = new Size(165, 24);
            chkTrashRecreate.TabIndex = 17;
            chkTrashRecreate.Text = "Trash AND ReCreate";
            chkTrashRecreate.UseVisualStyleBackColor = true;
            // 
            // chkSkipLinks
            // 
            chkSkipLinks.AutoSize = true;
            chkSkipLinks.Location = new Point(785, 242);
            chkSkipLinks.Name = "chkSkipLinks";
            chkSkipLinks.Size = new Size(91, 24);
            chkSkipLinks.TabIndex = 16;
            chkSkipLinks.Text = "SkipLinks";
            chkSkipLinks.UseVisualStyleBackColor = true;
            // 
            // chkOverwrite
            // 
            chkOverwrite.AutoSize = true;
            chkOverwrite.Location = new Point(536, 242);
            chkOverwrite.Name = "chkOverwrite";
            chkOverwrite.Size = new Size(180, 24);
            chkOverwrite.TabIndex = 15;
            chkOverwrite.Text = "Overwrite Experiments";
            chkOverwrite.UseVisualStyleBackColor = true;
            // 
            // chkAddMissing
            // 
            chkAddMissing.AutoSize = true;
            chkAddMissing.Location = new Point(536, 196);
            chkAddMissing.Name = "chkAddMissing";
            chkAddMissing.Size = new Size(167, 24);
            chkAddMissing.TabIndex = 14;
            chkAddMissing.Text = "Add Missing Objects";
            chkAddMissing.UseVisualStyleBackColor = true;
            chkAddMissing.CheckedChanged += chkAddMissing_CheckedChanged;
            // 
            // chkCreateEmpty
            // 
            chkCreateEmpty.AutoSize = true;
            chkCreateEmpty.Location = new Point(182, 196);
            chkCreateEmpty.Name = "chkCreateEmpty";
            chkCreateEmpty.Size = new Size(205, 24);
            chkCreateEmpty.TabIndex = 13;
            chkCreateEmpty.Text = "Create Empty Experiments";
            chkCreateEmpty.UseVisualStyleBackColor = true;
            // 
            // chkSkipCreate
            // 
            chkSkipCreate.AutoSize = true;
            chkSkipCreate.Location = new Point(182, 242);
            chkSkipCreate.Name = "chkSkipCreate";
            chkSkipCreate.Size = new Size(311, 24);
            chkSkipCreate.TabIndex = 12;
            chkSkipCreate.Text = "Skip Creation and Fill existing experiments";
            chkSkipCreate.UseVisualStyleBackColor = true;
            // 
            // TemplateFieldsLabel
            // 
            TemplateFieldsLabel.AutoSize = true;
            TemplateFieldsLabel.Location = new Point(30, 288);
            TemplateFieldsLabel.Name = "TemplateFieldsLabel";
            TemplateFieldsLabel.Size = new Size(116, 20);
            TemplateFieldsLabel.TabIndex = 11;
            TemplateFieldsLabel.Text = "Template Fields:";
            // 
            // TargetTenantJournalTemplateTextBox
            // 
            TargetTenantJournalTemplateTextBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            TargetTenantJournalTemplateTextBox.Location = new Point(152, 115);
            TargetTenantJournalTemplateTextBox.Margin = new Padding(3, 4, 3, 4);
            TargetTenantJournalTemplateTextBox.Name = "TargetTenantJournalTemplateTextBox";
            TargetTenantJournalTemplateTextBox.Size = new Size(801, 27);
            TargetTenantJournalTemplateTextBox.TabIndex = 10;
            TargetTenantJournalTemplateTextBox.Text = "DEFAULT_NOTEBOOK";
            // 
            // TargetTenantJournalTemplateLabel
            // 
            TargetTenantJournalTemplateLabel.AutoSize = true;
            TargetTenantJournalTemplateLabel.Location = new Point(32, 119);
            TargetTenantJournalTemplateLabel.Name = "TargetTenantJournalTemplateLabel";
            TargetTenantJournalTemplateLabel.Size = new Size(125, 20);
            TargetTenantJournalTemplateLabel.TabIndex = 9;
            TargetTenantJournalTemplateLabel.Text = "Journal Template:";
            // 
            // TemplateFieldsDataGridView
            // 
            TemplateFieldsDataGridView.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            TemplateFieldsDataGridView.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            TemplateFieldsDataGridView.Columns.AddRange(new DataGridViewColumn[] { TemplateFieldNameColumn, TemplateFieldValueColumn });
            TemplateFieldsDataGridView.Location = new Point(152, 288);
            TemplateFieldsDataGridView.Margin = new Padding(3, 4, 3, 4);
            TemplateFieldsDataGridView.Name = "TemplateFieldsDataGridView";
            TemplateFieldsDataGridView.RowHeadersWidth = 51;
            TemplateFieldsDataGridView.Size = new Size(801, 137);
            TemplateFieldsDataGridView.TabIndex = 8;
            TemplateFieldsDataGridView.CellValidating += ExperimentTemplateFieldsDataGridView_CellValidating;
            TemplateFieldsDataGridView.EditingControlShowing += ExperimentTemplateFieldsDataGridView_EditingControlShowing;
            // 
            // TemplateFieldNameColumn
            // 
            TemplateFieldNameColumn.AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
            TemplateFieldNameColumn.HeaderText = "Field Name";
            TemplateFieldNameColumn.MinimumWidth = 225;
            TemplateFieldNameColumn.Name = "TemplateFieldNameColumn";
            TemplateFieldNameColumn.Width = 225;
            // 
            // TemplateFieldValueColumn
            // 
            TemplateFieldValueColumn.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            TemplateFieldValueColumn.HeaderText = "Field Value";
            TemplateFieldValueColumn.Items.AddRange(new object[] { "%%source.createAt%%", "%%source.createdBy%%", "%%source.description%%", "%%source.editedBy%%", "%%source.name%%", "%%source.modifiedAt%%", "%%source.owner%%", "%%source.type%%", "%%source.journal%%", "%%source.fields.BU%%" });
            TemplateFieldValueColumn.MinimumWidth = 225;
            TemplateFieldValueColumn.Name = "TemplateFieldValueColumn";
            // 
            // TargetTenantExperimentTemplateTextBox
            // 
            TargetTenantExperimentTemplateTextBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            TargetTenantExperimentTemplateTextBox.Location = new Point(152, 153);
            TargetTenantExperimentTemplateTextBox.Margin = new Padding(3, 4, 3, 4);
            TargetTenantExperimentTemplateTextBox.Name = "TargetTenantExperimentTemplateTextBox";
            TargetTenantExperimentTemplateTextBox.Size = new Size(801, 27);
            TargetTenantExperimentTemplateTextBox.TabIndex = 7;
            TargetTenantExperimentTemplateTextBox.Text = "DEFAULT_EXPERIMENT";
            // 
            // TargetTenantExperimentTemplateLabel
            // 
            TargetTenantExperimentTemplateLabel.AutoSize = true;
            TargetTenantExperimentTemplateLabel.Location = new Point(7, 157);
            TargetTenantExperimentTemplateLabel.Name = "TargetTenantExperimentTemplateLabel";
            TargetTenantExperimentTemplateLabel.Size = new Size(153, 20);
            TargetTenantExperimentTemplateLabel.TabIndex = 5;
            TargetTenantExperimentTemplateLabel.Text = "Experiment Template:";
            // 
            // TargetTenantBearerTokenTextBox
            // 
            TargetTenantBearerTokenTextBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            TargetTenantBearerTokenTextBox.Location = new Point(152, 76);
            TargetTenantBearerTokenTextBox.Margin = new Padding(3, 4, 3, 4);
            TargetTenantBearerTokenTextBox.Name = "TargetTenantBearerTokenTextBox";
            TargetTenantBearerTokenTextBox.Size = new Size(801, 27);
            TargetTenantBearerTokenTextBox.TabIndex = 3;
            // 
            // TargetTenantBaseUrlTextBox
            // 
            TargetTenantBaseUrlTextBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            TargetTenantBaseUrlTextBox.Location = new Point(152, 37);
            TargetTenantBaseUrlTextBox.Margin = new Padding(3, 4, 3, 4);
            TargetTenantBaseUrlTextBox.Name = "TargetTenantBaseUrlTextBox";
            TargetTenantBaseUrlTextBox.Size = new Size(801, 27);
            TargetTenantBaseUrlTextBox.TabIndex = 2;
            // 
            // TargetTenantBearerTokenLabel
            // 
            TargetTenantBearerTokenLabel.AutoSize = true;
            TargetTenantBearerTokenLabel.Location = new Point(57, 80);
            TargetTenantBearerTokenLabel.Name = "TargetTenantBearerTokenLabel";
            TargetTenantBearerTokenLabel.Size = new Size(98, 20);
            TargetTenantBearerTokenLabel.TabIndex = 1;
            TargetTenantBearerTokenLabel.Text = "Bearer Token:";
            // 
            // TargetTenantBaseUrlLabel
            // 
            TargetTenantBaseUrlLabel.AutoSize = true;
            TargetTenantBaseUrlLabel.Location = new Point(86, 41);
            TargetTenantBaseUrlLabel.Name = "TargetTenantBaseUrlLabel";
            TargetTenantBaseUrlLabel.Size = new Size(66, 20);
            TargetTenantBaseUrlLabel.TabIndex = 0;
            TargetTenantBaseUrlLabel.Text = "Base Url:";
            // 
            // ControlFileGroupBox
            // 
            ControlFileGroupBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            ControlFileGroupBox.Controls.Add(BrowseControlFileButton);
            ControlFileGroupBox.Controls.Add(ControlFileTextBox);
            ControlFileGroupBox.Controls.Add(ControlFileLabel);
            ControlFileGroupBox.Location = new Point(14, 608);
            ControlFileGroupBox.Margin = new Padding(3, 4, 3, 4);
            ControlFileGroupBox.Name = "ControlFileGroupBox";
            ControlFileGroupBox.Padding = new Padding(3, 4, 3, 4);
            ControlFileGroupBox.Size = new Size(960, 95);
            ControlFileGroupBox.TabIndex = 1;
            ControlFileGroupBox.TabStop = false;
            ControlFileGroupBox.Text = "Control File";
            // 
            // BrowseControlFileButton
            // 
            BrowseControlFileButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            BrowseControlFileButton.Location = new Point(913, 33);
            BrowseControlFileButton.Margin = new Padding(3, 4, 3, 4);
            BrowseControlFileButton.Name = "BrowseControlFileButton";
            BrowseControlFileButton.Size = new Size(37, 31);
            BrowseControlFileButton.TabIndex = 2;
            BrowseControlFileButton.Text = "...";
            BrowseControlFileButton.UseVisualStyleBackColor = true;
            BrowseControlFileButton.Click += BrowseControlFileButton_Click;
            // 
            // ControlFileTextBox
            // 
            ControlFileTextBox.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            ControlFileTextBox.Location = new Point(152, 35);
            ControlFileTextBox.Margin = new Padding(3, 4, 3, 4);
            ControlFileTextBox.Name = "ControlFileTextBox";
            ControlFileTextBox.Size = new Size(754, 27);
            ControlFileTextBox.TabIndex = 1;
            // 
            // ControlFileLabel
            // 
            ControlFileLabel.AutoSize = true;
            ControlFileLabel.Location = new Point(79, 39);
            ControlFileLabel.Name = "ControlFileLabel";
            ControlFileLabel.Size = new Size(73, 20);
            ControlFileLabel.TabIndex = 0;
            ControlFileLabel.Text = "Excel File:";
            // 
            // LoggingGroupBox
            // 
            LoggingGroupBox.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            LoggingGroupBox.BackColor = SystemColors.Control;
            LoggingGroupBox.Controls.Add(TransferProcessLogRichTextBox);
            LoggingGroupBox.Location = new Point(14, 711);
            LoggingGroupBox.Margin = new Padding(3, 4, 3, 4);
            LoggingGroupBox.Name = "LoggingGroupBox";
            LoggingGroupBox.Padding = new Padding(3, 4, 3, 4);
            LoggingGroupBox.Size = new Size(960, 205);
            LoggingGroupBox.TabIndex = 2;
            LoggingGroupBox.TabStop = false;
            LoggingGroupBox.Text = "Logging";
            // 
            // TransferProcessLogRichTextBox
            // 
            TransferProcessLogRichTextBox.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            TransferProcessLogRichTextBox.Font = new Font("Courier New", 9F);
            TransferProcessLogRichTextBox.Location = new Point(7, 29);
            TransferProcessLogRichTextBox.Margin = new Padding(3, 4, 3, 4);
            TransferProcessLogRichTextBox.Name = "TransferProcessLogRichTextBox";
            TransferProcessLogRichTextBox.Size = new Size(946, 151);
            TransferProcessLogRichTextBox.TabIndex = 0;
            TransferProcessLogRichTextBox.Text = "";
            // 
            // TransferProcessButton
            // 
            TransferProcessButton.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            TransferProcessButton.Location = new Point(871, 933);
            TransferProcessButton.Margin = new Padding(3, 4, 3, 4);
            TransferProcessButton.Name = "TransferProcessButton";
            TransferProcessButton.Size = new Size(103, 31);
            TransferProcessButton.TabIndex = 3;
            TransferProcessButton.Text = "Start Process";
            TransferProcessButton.UseVisualStyleBackColor = true;
            TransferProcessButton.Click += TransferProcessButton_Click;
            // 
            // SNBTransferMainMenuStrip
            // 
            SNBTransferMainMenuStrip.ImageScalingSize = new Size(20, 20);
            SNBTransferMainMenuStrip.Items.AddRange(new ToolStripItem[] { FileToolStripMenuItem });
            SNBTransferMainMenuStrip.Location = new Point(0, 0);
            SNBTransferMainMenuStrip.Name = "SNBTransferMainMenuStrip";
            SNBTransferMainMenuStrip.Padding = new Padding(7, 3, 0, 3);
            SNBTransferMainMenuStrip.Size = new Size(987, 30);
            SNBTransferMainMenuStrip.TabIndex = 4;
            SNBTransferMainMenuStrip.Text = "File";
            // 
            // FileToolStripMenuItem
            // 
            FileToolStripMenuItem.DropDownItems.AddRange(new ToolStripItem[] { ImportSettingsToolStripMenuItem, ExportSettingsToolStripMenuItem, toolStripSeparator1, ExitToolStripMenuItem });
            FileToolStripMenuItem.Name = "FileToolStripMenuItem";
            FileToolStripMenuItem.Size = new Size(46, 24);
            FileToolStripMenuItem.Text = "File";
            // 
            // ImportSettingsToolStripMenuItem
            // 
            ImportSettingsToolStripMenuItem.Name = "ImportSettingsToolStripMenuItem";
            ImportSettingsToolStripMenuItem.Size = new Size(194, 26);
            ImportSettingsToolStripMenuItem.Text = "Import Settings";
            ImportSettingsToolStripMenuItem.Click += ImportSettingsToolStripMenuItem_Click;
            // 
            // ExportSettingsToolStripMenuItem
            // 
            ExportSettingsToolStripMenuItem.Name = "ExportSettingsToolStripMenuItem";
            ExportSettingsToolStripMenuItem.Size = new Size(194, 26);
            ExportSettingsToolStripMenuItem.Text = "Export Settings";
            ExportSettingsToolStripMenuItem.Click += ExportSettingsToolStripMenuItem_Click;
            // 
            // toolStripSeparator1
            // 
            toolStripSeparator1.Name = "toolStripSeparator1";
            toolStripSeparator1.Size = new Size(191, 6);
            // 
            // ExitToolStripMenuItem
            // 
            ExitToolStripMenuItem.Name = "ExitToolStripMenuItem";
            ExitToolStripMenuItem.Size = new Size(194, 26);
            ExitToolStripMenuItem.Text = "Exit";
            ExitToolStripMenuItem.Click += ExitToolStripMenuItem_Click;
            // 
            // btnDelete
            // 
            btnDelete.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnDelete.Location = new Point(21, 951);
            btnDelete.Margin = new Padding(3, 4, 3, 4);
            btnDelete.Name = "btnDelete";
            btnDelete.Size = new Size(145, 31);
            btnDelete.TabIndex = 5;
            btnDelete.Text = "Delete Tasks Exps";
            btnDelete.UseVisualStyleBackColor = true;
            btnDelete.Click += btnDelete_Click;
            // 
            // button1
            // 
            button1.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            button1.Location = new Point(15, 1036);
            button1.Margin = new Padding(3, 4, 3, 4);
            button1.Name = "button1";
            button1.Size = new Size(324, 31);
            button1.TabIndex = 6;
            button1.Text = "Update Properties and Link";
            button1.UseVisualStyleBackColor = true;
            button1.Click += btnUpdateLinks_Click;
            // 
            // MainForm
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(987, 1080);
            Controls.Add(button1);
            Controls.Add(btnDelete);
            Controls.Add(TargetTenantGroupBox);
            Controls.Add(SourceTenantGroupBox);
            Controls.Add(TransferProcessButton);
            Controls.Add(LoggingGroupBox);
            Controls.Add(ControlFileGroupBox);
            Controls.Add(SNBTransferMainMenuStrip);
            Icon = (Icon)resources.GetObject("$this.Icon");
            Margin = new Padding(3, 4, 3, 4);
            Name = "MainForm";
            StartPosition = FormStartPosition.CenterScreen;
            Text = "SNB Transfer Tool";
            Load += MainForm_Load;
            SourceTenantGroupBox.ResumeLayout(false);
            SourceTenantGroupBox.PerformLayout();
            TargetTenantGroupBox.ResumeLayout(false);
            TargetTenantGroupBox.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)TemplateFieldsDataGridView).EndInit();
            ControlFileGroupBox.ResumeLayout(false);
            ControlFileGroupBox.PerformLayout();
            LoggingGroupBox.ResumeLayout(false);
            SNBTransferMainMenuStrip.ResumeLayout(false);
            SNBTransferMainMenuStrip.PerformLayout();
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion
        private GroupBox SourceTenantGroupBox;
        private GroupBox TargetTenantGroupBox;
        private TextBox SourceTenantBearerTokenTextBox;
        private TextBox SourceTenantBaseUrlTextBox;
        private Label SourceTenantBearerTokenLabel;
        private Label SourceTenantBaseUrlLabel;
        private TextBox TargetTenantBearerTokenTextBox;
        private TextBox TargetTenantBaseUrlTextBox;
        private Label TargetTenantBearerTokenLabel;
        private Label TargetTenantBaseUrlLabel;
        private GroupBox ControlFileGroupBox;
        private Button BrowseControlFileButton;
        private TextBox ControlFileTextBox;
        private Label ControlFileLabel;
        private GroupBox LoggingGroupBox;
        private Button TransferProcessButton;
        private RichTextBox TransferProcessLogRichTextBox;
        private TextBox TargetTenantExperimentTemplateTextBox;
        private Label TargetTenantExperimentTemplateLabel;
        private DataGridView TemplateFieldsDataGridView;
        private TextBox TargetTenantJournalTemplateTextBox;
        private Label TargetTenantJournalTemplateLabel;
        private Label TemplateFieldsLabel;
        private MenuStrip SNBTransferMainMenuStrip;
        private ToolStripMenuItem FileToolStripMenuItem;
        private ToolStripMenuItem ImportSettingsToolStripMenuItem;
        private ToolStripMenuItem ExportSettingsToolStripMenuItem;
        private ToolStripSeparator toolStripSeparator1;
        private ToolStripMenuItem ExitToolStripMenuItem;
        private DataGridViewTextBoxColumn TemplateFieldNameColumn;
        private DataGridViewComboBoxColumn TemplateFieldValueColumn;
        private Button btnDelete;
        private CheckBox chkSkipCreate;
        private CheckBox chkCreateEmpty;
        private CheckBox chkAddMissing;
        private CheckBox chkOverwrite;
        private CheckBox chkSkipLinks;
        private CheckBox chkTrashRecreate;
        private CheckBox chkAddHistory;
        private Button button1;
    }
}