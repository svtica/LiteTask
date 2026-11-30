Imports System.Drawing

Namespace LiteTask

    Partial Public Class OptionsForm

        ' Service/Manager declarations
        Private ReadOnly _xmlManager As XMLManager
        Private ReadOnly _logger As Logger
        Private ReadOnly _credentialManager As CredentialManager
        Private ReadOnly _errorHandler As ErrorHandler
        Private ReadOnly _settingValidator As SettingsValidator
        Private _includeTaskLogCheckBox As CheckBox
        Private _interfaceTab As TabPage
        Private _languageComboBox As ComboBox
        Private _themeComboBox As ComboBox
        Private _languageAtOpen As String = TranslationManager.Automatic
        Private _themeAtOpen As String = Theme.Automatic

        ' Order of the items of _languageComboBox and _themeComboBox
        Private Shared ReadOnly Languages As String() = {TranslationManager.Automatic, TranslationManager.English, TranslationManager.French}
        Private Shared ReadOnly Themes As String() = {Theme.Automatic, Theme.Light, Theme.Dark}

        Public Sub New(xmlManager As XMLManager)
            Try
                _xmlManager = xmlManager
                _logger = ApplicationContainer.GetService(Of Logger)()
                _credentialManager = ApplicationContainer.GetService(Of CredentialManager)()
                _errorHandler = New ErrorHandler(_logger, ApplicationContainer.GetService(Of EmailUtils)())
                _settingValidator = New SettingsValidator(_logger)

                ' This call is required by the designer
                InitializeComponent()

                ' Initialize tabs
                InitializeLoggingTab()
                InitializeEmailTab()
                InitializeSqlTab()
                InitializeMonitoringTab()
                InitializeBackupTab()
                InitializeInterfaceTab()

                ' Apply translations and load settings
                ApplyTranslations()
                Theme.Apply(Me)
                AddEventHandlers()
                LoadSettings()
            Catch ex As Exception
                _logger?.LogError($"Error initializing OptionsForm: {ex.Message}")
                MessageBox.Show(TranslationManager.F("OptionsForm.InitializationError", "Error initializing settings form: {0}", ex.Message),
                                TranslationManager.Instance.GetTranslation("Error", "Error"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                Me.Close()
            End Try
        End Sub

        Private Sub AddEventHandlers()
            AddHandler _okButton.Click, AddressOf SaveSettings
            AddHandler _enableNotificationsCheckBox.CheckedChanged, AddressOf UpdateEmailControls
            AddHandler _useCredentialsCheckBox.CheckedChanged, AddressOf UpdateCredentialControls
            AddHandler _testEmailButton.Click, AddressOf TestEmailButton_Click
            AddHandler _browseLogFolderButton.Click, AddressOf BrowseLogFolder_Click
            AddHandler _cancelButton.Click, AddressOf CancelButton_Click
        End Sub

        Private Sub ApplyTranslations()
            Try
                ' Form title
                Text = TranslationManager.Instance.GetTranslation("OptionsForm", "Options")

                ' Tabs
                _loggingTab.Text = TranslationManager.Instance.GetTranslation("_loggingTab", "Logging")
                _notificationsTab.Text = TranslationManager.Instance.GetTranslation("_notificationsTab", "Email notifications")
                _sqlTab.Text = TranslationManager.Instance.GetTranslation("_sqlTab", "SQL settings")

                ' Logging tab controls
                _logFolderLabel.Text = TranslationManager.Instance.GetTranslation("_logFolderLabel", "Log folder:")
                _logLevelLabel.Text = TranslationManager.Instance.GetTranslation("_logLevelLabel", "Log level:")
                _alertLevelLabel.Text = TranslationManager.Instance.GetTranslation("_alertLevelLabel", "Alert level:")
                _maxLogSizeLabel.Text = TranslationManager.Instance.GetTranslation("_maxLogSizeLabel", "Maximum log size (MB):")
                _logRetentionLabel.Text = TranslationManager.Instance.GetTranslation("_logRetentionLabel", "Retention (days):")
                _browseLogFolderButton.Text = TranslationManager.Instance.GetTranslation("_browseLogFolderButton", "Browse...")

                ' Email tab controls
                _emailNotificationsLabel.Text = TranslationManager.Instance.GetTranslation("_emailNotificationsLabel", "Notification settings")
                _enableNotificationsCheckBox.Text = TranslationManager.Instance.GetTranslation("_enableNotificationsCheckBox", "Enable email notifications")
                _smtpServerLabel.Text = TranslationManager.Instance.GetTranslation("_smtpServerLabel", "SMTP server:")
                _smtpPortLabel.Text = TranslationManager.Instance.GetTranslation("_smtpPortLabel", "SMTP port:")
                _emailFromLabel.Text = TranslationManager.Instance.GetTranslation("_emailFromLabel", "Email from:")
                _emailToLabel.Text = TranslationManager.Instance.GetTranslation("_emailToLabel", "Email to:")
                _useSSLCheckBox.Text = TranslationManager.Instance.GetTranslation("_useSSLCheckBox", "Use SSL")
                _useCredentialsCheckBox.Text = TranslationManager.Instance.GetTranslation("_useCredentialsCheckBox", "Use credentials")
                _testEmailButton.Text = TranslationManager.Instance.GetTranslation("_testEmailButton", "Send a test email")
                _includeTaskLogCheckBox.Text = TranslationManager.Instance.GetTranslation("_includeTaskLogCheckBox", "Include the task log in notifications")

                ' SQL tab controls
                _defaultServerLabel.Text = TranslationManager.Instance.GetTranslation("_defaultServerLabel", "Default server:")
                _defaultDatabaseLabel.Text = TranslationManager.Instance.GetTranslation("_defaultDatabaseLabel", "Default database:")
                _commandTimeoutLabel.Text = TranslationManager.Instance.GetTranslation("_commandTimeoutLabel", "Command timeout (seconds):")
                _maxBatchSizeLabel.Text = TranslationManager.Instance.GetTranslation("_maxBatchSizeLabel", "Maximum batch size:")

                ' Backup tab controls
                _backupTab.Text = TranslationManager.Instance.GetTranslation("_backupTab", "Backup")
                _enableBackupCheckBox.Text = TranslationManager.Instance.GetTranslation("_enableBackupCheckBox", "Enable Automatic Backup")
                _enableBackupRotationCheckBox.Text = TranslationManager.Instance.GetTranslation("_enableBackupRotationCheckBox", "Enable Backup Rotation")
                _backupRetentionLabel.Text = TranslationManager.Instance.GetTranslation("_backupRetentionLabel", "Retention (days):")
                _maxBackupCountLabel.Text = TranslationManager.Instance.GetTranslation("_maxBackupCountLabel", "Maximum Backup Count:")

                ' Monitoring tab controls
                _monitoringTab.Text = TranslationManager.Instance.GetTranslation("_monitoringTab", "Monitoring")
                _enableMemoryMonitorCheckBox.Text = TranslationManager.Instance.GetTranslation("_enableMemoryMonitorCheckBox", "Enable Memory Monitoring")
                _memoryCheckIntervalLabel.Text = TranslationManager.Instance.GetTranslation("_memoryCheckIntervalLabel", "Check Interval (seconds):")

                ' Buttons
                _okButton.Text = TranslationManager.Instance.GetTranslation("_okButton", "OK")
                _cancelButton.Text = TranslationManager.Instance.GetTranslation("_cancelButton", "Cancel")

                ' Add tooltips
                Dim toolTip As New ToolTip()
                toolTip.SetToolTip(_logFolderTextBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.LogFolder", "Folder where the log files are kept"))
                toolTip.SetToolTip(_logLevelComboBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.LogLevel", "Level of detail of the logs"))
                toolTip.SetToolTip(_alertLevelComboBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.AlertLevel", "Minimum level that sends a notification"))
                toolTip.SetToolTip(_includeTaskLogCheckBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.IncludeTaskLog",
                    "Append the log lines written during the run (last 200 by default, EmailSettings/TaskLogMaxLines) to task notifications"))
                toolTip.SetToolTip(_maxLogSizeNumeric, TranslationManager.Instance.GetTranslation("Options.Tooltip.MaxLogSize", "Maximum size of a log file before rotation"))
                toolTip.SetToolTip(_logRetentionNumeric, TranslationManager.Instance.GetTranslation("Options.Tooltip.RetentionDays", "Number of days the logs are kept"))
                toolTip.SetToolTip(_smtpServerTextBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.SmtpServer", "Address of the SMTP server that sends the emails"))
                toolTip.SetToolTip(_smtpPortNumeric, TranslationManager.Instance.GetTranslation("Options.Tooltip.SmtpPort", "Port of the SMTP server (usually 25 or 587)"))
                toolTip.SetToolTip(_emailFromTextBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.EmailFrom", "Email address used as the sender"))
                toolTip.SetToolTip(_emailToTextBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.EmailTo", "Email addresses of the recipients (separated by semicolons)"))
                toolTip.SetToolTip(_defaultServerLabel, TranslationManager.Instance.GetTranslation("Options.Tooltip.Server", "Default SQL server"))
                toolTip.SetToolTip(_defaultDatabaseLabel, TranslationManager.Instance.GetTranslation("Options.Tooltip.Database", "Default database"))
                toolTip.SetToolTip(_commandTimeoutLabel, TranslationManager.Instance.GetTranslation("Options.Tooltip.Timeout", "Maximum time allowed for a command"))
                toolTip.SetToolTip(_maxBatchSizeLabel, TranslationManager.Instance.GetTranslation("Options.Tooltip.BatchSize", "Maximum number of records per batch"))

            Catch ex As Exception
                _logger?.LogError($"Error applying translations: {ex.Message}")
                Throw
            End Try
        End Sub

        Private Sub BrowseLogFolder_Click(sender As Object, e As EventArgs)
            Using dialog As New FolderBrowserDialog()
                dialog.Description = TranslationManager.Instance.GetTranslation("Options.BrowseLogFolder", "Select Log Folder")
                dialog.ShowNewFolderButton = True

                If Not String.IsNullOrEmpty(_logFolderTextBox.Text) AndAlso Directory.Exists(_logFolderTextBox.Text) Then
                    dialog.SelectedPath = _logFolderTextBox.Text
                End If

                If dialog.ShowDialog() = DialogResult.OK Then
                    _logFolderTextBox.Text = dialog.SelectedPath
                End If
            End Using
        End Sub

        Private Sub CancelButton_Click(sender As Object, e As EventArgs)
            DialogResult = DialogResult.Cancel
            Close()
        End Sub

        Private Function GetCurrentLogSettings() As Dictionary(Of String, String)
            Return New Dictionary(Of String, String) From {
        {"LogFolder", _logFolderTextBox.Text},
        {"LogLevel", _logLevelComboBox.SelectedItem.ToString()},
        {"MaxLogSize", _maxLogSizeNumeric.Value.ToString()},
        {"LogRetentionDays", _logRetentionNumeric.Value.ToString()},
        {"AlertLevel", _alertLevelComboBox.SelectedItem.ToString()}
    }
        End Function

        Private Function GetSettingValue(settings As Dictionary(Of String, String), key As String, defaultValue As String) As String
            If settings IsNot Nothing AndAlso settings.ContainsKey(key) Then
                Return settings(key)
            End If
            Return defaultValue
        End Function

        Private Sub HandleUnhandledException(sender As Object, e As ThreadExceptionEventArgs)
            _errorHandler.HandleException(e.Exception, "OptionsForm", True)
        End Sub

        Private Sub InitializeEmailTab()
            Dim emailTab As New TabPage(TranslationManager.T("OptionsForm.Email", "Email"))
            Dim layout As New TableLayoutPanel With {
            .Dock = DockStyle.Fill,
            .Padding = New Padding(10),
            .ColumnCount = 2,
            .RowCount = 9
        }

            ' Set column styles
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 30))
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 70))

            ' Initialize labels
            _emailNotificationsLabel = New Label With {
                .Text = TranslationManager.T("OptionsForm.EmailNotifications", "Email Notifications"),
                .Dock = DockStyle.Fill
            }

            _smtpServerLabel = New Label With {
                .Text = TranslationManager.T("OptionsForm.SMTPServer", "SMTP Server:"),
                .Dock = DockStyle.Fill
            }

            _smtpPortLabel = New Label With {
                .Text = TranslationManager.T("OptionsForm.SMTPPort", "SMTP Port:"),
                .Dock = DockStyle.Fill
            }

            ' Initialize controls
            _enableNotificationsCheckBox = New CheckBox With {
            .Text = TranslationManager.T("OptionsForm.EnableEmailNotifications", "Enable Email Notifications"),
            .Dock = DockStyle.Fill
        }

            _smtpServerTextBox = New TextBox With {
            .Dock = DockStyle.Fill
        }

            _smtpPortNumeric = New NumericUpDown With {
            .Minimum = 1,
            .Maximum = 65535,
            .Value = 25,
            .Dock = DockStyle.Fill
        }

            _useSSLCheckBox = New CheckBox With {
            .Text = TranslationManager.T("OptionsForm.UseSSL", "Use SSL"),
            .Dock = DockStyle.Fill
        }

            _emailFromTextBox = New TextBox With {
            .Dock = DockStyle.Fill
        }

            _emailToTextBox = New TextBox With {
            .Dock = DockStyle.Fill
        }

            _useCredentialsCheckBox = New CheckBox With {
            .Text = TranslationManager.T("OptionsForm.UseCredentials", "Use Credentials"),
            .Dock = DockStyle.Fill
        }

            _credentialComboBox = New ComboBox With {
            .Dock = DockStyle.Fill,
            .DropDownStyle = ComboBoxStyle.DropDownList,
            .Enabled = False
        }

            _testEmailButton = New Button With {
            .Text = TranslationManager.T("OptionsForm.SendTestEmail", "Send Test Email"),
            .Dock = DockStyle.Fill
        }

            _includeTaskLogCheckBox = New CheckBox With {
            .Text = TranslationManager.T("OptionsForm.IncludeTaskLogNotifications", "Include the task log in notifications"),
            .Dock = DockStyle.Fill
        }

            ' Populate credential combo
            _credentialComboBox.Items.Add(TranslationManager.NoneItem)
            For Each cred In _credentialManager.GetAllCredentialTargets()
                _credentialComboBox.Items.Add(cred)
            Next
            _credentialComboBox.SelectedIndex = 0

            ' Add controls to layout
            layout.Controls.Add(_enableNotificationsCheckBox, 0, 0)
            layout.SetColumnSpan(_enableNotificationsCheckBox, 2)
            layout.Controls.Add(_smtpServerLabel, 0, 1)
            layout.Controls.Add(_smtpServerTextBox, 1, 1)
            layout.Controls.Add(_smtpPortLabel, 0, 2)
            layout.Controls.Add(_smtpPortNumeric, 1, 2)
            layout.Controls.Add(_emailFromLabel, 0, 3)
            layout.Controls.Add(_emailFromTextBox, 1, 3)
            layout.Controls.Add(_emailToLabel, 0, 4)
            layout.Controls.Add(_emailToTextBox, 1, 4)
            layout.Controls.Add(_useSSLCheckBox, 1, 5)
            layout.Controls.Add(_useCredentialsCheckBox, 0, 6)
            layout.Controls.Add(_credentialComboBox, 1, 6)
            layout.Controls.Add(_testEmailButton, 1, 7)
            layout.Controls.Add(_includeTaskLogCheckBox, 0, 8)
            layout.SetColumnSpan(_includeTaskLogCheckBox, 2)

            emailTab.Controls.Add(layout)
            _tabControl.TabPages.Add(emailTab)
        End Sub

        Private Sub InitializeLoggingTab()
            Dim loggingTab As New TabPage(TranslationManager.T("OptionsForm.Logging", "Logging"))
            Dim layout As New TableLayoutPanel With {
            .Dock = DockStyle.Fill,
            .Padding = New Padding(10),
            .ColumnCount = 3,
            .RowCount = 5
        }

            ' Set column styles - adjusted for better proportions
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 30)) ' Labels
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 55)) ' Controls
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 15)) ' Browse button

            ' Initialize labels
            _logFolderLabel = New Label With {
                .Text = TranslationManager.T("OptionsForm.LogFolder", "Log Folder:"),
                .Dock = DockStyle.Fill
                }

            _logLevelLabel = New Label With {
                .Text = TranslationManager.T("OptionsForm.LogLevel", "Log Level:"),
                .Dock = DockStyle.Fill
                }

            _alertLevelLabel = New Label With {
                .Text = TranslationManager.T("OptionsForm.AlertLevel", "Alert Level:"),
                .Dock = DockStyle.Fill
                }

            _maxLogSizeLabel = New Label With {
                .Text = TranslationManager.T("OptionsForm.MaxLogSizeMB", "Max Log Size (MB):"),
                .Dock = DockStyle.Fill
                }

            _logRetentionLabel = New Label With {
                .Text = TranslationManager.T("OptionsForm.RetentionDays", "Retention Days:"),
                .Dock = DockStyle.Fill
                }

            ' Initialize controls
            _logFolderTextBox = New TextBox With {
            .Dock = DockStyle.Fill,
            .Anchor = AnchorStyles.Left Or AnchorStyles.Right
        }

            _browseLogFolderButton = New Button With {
            .Text = TranslationManager.T("OptionsForm.Browse", "Browse..."),
            .Size = New Size(80, 23),
            .Anchor = AnchorStyles.Left
        }

            _logLevelComboBox = New ComboBox With {
            .Dock = DockStyle.Fill,
            .DropDownStyle = ComboBoxStyle.DropDownList
        }
            _logLevelComboBox.Items.AddRange([Enum].GetNames(GetType(Logger.LogLevel)))

            _maxLogSizeNumeric = New NumericUpDown With {
            .Minimum = 1,
            .Maximum = 1000,
            .Value = 10,
            .Dock = DockStyle.Fill
        }

            _logRetentionNumeric = New NumericUpDown With {
            .Minimum = 1,
            .Maximum = 365,
            .Value = 30,
            .Dock = DockStyle.Fill
        }

            _alertLevelComboBox = New ComboBox With {
            .Dock = DockStyle.Fill,
            .DropDownStyle = ComboBoxStyle.DropDownList
        }
            _alertLevelComboBox.Items.AddRange([Enum].GetNames(GetType(Logger.LogLevel)))

            ' Add controls to layout
            _logFolderLabel = New Label With {
            .Text = TranslationManager.T("OptionsForm.LogFolder", "Log Folder:"),
            .Dock = DockStyle.Fill
            }

            layout.Controls.Add(_logFolderLabel, 0, 0)
            layout.Controls.Add(_logFolderTextBox, 1, 0)
            layout.Controls.Add(_browseLogFolderButton, 2, 0)
            layout.Controls.Add(_logLevelLabel, 0, 1)
            layout.Controls.Add(_logLevelComboBox, 1, 1)
            layout.Controls.Add(_alertLevelLabel, 0, 2)
            layout.Controls.Add(_alertLevelComboBox, 1, 2)
            layout.Controls.Add(_maxLogSizeLabel, 0, 3)
            layout.Controls.Add(_maxLogSizeNumeric, 1, 3)
            layout.Controls.Add(_logRetentionLabel, 0, 4)
            layout.Controls.Add(_logRetentionNumeric, 1, 4)

            ' Add browse folder handler
            AddHandler _browseLogFolderButton.Click, AddressOf BrowseLogFolder_Click

            loggingTab.Controls.Add(layout)
            _tabControl.TabPages.Add(loggingTab)
        End Sub

        Private Sub InitializeSqlTab()
            _sqlTab = New TabPage(TranslationManager.Instance.GetTranslation("SqlTab", "SQL"))
            Dim layout As New TableLayoutPanel With {
            .Dock = DockStyle.Fill,
            .Padding = New Padding(10),
            .ColumnCount = 2,
            .RowCount = 5
        }

            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 30))
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 70))

            _defaultServerLabel = New Label With {
            .Text = TranslationManager.T("OptionsForm.DefaultServer", "Default Server:"),
            .Dock = DockStyle.Fill
        }

            _defaultDatabaseLabel = New Label With {
            .Text = TranslationManager.T("OptionsForm.DefaultDatabase", "Default Database:"),
            .Dock = DockStyle.Fill
        }

            _commandTimeoutLabel = New Label With {
            .Text = TranslationManager.T("OptionsForm.CommandTimeout", "Command Timeout:"),
            .Dock = DockStyle.Fill
        }

            _maxBatchSizeLabel = New Label With {
            .Text = TranslationManager.T("OptionsForm.MaxBatchSize", "Max Batch Size:"),
            .Dock = DockStyle.Fill
        }

            _defaultServerTextBox = New TextBox With {
            .Dock = DockStyle.Fill
        }

            _defaultDatabaseTextBox = New TextBox With {
            .Dock = DockStyle.Fill
        }

            _commandTimeoutNumeric = New NumericUpDown With {
            .Minimum = 30,
            .Maximum = 3600,
            .Value = 300,
            .Dock = DockStyle.Fill
        }

            _maxBatchSizeNumeric = New NumericUpDown With {
            .Minimum = 100,
            .Maximum = 10000,
            .Value = 1000,
            .Dock = DockStyle.Fill
        }

            ' Add tooltips
            Dim toolTip As New ToolTip()
            toolTip.SetToolTip(_defaultServerTextBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.Server", "Default SQL server"))
            toolTip.SetToolTip(_defaultDatabaseTextBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.Database", "Default database"))
            toolTip.SetToolTip(_commandTimeoutNumeric, TranslationManager.Instance.GetTranslation("Options.Tooltip.Timeout", "Maximum time allowed for a command"))
            toolTip.SetToolTip(_maxBatchSizeNumeric, TranslationManager.Instance.GetTranslation("Options.Tooltip.BatchSize", "Maximum number of records per batch"))

            ' Off by default: the object list of the SQL tab shows "Table" instead of
            ' "dbo.Table"; any other schema is always shown.
            _showDboSchemaCheckBox = New CheckBox With {
            .Text = TranslationManager.T("OptionsForm.ShowDboSchema", "Show the dbo schema in the object list"),
            .AutoSize = True,
            .Dock = DockStyle.Fill
        }
            toolTip.SetToolTip(_showDboSchemaCheckBox, TranslationManager.T("Options.Tooltip.ShowDboSchema", "Show dbo.Table instead of Table in the SQL tab. Other schemas are always shown."))

            ' Add controls to layout
            layout.Controls.Add(_defaultServerLabel, 0, 0)
            layout.Controls.Add(_defaultServerTextBox, 1, 0)
            layout.Controls.Add(_defaultDatabaseLabel, 0, 1)
            layout.Controls.Add(_defaultDatabaseTextBox, 1, 1)
            layout.Controls.Add(_commandTimeoutLabel, 0, 2)
            layout.Controls.Add(_commandTimeoutNumeric, 1, 2)
            layout.Controls.Add(_maxBatchSizeLabel, 0, 3)
            layout.Controls.Add(_maxBatchSizeNumeric, 1, 3)
            layout.Controls.Add(_showDboSchemaCheckBox, 1, 4)

            _sqlTab.Controls.Add(layout)
            _tabControl.TabPages.Add(_sqlTab)
        End Sub

        Private Sub InitializeMonitoringTab()
            _monitoringTab = New TabPage(TranslationManager.Instance.GetTranslation("_monitoringTab", "Monitoring"))
            Dim layout As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .Padding = New Padding(10),
                .ColumnCount = 2,
                .RowCount = 6
            }

            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 40))
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 60))

            _enableMemoryMonitorCheckBox = New CheckBox With {
                .Text = TranslationManager.Instance.GetTranslation("_enableMemoryMonitorCheckBox", "Enable Memory Monitoring"),
                .Dock = DockStyle.Fill
            }

            _memoryCheckIntervalLabel = New Label With {
                .Text = TranslationManager.Instance.GetTranslation("_memoryCheckIntervalLabel", "Check Interval (seconds):"),
                .Dock = DockStyle.Fill
            }

            _memoryCheckIntervalNumeric = New NumericUpDown With {
                .Minimum = 60,
                .Maximum = 3600,
                .Value = 300,
                .Increment = 60,
                .Dock = DockStyle.Fill
            }

            _dailyRestartCheckBox = New CheckBox With {
                .Text = TranslationManager.Instance.GetTranslation("_dailyRestartCheckBox", "Enable Daily Service Restart"),
                .Dock = DockStyle.Fill
            }

            _dailyRestartTimeLabel = New Label With {
                .Text = TranslationManager.Instance.GetTranslation("_dailyRestartTimeLabel", "Restart Time:"),
                .Dock = DockStyle.Fill
            }

            _dailyRestartTimePicker = New DateTimePicker With {
                .Format = DateTimePickerFormat.Time,
                .ShowUpDown = True,
                .Value = DateTime.Today.AddHours(3),
                .Dock = DockStyle.Fill
            }

            _dailyRestartNotificationCheckBox = New CheckBox With {
                .Text = TranslationManager.Instance.GetTranslation("_dailyRestartNotificationCheckBox", "Send Email Notification on Restart"),
                .Dock = DockStyle.Fill
            }

            ' Enable/disable interval control based on checkbox
            AddHandler _enableMemoryMonitorCheckBox.CheckedChanged, Sub(sender, e)
                                                                        _memoryCheckIntervalNumeric.Enabled = _enableMemoryMonitorCheckBox.Checked
                                                                        _memoryCheckIntervalLabel.Enabled = _enableMemoryMonitorCheckBox.Checked
                                                                    End Sub

            ' Enable/disable daily restart time and notification based on checkbox
            AddHandler _dailyRestartCheckBox.CheckedChanged, Sub(sender, e)
                                                                  _dailyRestartTimePicker.Enabled = _dailyRestartCheckBox.Checked
                                                                  _dailyRestartTimeLabel.Enabled = _dailyRestartCheckBox.Checked
                                                                  _dailyRestartNotificationCheckBox.Enabled = _dailyRestartCheckBox.Checked
                                                              End Sub

            ' Add controls to layout
            layout.Controls.Add(_enableMemoryMonitorCheckBox, 0, 0)
            layout.SetColumnSpan(_enableMemoryMonitorCheckBox, 2)
            layout.Controls.Add(_memoryCheckIntervalLabel, 0, 1)
            layout.Controls.Add(_memoryCheckIntervalNumeric, 1, 1)
            layout.Controls.Add(_dailyRestartCheckBox, 0, 2)
            layout.SetColumnSpan(_dailyRestartCheckBox, 2)
            layout.Controls.Add(_dailyRestartTimeLabel, 0, 3)
            layout.Controls.Add(_dailyRestartTimePicker, 1, 3)
            layout.Controls.Add(_dailyRestartNotificationCheckBox, 0, 4)
            layout.SetColumnSpan(_dailyRestartNotificationCheckBox, 2)

            ' Add tooltips
            Dim toolTip As New ToolTip()
            toolTip.SetToolTip(_memoryCheckIntervalNumeric, TranslationManager.Instance.GetTranslation("Options.Tooltip.MemoryInterval", "How often to check memory usage (in seconds)"))
            toolTip.SetToolTip(_dailyRestartCheckBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.DailyRestart", "Restart the service daily to reclaim memory and handles. Restart is skipped if a task is running or scheduled within 5 minutes."))
            toolTip.SetToolTip(_dailyRestartTimePicker, TranslationManager.Instance.GetTranslation("Options.Tooltip.DailyRestartTime", "Time of day to restart the service (default: 03:00 AM)"))
            toolTip.SetToolTip(_dailyRestartNotificationCheckBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.DailyRestartNotification", "Send an email notification when the daily restart occurs"))

            _monitoringTab.Controls.Add(layout)
            _tabControl.TabPages.Add(_monitoringTab)
        End Sub

        Private Sub InitializeBackupTab()
            _backupTab = New TabPage(TranslationManager.Instance.GetTranslation("_backupTab", "Backup"))
            Dim layout As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .Padding = New Padding(10),
                .ColumnCount = 2,
                .RowCount = 5
            }

            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 40))
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 60))

            _enableBackupCheckBox = New CheckBox With {
                .Text = TranslationManager.Instance.GetTranslation("_enableBackupCheckBox", "Enable Automatic Backup"),
                .Dock = DockStyle.Fill
            }

            _enableBackupRotationCheckBox = New CheckBox With {
                .Text = TranslationManager.Instance.GetTranslation("_enableBackupRotationCheckBox", "Enable Backup Rotation"),
                .Dock = DockStyle.Fill
            }

            _backupRetentionLabel = New Label With {
                .Text = TranslationManager.Instance.GetTranslation("_backupRetentionLabel", "Retention (days):"),
                .Dock = DockStyle.Fill
            }

            _backupRetentionNumeric = New NumericUpDown With {
                .Minimum = 1,
                .Maximum = 365,
                .Value = 30,
                .Dock = DockStyle.Fill
            }

            _maxBackupCountLabel = New Label With {
                .Text = TranslationManager.Instance.GetTranslation("_maxBackupCountLabel", "Maximum Backup Count:"),
                .Dock = DockStyle.Fill
            }

            _maxBackupCountNumeric = New NumericUpDown With {
                .Minimum = 5,
                .Maximum = 500,
                .Value = 50,
                .Dock = DockStyle.Fill
            }

            ' Enable/disable rotation controls based on checkboxes
            AddHandler _enableBackupCheckBox.CheckedChanged, AddressOf UpdateBackupControls
            AddHandler _enableBackupRotationCheckBox.CheckedChanged, AddressOf UpdateBackupControls

            ' Add controls to layout
            layout.Controls.Add(_enableBackupCheckBox, 0, 0)
            layout.SetColumnSpan(_enableBackupCheckBox, 2)
            layout.Controls.Add(_enableBackupRotationCheckBox, 0, 1)
            layout.SetColumnSpan(_enableBackupRotationCheckBox, 2)
            layout.Controls.Add(_backupRetentionLabel, 0, 2)
            layout.Controls.Add(_backupRetentionNumeric, 1, 2)
            layout.Controls.Add(_maxBackupCountLabel, 0, 3)
            layout.Controls.Add(_maxBackupCountNumeric, 1, 3)

            ' Add tooltips
            Dim toolTip As New ToolTip()
            toolTip.SetToolTip(_enableBackupCheckBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.EnableBackup", "Enable or disable automatic backup of settings before each save"))
            toolTip.SetToolTip(_enableBackupRotationCheckBox, TranslationManager.Instance.GetTranslation("Options.Tooltip.EnableBackupRotation", "Enable automatic deletion of old backup files"))
            toolTip.SetToolTip(_backupRetentionNumeric, TranslationManager.Instance.GetTranslation("Options.Tooltip.BackupRetention", "Number of days to keep backup files"))
            toolTip.SetToolTip(_maxBackupCountNumeric, TranslationManager.Instance.GetTranslation("Options.Tooltip.MaxBackupCount", "Maximum number of backup files to keep"))

            _backupTab.Controls.Add(layout)
            _tabControl.TabPages.Add(_backupTab)
        End Sub

        Private Sub UpdateBackupControls(sender As Object, e As EventArgs)
            Dim backupEnabled = _enableBackupCheckBox.Checked
            _enableBackupRotationCheckBox.Enabled = backupEnabled
            Dim rotationEnabled = backupEnabled AndAlso _enableBackupRotationCheckBox.Checked
            _backupRetentionLabel.Enabled = rotationEnabled
            _backupRetentionNumeric.Enabled = rotationEnabled
            _maxBackupCountLabel.Enabled = rotationEnabled
            _maxBackupCountNumeric.Enabled = rotationEnabled
        End Sub

        Private Function IsValidEmail(email As String) As Boolean
            Try
                Dim addr = New System.Net.Mail.MailAddress(email)
                Return addr.Address = email
            Catch
                Return False
            End Try
        End Function

        ''' <summary>Interface tab: language and display (light or dark), used the next time LiteTask starts.</summary>
        Private Sub InitializeInterfaceTab()
            _interfaceTab = New TabPage(TranslationManager.T("OptionsForm.InterfaceTab", "Interface"))
            Dim layout As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .Padding = New Padding(10),
                .ColumnCount = 2,
                .RowCount = 3
            }
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 40))
            layout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 60))

            Dim languageLabel As New Label With {
                .Text = TranslationManager.T("OptionsForm.LanguageLabel", "Language:"),
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleLeft
            }
            ' Language names are written in their own language
            _languageComboBox = New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Dock = DockStyle.Fill}
            _languageComboBox.Items.AddRange(New Object() {
                TranslationManager.T("OptionsForm.LanguageAutomatic", "Automatic (Windows display language)"),
                "English",
                "Fran" & ChrW(231) & "ais"})

            Dim themeLabel As New Label With {
                .Text = TranslationManager.T("OptionsForm.ThemeLabel", "Display:"),
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleLeft
            }
            _themeComboBox = New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Dock = DockStyle.Fill}
            _themeComboBox.Items.AddRange(New Object() {
                TranslationManager.T("OptionsForm.ThemeAutomatic", "Automatic (Windows light or dark mode)"),
                TranslationManager.T("OptionsForm.ThemeLight", "Light"),
                TranslationManager.T("OptionsForm.ThemeDark", "Dark")})

            layout.Controls.Add(languageLabel, 0, 0)
            layout.Controls.Add(_languageComboBox, 1, 0)
            layout.Controls.Add(themeLabel, 0, 1)
            layout.Controls.Add(_themeComboBox, 1, 1)

            _interfaceTab.Controls.Add(layout)
            _tabControl.TabPages.Add(_interfaceTab)
        End Sub

        ''' <summary>Index of a saved value in a list of choices; 0 (Automatic) when unknown.</summary>
        Public Shared Function ChoiceIndex(choices As String(), value As String) As Integer
            For i = 0 To choices.Length - 1
                If String.Equals(choices(i), value, StringComparison.OrdinalIgnoreCase) Then Return i
            Next
            Return 0
        End Function

        Private Sub LoadSettings()
            Try
                ' Interface
                _languageAtOpen = Languages(ChoiceIndex(Languages, TranslationManager.ReadPreference(_xmlManager)))
                _themeAtOpen = Themes(ChoiceIndex(Themes, Theme.ReadPreference(_xmlManager)))
                _languageComboBox.SelectedIndex = ChoiceIndex(Languages, _languageAtOpen)
                _themeComboBox.SelectedIndex = ChoiceIndex(Themes, _themeAtOpen)

                ' Load logging settings
                Dim logSettings = _xmlManager.GetLogSettings()
                _logFolderTextBox.Text = GetSettingValue(logSettings, "LogFolder", Path.Combine(Application.StartupPath, "LiteTaskData", "logs"))
                _logLevelComboBox.SelectedItem = GetSettingValue(logSettings, "LogLevel", "Info")
                _maxLogSizeNumeric.Value = Integer.Parse(GetSettingValue(logSettings, "MaxLogSize", "10"))
                _logRetentionNumeric.Value = Integer.Parse(GetSettingValue(logSettings, "LogRetentionDays", "30"))

                ' Load email settings
                Dim emailSettings = _xmlManager.GetEmailSettings()
                ' The threshold is saved in EmailSettings/AlertLevel and read from there by
                ' NotificationManager (it was loaded from Logging/AlertLevel, so a saved
                ' value showed as "Error" and was overwritten by the next save).
                _alertLevelComboBox.SelectedItem = NotificationLevelPolicy.ParseThreshold(
                    GetSettingValue(emailSettings, "AlertLevel", GetSettingValue(logSettings, "AlertLevel", "Error"))).ToString()
                _enableNotificationsCheckBox.Checked = Boolean.Parse(GetSettingValue(emailSettings, "NotificationsEnabled", "False"))
                _smtpServerTextBox.Text = GetSettingValue(emailSettings, "SmtpServer", "")
                _smtpPortNumeric.Value = Integer.Parse(GetSettingValue(emailSettings, "SmtpPort", "25"))
                _useSSLCheckBox.Checked = Boolean.Parse(GetSettingValue(emailSettings, "UseSSL", "True"))
                _emailFromTextBox.Text = GetSettingValue(emailSettings, "EmailFrom", "")
                _emailToTextBox.Text = GetSettingValue(emailSettings, "EmailTo", "")
                _includeTaskLogCheckBox.Checked = Boolean.Parse(GetSettingValue(emailSettings, "IncludeTaskLog", "False"))

                ' Load credential settings if they exist
                If emailSettings.ContainsKey("UseCredentials") Then
                    _useCredentialsCheckBox.Checked = Boolean.Parse(GetSettingValue(emailSettings, "UseCredentials", "False"))
                    If emailSettings.ContainsKey("CredentialTarget") Then
                        Dim credTarget = emailSettings("CredentialTarget")
                        Dim index = _credentialComboBox.Items.IndexOf(credTarget)
                        If index >= 0 Then
                            _credentialComboBox.SelectedIndex = index
                        End If
                    End If
                End If

                UpdateEmailControls(Nothing, EventArgs.Empty)

                ' Load SQL settings
                Dim sqlConfig = _xmlManager.GetSqlConfiguration()
                _defaultServerTextBox.Text = GetSettingValue(sqlConfig, "DefaultServer", "")
                _defaultDatabaseTextBox.Text = GetSettingValue(sqlConfig, "DefaultDatabase", "")
                _commandTimeoutNumeric.Value = Integer.Parse(GetSettingValue(sqlConfig, "CommandTimeout", "300"))
                _maxBatchSizeNumeric.Value = Integer.Parse(GetSettingValue(sqlConfig, "MaxBatchSize", "1000"))
                _showDboSchemaCheckBox.Checked = String.Equals(GetSettingValue(sqlConfig, "ShowDboSchema", "False"), "True", StringComparison.OrdinalIgnoreCase)

                ' Load monitoring settings
                Dim monitorSettings = _xmlManager.GetMemoryMonitorSettings()
                _enableMemoryMonitorCheckBox.Checked = Boolean.Parse(GetSettingValue(monitorSettings, "MemoryMonitorEnabled", "True"))
                _memoryCheckIntervalNumeric.Value = Integer.Parse(GetSettingValue(monitorSettings, "MemoryCheckIntervalSeconds", "300"))
                _memoryCheckIntervalNumeric.Enabled = _enableMemoryMonitorCheckBox.Checked
                _memoryCheckIntervalLabel.Enabled = _enableMemoryMonitorCheckBox.Checked

                ' Load daily restart settings
                _dailyRestartCheckBox.Checked = Boolean.Parse(GetSettingValue(monitorSettings, "DailyRestartEnabled", "False"))
                Dim dailyRestartTimeStr = GetSettingValue(monitorSettings, "DailyRestartTime", "03:00")
                Dim parsedTime As TimeSpan
                If TimeSpan.TryParse(dailyRestartTimeStr, parsedTime) Then
                    _dailyRestartTimePicker.Value = DateTime.Today.Add(parsedTime)
                Else
                    _dailyRestartTimePicker.Value = DateTime.Today.AddHours(3)
                End If
                _dailyRestartTimePicker.Enabled = _dailyRestartCheckBox.Checked
                _dailyRestartTimeLabel.Enabled = _dailyRestartCheckBox.Checked

                ' Load daily restart notification setting
                _dailyRestartNotificationCheckBox.Checked = Boolean.Parse(GetSettingValue(monitorSettings, "DailyRestartNotificationEnabled", "True"))
                _dailyRestartNotificationCheckBox.Enabled = _dailyRestartCheckBox.Checked

                ' Load backup settings
                Dim backupSettings = _xmlManager.GetBackupSettings()
                _enableBackupCheckBox.Checked = Boolean.Parse(GetSettingValue(backupSettings, "BackupEnabled", "True"))
                _enableBackupRotationCheckBox.Checked = Boolean.Parse(GetSettingValue(backupSettings, "BackupRotationEnabled", "True"))
                _backupRetentionNumeric.Value = Integer.Parse(GetSettingValue(backupSettings, "BackupRetentionDays", "30"))
                _maxBackupCountNumeric.Value = Integer.Parse(GetSettingValue(backupSettings, "MaxBackupCount", "50"))
                UpdateBackupControls(Nothing, EventArgs.Empty)

            Catch ex As Exception
                _logger.LogError($"Error loading settings: {ex.Message}")
                MessageBox.Show(TranslationManager.F("Options.LoadErrorDetails", "Error loading settings: {0}", ex.Message),
                                TranslationManager.Instance.GetTranslation("Error", "Error"), MessageBoxButtons.OK, MessageBoxIcon.Error)

                ' Set default values if loading fails
                SetDefaultValues()
            End Try
        End Sub

        Protected Overrides Sub OnFormClosing(e As FormClosingEventArgs)
            If DialogResult = DialogResult.OK Then
                e.Cancel = Not ValidateSettings()
            End If
            MyBase.OnFormClosing(e)
        End Sub

        Private Sub SaveSettings()
            Try
                If Not ValidateSettings() Then
                    DialogResult = DialogResult.None
                    Return
                End If

                ' Save logging settings
                _xmlManager.SaveLogSettings(
                    _logFolderTextBox.Text,
                    _logLevelComboBox.SelectedItem.ToString(),
                    CInt(_maxLogSizeNumeric.Value),
                    CInt(_logRetentionNumeric.Value))

                ' Save email settings
                _xmlManager.WriteValue("EmailSettings", "NotificationsEnabled", _enableNotificationsCheckBox.Checked.ToString())
                _xmlManager.WriteValue("EmailSettings", "SmtpServer", _smtpServerTextBox.Text)
                _xmlManager.WriteValue("EmailSettings", "SmtpPort", _smtpPortNumeric.Value.ToString())
                _xmlManager.WriteValue("EmailSettings", "UseSSL", _useSSLCheckBox.Checked.ToString())
                _xmlManager.WriteValue("EmailSettings", "EmailFrom", _emailFromTextBox.Text)
                _xmlManager.WriteValue("EmailSettings", "EmailTo", _emailToTextBox.Text)
                _xmlManager.WriteValue("EmailSettings", "AlertLevel", _alertLevelComboBox.SelectedItem.ToString())
                _xmlManager.WriteValue("EmailSettings", "IncludeTaskLog", _includeTaskLogCheckBox.Checked.ToString())

                ' Save credential settings
                _xmlManager.WriteValue("EmailSettings", "UseCredentials", _useCredentialsCheckBox.Checked.ToString())
                _xmlManager.WriteValue("EmailSettings", "CredentialTarget",
                    If(_useCredentialsCheckBox.Checked AndAlso _credentialComboBox.SelectedIndex > 0,
                       _credentialComboBox.SelectedItem.ToString(),
                       ""))

                ' Save SQL settings
                _xmlManager.WriteValue("SqlConfiguration", "DefaultServer", _defaultServerTextBox.Text)
                _xmlManager.WriteValue("SqlConfiguration", "DefaultDatabase", _defaultDatabaseTextBox.Text)
                _xmlManager.WriteValue("SqlConfiguration", "CommandTimeout", _commandTimeoutNumeric.Value.ToString())
                _xmlManager.WriteValue("SqlConfiguration", "MaxBatchSize", _maxBatchSizeNumeric.Value.ToString())
                _xmlManager.WriteValue("SqlConfiguration", "ShowDboSchema", _showDboSchemaCheckBox.Checked.ToString())

                ' Save backup settings
                _xmlManager.SaveBackupSettings(
                    _enableBackupCheckBox.Checked,
                    _enableBackupRotationCheckBox.Checked,
                    CInt(_backupRetentionNumeric.Value),
                    CInt(_maxBackupCountNumeric.Value))

                ' Save monitoring settings
                _xmlManager.SaveMemoryMonitorSettings(
                    _enableMemoryMonitorCheckBox.Checked,
                    CInt(_memoryCheckIntervalNumeric.Value),
                    dailyRestartEnabled:=_dailyRestartCheckBox.Checked,
                    dailyRestartTime:=_dailyRestartTimePicker.Value.ToString("HH:mm"),
                    dailyRestartNotificationEnabled:=_dailyRestartNotificationCheckBox.Checked)

                ' Save the interface settings (used the next time LiteTask starts)
                Dim language = Languages(Math.Max(0, _languageComboBox.SelectedIndex))
                Dim themeChoice = Themes(Math.Max(0, _themeComboBox.SelectedIndex))
                _xmlManager.WriteValue(TranslationManager.SettingsSection, TranslationManager.LanguageSetting, language)
                _xmlManager.WriteValue(TranslationManager.SettingsSection, Theme.ThemeSetting, themeChoice)
                Dim interfaceChanged = language <> _languageAtOpen OrElse themeChoice <> _themeAtOpen

                DialogResult = DialogResult.OK
                _logger.LogInfo("Settings saved successfully")
                If interfaceChanged Then
                    MessageBox.Show(TranslationManager.T("OptionsForm.InterfaceRestart", "The new language or display is used the next time LiteTask starts."),
                                    TranslationManager.T("OptionsForm.InterfaceTab", "Interface"), MessageBoxButtons.OK, MessageBoxIcon.Information)
                End If
                MessageBox.Show(TranslationManager.Instance.GetTranslation("Options.SaveSuccess", "Settings saved successfully."),
                                TranslationManager.Instance.GetTranslation("Success", "Success"), MessageBoxButtons.OK, MessageBoxIcon.Information)
                Close()

            Catch ex As Exception
                _logger.LogError($"Error saving settings: {ex.Message}")
                MessageBox.Show(TranslationManager.F("Options.SaveErrorDetails", "Error saving settings: {0}", ex.Message),
                                TranslationManager.Instance.GetTranslation("Error", "Error"), MessageBoxButtons.OK, MessageBoxIcon.Error)
                DialogResult = DialogResult.None
            End Try
        End Sub

        Private Sub SetDefaultValues()
            ' Set default logging values
            _logFolderTextBox.Text = Path.Combine(Application.StartupPath, "LiteTaskData", "logs")
            _logLevelComboBox.SelectedItem = "Info"
            _maxLogSizeNumeric.Value = 10
            _logRetentionNumeric.Value = 30
            _alertLevelComboBox.SelectedItem = "Error"

            ' Set default email values
            _enableNotificationsCheckBox.Checked = False
            _smtpServerTextBox.Text = ""
            _smtpPortNumeric.Value = 25
            _useSSLCheckBox.Checked = True
            _emailFromTextBox.Text = ""
            _emailToTextBox.Text = ""
            _includeTaskLogCheckBox.Checked = False
            _useCredentialsCheckBox.Checked = False
            _credentialComboBox.SelectedIndex = 0

            ' Set default monitoring values
            _enableMemoryMonitorCheckBox.Checked = True
            _memoryCheckIntervalNumeric.Value = 300
            _memoryCheckIntervalNumeric.Enabled = True
            _memoryCheckIntervalLabel.Enabled = True
            _dailyRestartCheckBox.Checked = False
            _dailyRestartTimePicker.Value = DateTime.Today.AddHours(3)
            _dailyRestartTimePicker.Enabled = False
            _dailyRestartTimeLabel.Enabled = False
            _dailyRestartNotificationCheckBox.Checked = True
            _dailyRestartNotificationCheckBox.Enabled = False

            ' Set default backup values
            _enableBackupCheckBox.Checked = True
            _enableBackupRotationCheckBox.Checked = True
            _backupRetentionNumeric.Value = 30
            _maxBackupCountNumeric.Value = 50
            UpdateBackupControls(Nothing, EventArgs.Empty)
        End Sub

        Private Sub TestEmailButton_Click(sender As Object, e As EventArgs)
            Try
                If Not ValidateSettings() Then
                    Return
                End If

                Dim emailUtils = ApplicationContainer.GetService(Of EmailUtils)()
                Dim testMessage = TranslationManager.Instance.GetTranslation("Options.TestEmail.Body", "This is a test email from LiteTask.")
                Dim subject = TranslationManager.Instance.GetTranslation("Options.TestEmail.Subject", "LiteTask Test Email")

                ' Sent with the values on screen (server, SSL, credentials), through the
                ' same SMTP client as the notifications. A failure is shown instead of
                ' the former false "sent successfully" (the error was only logged).
                Dim screenSettings As New Dictionary(Of String, String) From {
                    {"SmtpServer", _smtpServerTextBox.Text},
                    {"SmtpPort", _smtpPortNumeric.Value.ToString()},
                    {"UseSSL", _useSSLCheckBox.Checked.ToString()},
                    {"EmailFrom", _emailFromTextBox.Text},
                    {"EmailTo", _emailToTextBox.Text},
                    {"UseCredentials", _useCredentialsCheckBox.Checked.ToString()},
                    {"CredentialTarget", If(_useCredentialsCheckBox.Checked AndAlso _credentialComboBox.SelectedIndex > 0,
                                            _credentialComboBox.SelectedItem.ToString(), "")}
                }
                emailUtils.Send(screenSettings, subject, testMessage)
                _logger.LogInfo($"Test email sent: {subject}")
                MessageBox.Show(TranslationManager.Instance.GetTranslation("Options.TestEmail.Success", "Test email sent successfully."),
                                TranslationManager.Instance.GetTranslation("Success", "Success"), MessageBoxButtons.OK, MessageBoxIcon.Information)

            Catch ex As Exception
                _logger.LogError($"Error sending test email: {ex.Message}")
                MessageBox.Show(TranslationManager.F("Options.TestEmail.ErrorDetails", "Error sending test email: {0}", ex.Message),
                                TranslationManager.Instance.GetTranslation("Error", "Error"), MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub


        Private Sub UpdateEmailControls(sender As Object, e As EventArgs)
            Dim enabled = _enableNotificationsCheckBox.Checked
            _smtpServerTextBox.Enabled = enabled
            _smtpPortNumeric.Enabled = enabled
            _emailFromTextBox.Enabled = enabled
            _emailToTextBox.Enabled = enabled
            _useSSLCheckBox.Enabled = enabled
            _useCredentialsCheckBox.Enabled = enabled
            _credentialComboBox.Enabled = enabled AndAlso _useCredentialsCheckBox.Checked
            _testEmailButton.Enabled = enabled
            _includeTaskLogCheckBox.Enabled = enabled
        End Sub

        Private Sub UpdateCredentialControls(sender As Object, e As EventArgs)
            _credentialComboBox.Enabled = _useCredentialsCheckBox.Checked AndAlso _enableNotificationsCheckBox.Checked
        End Sub

        Private Function ValidateSettings() As Boolean
            ' Create validation context
            Dim emailSettings As New Dictionary(Of String, String) From {
        {"SmtpServer", _smtpServerTextBox.Text},
        {"SmtpPort", _smtpPortNumeric.Value.ToString()},
        {"EmailFrom", _emailFromTextBox.Text},
        {"EmailTo", _emailToTextBox.Text},
        {"NotificationsEnabled", _enableNotificationsCheckBox.Checked.ToString()}
    }

            Dim errors = _settingValidator.ValidateEmailSettings(emailSettings)
            errors.AddRange(_settingValidator.ValidateLogSettings(GetCurrentLogSettings()))

            If errors.Any() Then
                MessageBox.Show(String.Join(Environment.NewLine, errors),
            TranslationManager.Instance.GetTranslation("Options.ValidationError", "Validation Errors"), MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return False
            End If
            Return True
        End Function

    End Class
End Namespace