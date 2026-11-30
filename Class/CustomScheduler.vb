Imports System.Collections.Concurrent
Imports System.Data
Imports LiteTask.LiteTask.ScheduledTask


Namespace LiteTask
    Public Class CustomScheduler
        Implements IDisposable
        Public Event TaskCompleted As EventHandler(Of TaskCompletedEventArgs)

        Private _disposed As Boolean
        Private ReadOnly _credentialManager As CredentialManager
        Private ReadOnly _xmlManager As XMLManager
        Private ReadOnly _logger As Logger
        Private ReadOnly _toolManager As ToolManager
        Private ReadOnly _tasks As New ConcurrentDictionary(Of String, ScheduledTask)
        Private ReadOnly _errorNotifier As ErrorNotifier
        Private ReadOnly _taskRunner As TaskRunner
        Private ReadOnly _taskRunning As New ConcurrentDictionary(Of String, Boolean)
        Private ReadOnly _dependencyManager As TaskDependencyManager
        Private ReadOnly _taskLocks As New ConcurrentDictionary(Of String, Object)
        Private ReadOnly _mutexBasePath As String = "Global\LiteTask_Task_"
        Private ReadOnly _powerShellPathManager As PowerShellPathManager
        Private ReadOnly _taskStates As New ConcurrentDictionary(Of String, TaskState)
        ' Timeline + captured log of the last run of each task, used by the e-mail notifications
        Private ReadOnly _lastRunReports As New ConcurrentDictionary(Of String, TaskRunReport)
        Private Const NOTIFIED_EXCEPTION_KEY As String = "LiteTask.RunReportNotified"
        Private Const DEFAULT_NOTIFICATION_LOG_LINES As Integer = 200
        Private Const STALE_TIMEOUT_MINUTES As Integer = 15
        Private ReadOnly _staleTaskAlerts As New ConcurrentDictionary(Of String, DateTime)
        Private _lastStaleCleanupTime As DateTime = DateTime.MinValue
        Private Const STALE_CLEANUP_INTERVAL_SECONDS As Integer = 300

        ' Reliability settings (configurable via the Reliability section of settings.xml)
        Private ReadOnly _sqlReadiness As SqlReadinessChecker
        Private _sqlReadinessEnabled As Boolean = True
        ' Names of non-SQL tasks that still need SQL Server (Reliability/SqlGatedTasks in
        ' settings.xml, empty by default: site data stays out of the code)
        Private _sqlGatedTaskPatterns As String() = Array.Empty(Of String)()
        Private _staggerSeconds As Integer = 5
        Private _staleAlertRepeatMinutes As Integer = 60

        ' Extra recovery/alerting state:
        ' - _pendingDispatch prevents double-dispatch of a task whose (possibly
        '   staggered) launch has been scheduled but has not completed yet.
        ' - _staleAlertCounts numbers repeated stale/blocked alerts so escalation
        '   is visible in the subject line.
        ' - _skippedRun* track consecutive scheduler skips (lock unavailable /
        '   already running) so a persistently blocked task raises repeated alerts
        '   instead of failing silently every 30 seconds.
        Private ReadOnly _pendingDispatch As New ConcurrentDictionary(Of String, Boolean)
        Private ReadOnly _staleAlertCounts As New ConcurrentDictionary(Of String, Integer)
        Private ReadOnly _blockedTaskAlerts As New ConcurrentDictionary(Of String, DateTime)
        Private ReadOnly _skippedRunFirstTime As New ConcurrentDictionary(Of String, DateTime)
        Private ReadOnly _skippedRunCounts As New ConcurrentDictionary(Of String, Integer)
        ' - _gatedRun* track consecutive deferrals by the SQL readiness gate so a
        '   task held back for hours raises repeating alerts (the gate
        '   only wrote a per-tick log warning, never an e-mail).
        Private ReadOnly _gatedRunFirstTime As New ConcurrentDictionary(Of String, DateTime)
        Private ReadOnly _gatedRunCounts As New ConcurrentDictionary(Of String, Integer)
        Private ReadOnly _gatedTaskAlerts As New ConcurrentDictionary(Of String, DateTime)
        Private Const STALE_KILL_GRACE_MINUTES As Integer = 10
        ' Record of the run holding each task lock (process id, run start, timeout), shared
        ' by every LiteTask process so a skipped trigger can tell a long run from a hung one.
        Private ReadOnly _lockOwnerDirectory As String = IO.Path.Combine(Application.StartupPath, "LiteTaskData", "locks")
        ' Last time skipped triggers of a long but healthy run were logged (rate limit)
        Private ReadOnly _longRunSkipLogged As New ConcurrentDictionary(Of String, DateTime)

        ' Memory monitoring properties (configurable via Options > Monitoring)
        Private _memoryMonitorEnabled As Boolean = True
        Private _memoryCheckIntervalSeconds As Integer = 300          ' Default: 5 minutes
        Private Const MEMORY_WARNING_THRESHOLD_MB As Long = 1024      ' Warn at 1 GB
        Private Const MEMORY_CRITICAL_THRESHOLD_MB As Long = 2048     ' Critical at 2 GB
        Private _lastMemoryCheckTime As DateTime = DateTime.MinValue
        Private _lastMemoryAlertTime As DateTime = DateTime.MinValue
        Private Const MEMORY_ALERT_COOLDOWN_MINUTES As Integer = 30   ' Avoid alert spam
        Private _autoRestartOnCriticalMemory As Boolean = True        ' Auto-restart service on critical memory
        Private Const AUTO_RESTART_SAFE_WINDOW_MINUTES As Integer = 5 ' Only restart if no task runs within this window
        Private _dailyRestartEnabled As Boolean = False               ' Daily scheduled restart (off by default)
        Private _dailyRestartTime As TimeSpan = New TimeSpan(3, 0, 0) ' Default: 03:00 AM
        Private _lastDailyRestartDate As DateTime = DateTime.MinValue ' Tracks which day we last restarted
        Private _dailyRestartNotificationEnabled As Boolean = True    ' Send email notification on daily restart

        ' Enhanced mutex management properties
        Private Const MUTEX_TIMEOUT_SECONDS As Integer = 30  ' Increased from 1 second
        Private Const MAX_CLEANUP_RETRIES As Integer = 3
        Private ReadOnly _activeMutexes As New ConcurrentDictionary(Of String, DateTime)
        Private ReadOnly _mutexCleanupTimer As System.Threading.Timer


        <StructLayout(LayoutKind.Sequential, CharSet:=CharSet.Unicode)>
        Private Structure TASK_INFO
            Public InstanceCount As UInteger
            Public LastRunTime As System.Runtime.InteropServices.ComTypes.FILETIME
            Public NextRunTime As System.Runtime.InteropServices.ComTypes.FILETIME
            Public Status As TASK_STATUS
            <MarshalAs(UnmanagedType.LPWStr)>
            Public ApplicationName As String
            <MarshalAs(UnmanagedType.LPWStr)>
            Public Parameters As String
            <MarshalAs(UnmanagedType.LPWStr)>
            Public WorkingDirectory As String
            <MarshalAs(UnmanagedType.LPWStr)>
            Public Creator As String
            <MarshalAs(UnmanagedType.LPWStr)>
            Public Comment As String
        End Structure

        Private Enum TASK_STATUS
            TASK_STATUS_READY = 2
            TASK_STATUS_RUNNING = 4
            TASK_STATUS_DISABLED = 8
        End Enum

        Public Sub New(credentialManager As CredentialManager, xmlManager As XMLManager,
              toolManager As ToolManager, logger As Logger, taskRunner As TaskRunner)
            _credentialManager = credentialManager
            _xmlManager = xmlManager
            _toolManager = toolManager
            _logger = logger
            _taskRunner = taskRunner
            _errorNotifier = New ErrorNotifier(xmlManager, logger)
            _dependencyManager = New TaskDependencyManager(logger, xmlManager, Me)
            _powerShellPathManager = ApplicationContainer.GetService(Of PowerShellPathManager)()
            _sqlReadiness = New SqlReadinessChecker(xmlManager, logger)

            ' Load memory monitoring settings
            LoadMemoryMonitorSettings()

            ' Load startup/recovery reliability settings
            LoadReliabilitySettings()

            ' Initialize mutex cleanup timer (run every 5 minutes)
            _mutexCleanupTimer = New Threading.Timer(AddressOf CleanupAbandonedMutexes, Nothing,
                                         TimeSpan.FromMinutes(5), TimeSpan.FromMinutes(5))

            ' Cleanup any abandoned mutexes from previous application runs
            CleanupAllAbandonedMutexes()

            _logger.LogInfo($"CustomScheduler initialized with enhanced lock management")
        End Sub

        ''' Cleanup all abandoned locks on application startup
        Private Sub CleanupAllAbandonedMutexes()
            Try
                _logger.LogInfo("Starting cleanup of abandoned locks from previous runs")

                Dim cleanedCount = 0
                Dim taskNames = _xmlManager.GetAllTaskNames()

                For Each taskName In taskNames
                    If TryCleanupAbandonedLock(taskName, forceRelease:=True) Then
                        cleanedCount += 1
                    End If
                Next

                If cleanedCount > 0 Then
                    _logger.LogWarning($"Cleaned up {cleanedCount} abandoned locks from previous runs")
                Else
                    _logger.LogInfo("No abandoned locks found during startup")
                End If

            Catch ex As Exception
                _logger.LogError($"Error during startup lock cleanup: {ex.Message}")
            End Try
        End Sub

        ''' Attempts to cleanup an abandoned lock. forceRelease=True only at startup or for stale tasks.
        Private Function TryCleanupAbandonedLock(taskName As String, Optional forceRelease As Boolean = False) As Boolean
            Dim semaphoreName = _mutexBasePath & taskName
            Dim semaphore As Semaphore = Nothing

            Try
                semaphore = New Semaphore(1, 1, semaphoreName)

                ' Try to acquire with very short timeout to check if it's abandoned
                If semaphore.WaitOne(100) Then
                    ' Got the semaphore immediately - it wasn't actually in use
                    semaphore.Release()
                    Return False
                Else
                    If Not forceRelease Then
                        ' Without force-release, retry with a slightly longer timeout
                        ' in case the holder is in the process of releasing
                        semaphore?.Dispose()
                        semaphore = Nothing

                        semaphore = New Semaphore(1, 1, semaphoreName)
                        If semaphore.WaitOne(500) Then
                            semaphore.Release()
                            _logger.LogWarning($"Successfully cleaned up lock for task '{taskName}'")
                            Return True
                        End If

                        ' Still held - don't force-release, task is legitimately running
                        Return False
                    End If

                    ' Force-release path: only used at startup or for stale tasks.
                    ' Verify the task is not legitimately running in our process first.
                    Dim isRunningInProcess As Boolean = False
                    _taskRunning.TryGetValue(taskName, isRunningInProcess)

                    If isRunningInProcess Then
                        ' Task is actively running in our process - don't force-release
                        Return False
                    End If

                    ' Task is NOT running in our process but semaphore is held.
                    ' This means it was abandoned by a crashed process or previous session.
                    Try
                        semaphore.Release()
                        _logger.LogWarning($"Force-released abandoned lock for task '{taskName}'")
                        Return True
                    Catch ex As SemaphoreFullException
                        ' Semaphore is at max count - not actually held
                        Return False
                    End Try
                End If

            Catch ex As Exception
                _logger.LogError($"Error cleaning lock for task '{taskName}': {ex.Message}")
                Return False
            Finally
                semaphore?.Dispose()
            End Try

            Return False
        End Function

        ''' Timer callback to periodically cleanup abandoned mutexes
        Private Sub CleanupAbandonedMutexes(state As Object)
            Try
                Dim now = DateTime.Now
                Dim abandonedLocks = New List(Of String)()

                ' Check for locks that have been active too long
                For Each kvp In _activeMutexes
                    If (now - kvp.Value).TotalMinutes > STALE_TIMEOUT_MINUTES Then
                        abandonedLocks.Add(kvp.Key)
                    End If
                Next

                ' Attempt to cleanup abandoned locks
                For Each taskName In abandonedLocks
                    ' A long task still running in this process holds its lock legitimately: say so
                    ' instead of warning every 5 minutes. Past its timeout, CleanupStaleTasks handles it.
                    Dim runningHere As Boolean = False
                    If _taskRunning.TryGetValue(taskName, runningHere) AndAlso runningHere Then
                        Dim startedAt As DateTime
                        Dim elapsed = If(_activeMutexes.TryGetValue(taskName, startedAt), now - startedAt, TimeSpan.Zero)
                        Dim timeout = GetEffectiveTimeout(taskName)
                        If elapsed <= timeout Then
                            _logger.LogInfo($"Task {taskName} still running ({CInt(elapsed.TotalMinutes)} min, timeout {CInt(timeout.TotalMinutes)} min)")
                        Else
                            _logger.LogWarning($"Task {taskName} still running past its timeout ({CInt(elapsed.TotalMinutes)} min, timeout {CInt(timeout.TotalMinutes)} min)")
                        End If
                        Continue For
                    End If

                    _logger.LogWarning($"Attempting to cleanup potentially abandoned lock for task: {taskName}")

                    If TryCleanupAbandonedLock(taskName, forceRelease:=True) Then
                        _activeMutexes.TryRemove(taskName, Nothing)
                        ' Also reset the task state
                        If _taskStates.TryGetValue(taskName, Nothing) Then
                            Dim taskState = _taskStates(taskName)
                            taskState.IsRunning = False
                            taskState.LastError = "Lock cleanup - task may have crashed"
                        End If
                    End If
                Next

                ' Evict stale alert entries for tasks that no longer exist or alerts older than 24 hours
                Dim expiredAlerts = New List(Of String)()
                For Each kvp In _staleTaskAlerts
                    If (now - kvp.Value).TotalHours > 24 OrElse Not _tasks.ContainsKey(kvp.Key) Then
                        expiredAlerts.Add(kvp.Key)
                    End If
                Next
                For Each taskName In expiredAlerts
                    _staleTaskAlerts.TryRemove(taskName, Nothing)
                Next

            Catch ex As Exception
                _logger.LogError($"Error during periodic lock cleanup: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Reloads memory monitor settings from XML. Called on construction
        ''' and can be called again after the user changes Options.
        ''' </summary>
        Public Sub LoadMemoryMonitorSettings()
            Try
                Dim settings = _xmlManager.GetMemoryMonitorSettings()
                _memoryMonitorEnabled = Boolean.Parse(If(settings.ContainsKey("MemoryMonitorEnabled"), settings("MemoryMonitorEnabled"), "True"))
                _memoryCheckIntervalSeconds = Integer.Parse(If(settings.ContainsKey("MemoryCheckIntervalSeconds"), settings("MemoryCheckIntervalSeconds"), "300"))
                _autoRestartOnCriticalMemory = Boolean.Parse(If(settings.ContainsKey("AutoRestartOnCriticalMemory"), settings("AutoRestartOnCriticalMemory"), "True"))
                _dailyRestartEnabled = Boolean.Parse(If(settings.ContainsKey("DailyRestartEnabled"), settings("DailyRestartEnabled"), "False"))
                Dim dailyRestartTimeStr = If(settings.ContainsKey("DailyRestartTime"), settings("DailyRestartTime"), "03:00")
                If Not TimeSpan.TryParse(dailyRestartTimeStr, _dailyRestartTime) Then
                    _dailyRestartTime = New TimeSpan(3, 0, 0)
                End If
                _dailyRestartNotificationEnabled = Boolean.Parse(If(settings.ContainsKey("DailyRestartNotificationEnabled"), settings("DailyRestartNotificationEnabled"), "True"))
                Dim lastRestartDateStr = If(settings.ContainsKey("LastDailyRestartDate"), settings("LastDailyRestartDate"), "")
                If Not String.IsNullOrEmpty(lastRestartDateStr) Then
                    Dim parsedDate As DateTime
                    If DateTime.TryParse(lastRestartDateStr, parsedDate) Then
                        _lastDailyRestartDate = parsedDate.Date
                    End If
                End If
                _logger.LogInfo($"Memory monitor settings loaded: Enabled={_memoryMonitorEnabled}, Interval={_memoryCheckIntervalSeconds}s, AutoRestart={_autoRestartOnCriticalMemory}, DailyRestart={_dailyRestartEnabled} at {_dailyRestartTime}, RestartNotification={_dailyRestartNotificationEnabled}")
            Catch ex As Exception
                _logger.LogWarning($"Error loading memory monitor settings, using defaults: {ex.Message}")
                _memoryMonitorEnabled = True
                _memoryCheckIntervalSeconds = 300
                _autoRestartOnCriticalMemory = True
                _dailyRestartEnabled = False
                _dailyRestartTime = New TimeSpan(3, 0, 0)
                _dailyRestartNotificationEnabled = True
            End Try
        End Sub

        ''' <summary>
        ''' Reloads startup/recovery reliability settings from XML. Called on
        ''' construction and can be called again after configuration changes.
        ''' </summary>
        Public Sub LoadReliabilitySettings()
            Try
                Dim settings = _xmlManager.GetReliabilitySettings()
                _sqlReadinessEnabled = Boolean.Parse(If(settings.ContainsKey("SqlReadinessEnabled"), settings("SqlReadinessEnabled"), "True"))
                Dim gatedTasks = If(settings.ContainsKey("SqlGatedTasks"), settings("SqlGatedTasks"), "")
                _sqlGatedTaskPatterns = gatedTasks.Split(","c).
                    Select(Function(s) s.Trim()).
                    Where(Function(s) s.Length > 0).
                    ToArray()
                _staggerSeconds = Math.Max(0, Integer.Parse(If(settings.ContainsKey("TaskLaunchStaggerSeconds"), settings("TaskLaunchStaggerSeconds"), "5")))
                _staleAlertRepeatMinutes = Math.Max(5, Integer.Parse(If(settings.ContainsKey("StaleAlertRepeatMinutes"), settings("StaleAlertRepeatMinutes"), "60")))
                MemoryDiagnostics.ForceGcAfterTask = Boolean.Parse(If(settings.ContainsKey("ForceGcAfterTask"), settings("ForceGcAfterTask"), "True"))
                _logger.LogInfo($"Reliability settings loaded: SqlReadiness={_sqlReadinessEnabled}, GatedTasks=[{String.Join(", ", _sqlGatedTaskPatterns)}], StaggerSeconds={_staggerSeconds}, StaleAlertRepeatMinutes={_staleAlertRepeatMinutes}, ForceGcAfterTask={MemoryDiagnostics.ForceGcAfterTask}")
            Catch ex As Exception
                _logger.LogWarning($"Error loading reliability settings, using defaults: {ex.Message}")
                _sqlReadinessEnabled = True
                _sqlGatedTaskPatterns = Array.Empty(Of String)()
                _staggerSeconds = 5
                _staleAlertRepeatMinutes = 60
            End Try
        End Sub

        ''' <summary>
        ''' A task must wait for SQL Server readiness when it contains a SQL action
        ''' or when its name matches one of the configured SQL-gated patterns
        ''' (covers executables that talk to SQL internally).
        ''' </summary>
        Private Function RequiresSqlReadiness(task As ScheduledTask) As Boolean
            If Not _sqlReadinessEnabled Then Return False

            If task.Actions IsNot Nothing AndAlso task.Actions.Any(Function(a) a.Type = TaskType.SQL) Then
                Return True
            End If

            For Each pattern In _sqlGatedTaskPatterns
                If task.Name.IndexOf(pattern, StringComparison.OrdinalIgnoreCase) >= 0 Then
                    Return True
                End If
            Next

            Return False
        End Function

        Public Sub AddTask(task As ScheduledTask)
            Try
                If task Is Nothing Then
                    Throw New ArgumentNullException(NameOf(task))
                End If

                _logger.LogInfo($"Adding new task: {task.Name}")

                ' Validate task
                If String.IsNullOrWhiteSpace(task.Name) Then
                    Throw New ArgumentException("Task name is required")
                End If

                If _tasks.ContainsKey(task.Name) Then
                    Throw New ArgumentException($"Task with name '{task.Name}' already exists")
                End If

                ' Ensure collections are initialized
                If task.Actions Is Nothing Then
                    task.Actions = New List(Of TaskAction)()
                End If
                If task.DailyTimes Is Nothing Then
                    task.DailyTimes = New List(Of TimeSpan)()
                End If
                If task.Parameters Is Nothing Then
                    task.Parameters = New Hashtable()
                End If

                ' Calculate initial next run time
                task.NextRunTime = task.CalculateNextRunTime()

                ' Save to XML first so the file is the source of truth.
                _xmlManager.SaveTask(task)

                ' Reload tasks from XML so the in-memory cache matches the persisted
                ' state immediately after adding.
                LoadTasks()

                _logger.LogInfo($"Task {task.Name} added successfully")
            Catch ex As Exception
                _logger.LogError($"Error adding task: {ex.Message}")
                Throw New Exception("Failed to add task", ex)
            End Try
        End Sub

        Public Sub ClearTaskStates()
            _taskStates.Clear()
            _activeMutexes.Clear()
            _staleTaskAlerts.Clear()
            _staleAlertCounts.Clear()
            _blockedTaskAlerts.Clear()
            _skippedRunFirstTime.Clear()
            _skippedRunCounts.Clear()
            _longRunSkipLogged.Clear()
            _gatedRunFirstTime.Clear()
            _gatedRunCounts.Clear()
            _gatedTaskAlerts.Clear()
            _pendingDispatch.Clear()
            _logger.LogInfo("Task states, mutex tracking, and stale alert tracking cleared")
        End Sub

        Public Sub CheckAndExecuteTasks()
            Try
                Dim now = DateTime.Now

                ' Only run stale cleanup every few minutes instead of every tick
                If (now - _lastStaleCleanupTime).TotalSeconds >= STALE_CLEANUP_INTERVAL_SECONDS Then
                    _lastStaleCleanupTime = now
                    CleanupStaleTasks()
                End If

                ' Periodic memory usage monitoring
                CheckMemoryUsage(now)

                ' Daily scheduled restart check
                CheckDailyRestart(now)

                Dim dueIndex As Integer = 0
                For Each task In _tasks.Values
                    Try
                        ' Skip disabled tasks
                        If Not task.Enabled Then Continue For
                        If task.NextRunTime > now Then Continue For

                        Dim taskState = _taskStates.GetOrAdd(task.Name, New TaskState())
                        If taskState.IsRunning Then Continue For

                        ' Dependency readiness gate: don't launch SQL-dependent tasks
                        ' while SQL Server is unavailable (e.g. right after a reboot).
                        ' NextRunTime is left untouched so the task is retried on the
                        ' next scheduler tick instead of being marked as executed.
                        If RequiresSqlReadiness(task) AndAlso Not _sqlReadiness.IsReady() Then
                            _logger.LogWarning($"Task {task.Name} deferred: SQL Server is not ready yet")
                            RecordGatedRun(task.Name)
                            Continue For
                        End If

                        ' TryAdd guards against double-dispatch: the launch below may be
                        ' staggered past the next scheduler tick.
                        If _pendingDispatch.TryAdd(task.Name, True) Then
                            ClearGatedTracking(task.Name)
                            Dim taskToRun = task
                            Dim launchDelayMs = dueIndex * _staggerSeconds * 1000
                            dueIndex += 1

                            _logger.LogInfo($"Task due for execution: {taskToRun.Name}{If(launchDelayMs > 0, $" (staggered by {launchDelayMs \ 1000}s)", "")}")

                            ' Offload to the thread pool: lock acquisition in
                            ' ExecuteTaskAsync can block for up to 30 seconds and must
                            ' not stall the scheduler tick.
                            Threading.Tasks.Task.Run(Function() DispatchTaskAsync(taskToRun, launchDelayMs))
                        End If
                    Catch ex As Exception
                        _logger.LogError($"Error checking task {task.Name}: {ex.Message}")
                    End Try
                Next
            Catch ex As Exception
                _logger.LogError($"Error in CheckAndExecuteTasks: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Runs one scheduled dispatch, applying the optional stagger delay so
        ''' simultaneous launches don't all hit SQL Server and network shares in
        ''' the same second, then always clears the pending-dispatch flag.
        ''' </summary>
        Private Async Function DispatchTaskAsync(taskToRun As ScheduledTask, launchDelayMs As Integer) As Task
            Try
                If launchDelayMs > 0 Then
                    Await Task.Delay(launchDelayMs)
                End If
                Await ExecuteTaskAsync(taskToRun)
            Catch ex As Exception
                _logger.LogError($"Error executing task {taskToRun.Name}: {ex.Message}")
            Finally
                _pendingDispatch.TryRemove(taskToRun.Name, Nothing)
                ' Scheduled runs already sent their report; don't keep the captured log in memory
                _lastRunReports.TryRemove(taskToRun.Name, Nothing)
            End Try
        End Function

        ''' <summary>
        ''' Logs memory usage periodically and sends alerts when thresholds are exceeded.
        ''' </summary>
        Private Sub CheckMemoryUsage(now As DateTime)
            Try
                If Not _memoryMonitorEnabled Then Return

                If (now - _lastMemoryCheckTime).TotalSeconds < _memoryCheckIntervalSeconds Then
                    Return
                End If
                _lastMemoryCheckTime = now

                Using currentProcess = Diagnostics.Process.GetCurrentProcess()
                    Dim workingSetMB = currentProcess.WorkingSet64 \ (1024L * 1024L)
                    Dim privateMemoryMB = currentProcess.PrivateMemorySize64 \ (1024L * 1024L)

                    Dim handleCount = currentProcess.HandleCount
                    Dim gcTotalMB = GC.GetTotalMemory(False) \ (1024L * 1024L)
                    _logger.LogInfo($"[MemoryMonitor] Working Set: {workingSetMB} MB, Private Bytes: {privateMemoryMB} MB, GC Total: {gcTotalMB} MB, Handles: {handleCount}")

                    Dim level As String = Nothing
                    If privateMemoryMB > MEMORY_CRITICAL_THRESHOLD_MB Then
                        level = "CRITICAL"
                        _logger.LogError($"[MemoryMonitor] CRITICAL: Private Bytes {privateMemoryMB} MB exceeds {MEMORY_CRITICAL_THRESHOLD_MB} MB threshold")
                    ElseIf privateMemoryMB > MEMORY_WARNING_THRESHOLD_MB Then
                        level = "WARNING"
                        _logger.LogWarning($"[MemoryMonitor] WARNING: Private Bytes {privateMemoryMB} MB exceeds {MEMORY_WARNING_THRESHOLD_MB} MB threshold")
                    End If

                    If level IsNot Nothing Then
                        ' Determine if we should auto-restart the service (checked independently of alert cooldown)
                        Dim willRestart = False
                        If level = "CRITICAL" AndAlso _autoRestartOnCriticalMemory Then
                            Dim runningCount = _taskStates.Values.Where(Function(ts) ts.IsRunning).Count()
                            Dim nextTaskTime = GetEarliestNextRunTime()
                            Dim safeWindow = TimeSpan.FromMinutes(AUTO_RESTART_SAFE_WINDOW_MINUTES)

                            If runningCount = 0 AndAlso
                               (nextTaskTime = DateTime.MaxValue OrElse (nextTaskTime - now) > safeWindow) Then
                                willRestart = True
                            Else
                                _logger.LogWarning($"[MemoryMonitor] Auto-restart skipped: {runningCount} tasks running, next task at {nextTaskTime:HH:mm:ss}")
                            End If
                        End If

                        ' Only send alert notifications with a cooldown to avoid flooding
                        Dim cooldownElapsed = (now - _lastMemoryAlertTime).TotalMinutes >= MEMORY_ALERT_COOLDOWN_MINUTES
                        If cooldownElapsed Then
                            _lastMemoryAlertTime = now

                            Try
                                Dim notificationManager = ApplicationContainer.GetService(Of NotificationManager)()
                                If notificationManager IsNot Nothing Then
                                    Dim body As New StringBuilder()
                                    body.AppendLine($"LiteTask memory usage has exceeded the {level} threshold:")
                                    body.AppendLine()
                                    body.AppendLine($"  Working Set:  {workingSetMB} MB")
                                    body.AppendLine($"  Private Bytes: {privateMemoryMB} MB")
                                    body.AppendLine($"  GC Heap:       {GC.GetTotalMemory(False) \ (1024L * 1024L)} MB")
                                    body.AppendLine($"  Threshold:     {If(level = "CRITICAL", MEMORY_CRITICAL_THRESHOLD_MB, MEMORY_WARNING_THRESHOLD_MB)} MB")
                                    body.AppendLine()
                                    body.AppendLine($"  Time: {now:yyyy-MM-dd HH:mm:ss}")
                                    Dim runningTaskCount = _taskStates.Values.Where(Function(ts) ts.IsRunning).Count()
                                    body.AppendLine($"  Running tasks: {runningTaskCount}")
                                    body.AppendLine()

                                    If willRestart Then
                                        body.AppendLine("ACTION TAKEN: The LiteTaskService is being automatically restarted to reclaim memory.")
                                        body.AppendLine("The service will stop and restart within approximately 10 seconds.")
                                        body.AppendLine("Scheduled tasks will resume automatically after the restart.")
                                    Else
                                        body.AppendLine("Action recommended: Investigate running tasks and consider restarting the service.")
                                    End If

                                    notificationManager.QueueNotification(
                                        $"LiteTask {level}: Memory usage at {privateMemoryMB} MB{If(willRestart, " - SERVICE RESTARTING", "")}",
                                        body.ToString(),
                                        If(level = "CRITICAL", Logger.LogLevel.Critical, Logger.LogLevel.Warning))

                                    ' Give the notification manager a moment to flush the email before we restart
                                    If willRestart Then
                                        Thread.Sleep(3000)
                                    End If
                                End If
                            Catch notifyEx As Exception
                                _logger.LogError($"[MemoryMonitor] Failed to send memory alert: {notifyEx.Message}")
                            End Try
                        End If

                        ' Perform the auto-restart after sending the notification (always attempted, not gated by cooldown)
                        If willRestart Then
                            InitiateServiceRestart("critical memory usage")
                        End If
                    End If
                End Using
            Catch ex As Exception
                _logger.LogError($"[MemoryMonitor] Error checking memory: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Returns the earliest NextRunTime across all enabled tasks, or DateTime.MaxValue if none.
        ''' </summary>
        Private Function GetEarliestNextRunTime() As DateTime
            Dim earliest = DateTime.MaxValue
            For Each task In _tasks.Values
                If task.Enabled AndAlso task.NextRunTime < earliest Then
                    earliest = task.NextRunTime
                End If
            Next
            Return earliest
        End Function

        ''' <summary>
        ''' Spawns a detached helper process that waits a few seconds, then restarts the
        ''' LiteTaskService via "net stop" / "net start". Because the helper is a separate
        ''' process, it survives the service stopping.
        ''' </summary>
        Private Sub InitiateServiceRestart(Optional reason As String = "critical memory usage")
            Try
                _logger.LogWarning($"[ServiceRestart] Initiating automatic service restart: {reason}")

                ' Save current tasks before restarting
                Try
                    SaveTasks()
                Catch saveEx As Exception
                    _logger.LogError($"[ServiceRestart] Error saving tasks before restart: {saveEx.Message}")
                End Try

                ' Launch a detached cmd.exe process that:
                '   1. Waits 5 seconds (gives the service time to finish logging/notification)
                '   2. Stops the LiteTaskService
                '   3. Waits 3 seconds for a clean stop
                '   4. Starts the LiteTaskService again
                ' The /c flag means cmd.exe exits after the command completes.
                ' "start /b" is not needed — cmd.exe itself is the helper process.
                Dim restartCommand = "timeout /t 5 /nobreak >nul & net stop LiteTaskService & timeout /t 3 /nobreak >nul & net start LiteTaskService"

                Dim psi As New ProcessStartInfo() With {
                    .FileName = "cmd.exe",
                    .Arguments = $"/c {restartCommand}",
                    .UseShellExecute = True,
                    .WindowStyle = ProcessWindowStyle.Hidden
                }

                ' Start the helper process, log its PID, then dispose the Process object
                ' to release the managed handle. The OS process itself continues running
                ' independently — Dispose only releases the .NET wrapper, not the process.
                Using restartProcess = Process.Start(psi)
                    _logger.LogWarning($"[ServiceRestart] Restart helper process launched (PID: {restartProcess?.Id}). Service will restart shortly.")
                End Using

            Catch ex As Exception
                _logger.LogError($"[ServiceRestart] Failed to initiate service restart: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Checks whether a daily scheduled restart is due. The restart is triggered once per day
        ''' within a 2-minute window around the configured time, provided no tasks are running
        ''' and no task is scheduled within the next 5 minutes.
        ''' </summary>
        Private Sub CheckDailyRestart(now As DateTime)
            Try
                If Not _dailyRestartEnabled Then Return

                ' Only trigger once per calendar day
                If _lastDailyRestartDate.Date = now.Date Then Return

                ' Check if we are within the 2-minute trigger window
                Dim currentTime = now.TimeOfDay
                If currentTime < _dailyRestartTime OrElse currentTime > _dailyRestartTime.Add(TimeSpan.FromMinutes(2)) Then
                    Return
                End If

                ' Safety checks: no running tasks and no imminent tasks
                Dim runningCount = _taskStates.Values.Where(Function(ts) ts.IsRunning).Count()
                If runningCount > 0 Then
                    _logger.LogInfo($"[DailyRestart] Skipped: {runningCount} task(s) still running")
                    Return
                End If

                Dim nextTaskTime = GetEarliestNextRunTime()
                Dim safeWindow = TimeSpan.FromMinutes(AUTO_RESTART_SAFE_WINDOW_MINUTES)
                If nextTaskTime <> DateTime.MaxValue AndAlso (nextTaskTime - now) <= safeWindow Then
                    _logger.LogInfo($"[DailyRestart] Skipped: next task at {nextTaskTime:HH:mm:ss} is within {AUTO_RESTART_SAFE_WINDOW_MINUTES}-minute safe window")
                    Return
                End If

                ' Mark today as restarted so we don't trigger again
                _lastDailyRestartDate = now.Date

                ' Persist the restart date to XML so a fresh service instance
                ' (after the restart) won't re-trigger within the same window
                Try
                    _xmlManager.SaveLastDailyRestartDate(now.Date)
                Catch persistEx As Exception
                    _logger.LogWarning($"[DailyRestart] Could not persist restart date: {persistEx.Message}")
                End Try

                _logger.LogWarning($"[DailyRestart] Initiating scheduled daily restart at {now:HH:mm:ss}")

                ' Re-read notification setting from XML to pick up any changes
                ' made via the GUI (which may be a separate process from the service)
                Try
                    _xmlManager.InvalidateCache()
                    Dim currentSettings = _xmlManager.GetMemoryMonitorSettings()
                    _dailyRestartNotificationEnabled = Boolean.Parse(If(currentSettings.ContainsKey("DailyRestartNotificationEnabled"), currentSettings("DailyRestartNotificationEnabled"), "True"))
                Catch settingsEx As Exception
                    _logger.LogWarning($"[DailyRestart] Could not re-read notification setting, using cached value: {settingsEx.Message}")
                End Try

                ' Send notification (only if enabled)
                If _dailyRestartNotificationEnabled Then
                    Try
                        Dim notificationManager = ApplicationContainer.GetService(Of NotificationManager)()
                        If notificationManager IsNot Nothing Then
                            Dim body As New StringBuilder()
                            body.AppendLine("LiteTask is performing its scheduled daily service restart.")
                            body.AppendLine()
                            body.AppendLine($"  Restart Time: {now:yyyy-MM-dd HH:mm:ss}")
                            body.AppendLine($"  Configured Time: {_dailyRestartTime}")
                            body.AppendLine()
                            body.AppendLine("This restart is configured to reclaim memory and handles.")
                            body.AppendLine("Scheduled tasks will resume automatically after the restart.")

                            notificationManager.QueueNotification(
                                "LiteTask: Scheduled Daily Restart",
                                body.ToString(),
                                Logger.LogLevel.Info)

                            ' Give the notification manager a moment to flush
                            Thread.Sleep(3000)
                        End If
                    Catch notifyEx As Exception
                        _logger.LogError($"[DailyRestart] Failed to send restart notification: {notifyEx.Message}")
                    End Try
                End If

                InitiateServiceRestart("scheduled daily restart")

            Catch ex As Exception
                _logger.LogError($"[DailyRestart] Error checking daily restart: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Total configured timeout for a task (sum of its actions' timeouts, since
        ''' actions run sequentially). Used to decide when a running task is beyond
        ''' recovery-by-timeout and must be forcibly killed.
        ''' </summary>
        Private Function GetEffectiveTimeout(taskName As String) As TimeSpan
            Dim task As ScheduledTask = Nothing
            If _tasks.TryGetValue(taskName, task) Then Return LockHolderPolicy.EffectiveTimeout(task.Actions)
            Return LockHolderPolicy.EffectiveTimeout(Nothing)
        End Function

        Private Sub CleanupStaleTasks()
            Try
                Dim now = DateTime.Now

                For Each taskEntry In _taskStates
                    If Not taskEntry.Value.IsRunning Then Continue For

                    Dim taskName = taskEntry.Key
                    Dim runningFor = now - taskEntry.Value.LastStartTime
                    Dim timeout = GetEffectiveTimeout(taskName)

                    ' A run within its configured timeout is not an incident, however long it
                    ' is (CleanupAbandonedMutexes logs that it is still running).
                    If runningFor <= timeout Then Continue For

                    ' Run past its timeout. Alert (repeats on a cadence while the condition
                    ' persists), but do NOT reset the running state: resetting it while the
                    ' underlying process is still alive only causes the scheduler to
                    ' re-dispatch into a held lock forever.
                    _logger.LogWarning($"Task {taskName} is past its timeout: running for {runningFor.TotalMinutes:F1} minutes, timeout {timeout.TotalMinutes:F0} minutes")
                    SendStaleTaskAlert(taskName, taskEntry.Value, timeout)

                    ' Last-resort recovery: the per-action timeouts should have fired
                    ' long ago. Kill the owning process(es), release the lock, and
                    ' reset the state so the next schedule can proceed.
                    Dim killThreshold = timeout.Add(TimeSpan.FromMinutes(STALE_KILL_GRACE_MINUTES))
                    If runningFor > killThreshold Then
                        _logger.LogError($"Task {taskName} exceeded its recovery threshold ({killThreshold.TotalMinutes:F0} minutes). Forcing recovery.")

                        Dim killedCount = _taskRunner.KillProcessesForTask(taskName)
                        _logger.LogWarning($"Forced recovery of {taskName}: killed {killedCount} process(es)")

                        ' Clear the in-process running marker so the abandoned lock
                        ' can be force-released, then release it.
                        _taskRunning.TryRemove(taskName, False)
                        TryCleanupAbandonedLock(taskName, forceRelease:=True)
                        DeleteLockOwner(taskName)

                        taskEntry.Value.IsRunning = False
                        taskEntry.Value.LastError = $"Forced recovery after {runningFor.TotalMinutes:F0} minutes (killed {killedCount} process(es))"
                        _activeMutexes.TryRemove(taskName, Nothing)
                    End If
                Next
            Catch ex As Exception
                _logger.LogError($"Error cleaning up stale tasks: {ex.Message}")
            End Try
        End Sub

        ''' Sends an email alert for a run of this process that is past its
        ''' configured timeout. The alert repeats on a configurable cadence while
        ''' the condition persists, with an escalating alert number in the
        ''' subject, so a multi-day blockage cannot hide behind a single email.
        Private Sub SendStaleTaskAlert(taskName As String, taskState As TaskState, timeout As TimeSpan)
            Try
                Dim lastAlertTime As DateTime = Nothing
                Dim now = DateTime.Now

                ' Rate-limit repeats to the configured cadence
                If _staleTaskAlerts.TryGetValue(taskName, lastAlertTime) Then
                    If (now - lastAlertTime).TotalMinutes < _staleAlertRepeatMinutes Then
                        Return
                    End If
                End If

                Dim notificationManager = ApplicationContainer.GetService(Of NotificationManager)()
                If notificationManager Is Nothing Then
                    _logger.LogWarning("NotificationManager not available for overdue task alert")
                    Return
                End If

                Dim alertNumber = _staleAlertCounts.AddOrUpdate(taskName, 1, Function(k, v) v + 1)
                Dim owner = New TaskLockOwner With {
                    .TaskName = taskName,
                    .ProcessId = Environment.ProcessId,
                    .RunStartTime = taskState.LastStartTime,
                    .TimeoutMinutes = CInt(Math.Round(timeout.TotalMinutes))
                }

                notificationManager.QueueNotification(
                    LockHolderPolicy.OverdueRunAlertSubject(taskName, alertNumber, owner, now),
                    LockHolderPolicy.OverdueRunAlertBody(taskName, alertNumber, owner, taskState.StatusMessage,
                                                         taskState.LastError, now, _staleAlertRepeatMinutes,
                                                         STALE_KILL_GRACE_MINUTES),
                    Logger.LogLevel.Error)

                _staleTaskAlerts(taskName) = now
                _logger.LogError($"Overdue task alert #{alertNumber} sent for {taskName}")

            Catch ex As Exception
                _logger.LogError($"Error sending overdue task alert for {taskName}: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Records a scheduler skip (lock unavailable or task already running).
        ''' Skipping a trigger while a run is in progress is intended. While the run
        ''' holding the lock is alive and within its configured timeout, the skips
        ''' are only logged (at most once per alert cadence). Otherwise (run past its
        ''' timeout, owning process ended, holder unknown) repeated escalating
        ''' alerts are sent so a real blockage cannot persist silently.
        ''' </summary>
        Private Sub RecordSkippedRun(taskName As String)
            Try
                Dim now = DateTime.Now
                Dim firstSkip = _skippedRunFirstTime.GetOrAdd(taskName, now)
                Dim skipCount = _skippedRunCounts.AddOrUpdate(taskName, 1, Function(k, v) v + 1)
                Dim blockedFor = now - firstSkip

                Dim ownerAlive As Boolean
                Dim owner = GetLockHolder(taskName, ownerAlive)
                Dim state = LockHolderPolicy.Classify(owner, ownerAlive, now)

                If state = LockHolderState.LongRunning Then
                    Dim lastLogged As DateTime
                    If Not _longRunSkipLogged.TryGetValue(taskName, lastLogged) OrElse
                       (now - lastLogged).TotalMinutes >= _staleAlertRepeatMinutes Then
                        _longRunSkipLogged(taskName) = now
                        _logger.LogInfo($"Task {taskName}: {skipCount} trigger(s) skipped since {firstSkip:yyyy-MM-dd HH:mm:ss} because the previous run is still in progress " &
                                        $"(running for {(now - owner.RunStartTime).TotalMinutes:F0} min, timeout {owner.TimeoutMinutes} min, reached at {owner.Deadline:yyyy-MM-dd HH:mm:ss}, process {owner.ProcessId})")
                    End If
                    Return
                End If

                ' A run of this process past its timeout is reported by CleanupStaleTasks
                If state = LockHolderState.Overdue AndAlso owner.ProcessId = Environment.ProcessId Then Return

                ' A run past its timeout is reported at once; an unidentified or ended
                ' holder only after the skips have lasted the stale threshold.
                If state <> LockHolderState.Overdue AndAlso blockedFor.TotalMinutes < STALE_TIMEOUT_MINUTES Then Return

                ' Rate-limit repeats to the configured cadence
                Dim lastAlertTime As DateTime = Nothing
                If _blockedTaskAlerts.TryGetValue(taskName, lastAlertTime) Then
                    If (now - lastAlertTime).TotalMinutes < _staleAlertRepeatMinutes Then
                        Return
                    End If
                End If

                Dim notificationManager = ApplicationContainer.GetService(Of NotificationManager)()
                If notificationManager Is Nothing Then Return

                Dim alertNumber = _staleAlertCounts.AddOrUpdate(taskName, 1, Function(k, v) v + 1)

                notificationManager.QueueNotification(
                    LockHolderPolicy.BlockedAlertSubject(taskName, alertNumber, state, owner, skipCount, now),
                    LockHolderPolicy.BlockedAlertBody(taskName, alertNumber, state, owner, firstSkip, skipCount, now,
                                                      _staleAlertRepeatMinutes, STALE_KILL_GRACE_MINUTES),
                    Logger.LogLevel.Error)

                _blockedTaskAlerts(taskName) = now
                _logger.LogError($"Blocked task alert #{alertNumber} sent for {taskName} ({state}, {skipCount} skipped runs over {blockedFor.TotalMinutes:F0} minutes)")

            Catch ex As Exception
                _logger.LogError($"Error recording skipped run for {taskName}: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Run holding the lock of a task: this process's own run when there is
        ''' one, otherwise the record written by the process holding the lock.
        ''' Nothing when the holder cannot be identified.
        ''' </summary>
        Private Function GetLockHolder(taskName As String, ByRef alive As Boolean) As TaskLockOwner
            alive = False
            Dim runningHere As Boolean = False
            Dim state As TaskState = Nothing
            If _taskRunning.TryGetValue(taskName, runningHere) AndAlso runningHere AndAlso
               _taskStates.TryGetValue(taskName, state) Then
                alive = True
                Return New TaskLockOwner With {
                    .TaskName = taskName,
                    .ProcessId = Environment.ProcessId,
                    .RunStartTime = state.LastStartTime,
                    .TimeoutMinutes = CInt(Math.Round(GetEffectiveTimeout(taskName).TotalMinutes))
                }
            End If

            Try
                Dim owner = TaskLockOwner.Read(_lockOwnerDirectory, taskName)
                If owner IsNot Nothing Then alive = owner.IsProcessAlive()
                Return owner
            Catch ex As Exception
                _logger.LogWarning($"Could not read the lock owner record of task {taskName}: {ex.Message}")
                Return Nothing
            End Try
        End Function

        ''' Writes the lock owner record of a run of this process (best effort)
        Private Sub WriteLockOwner(task As ScheduledTask, runStartTime As DateTime)
            Try
                Dim timeoutMinutes = CInt(Math.Round(LockHolderPolicy.EffectiveTimeout(task.Actions).TotalMinutes))
                TaskLockOwner.Write(_lockOwnerDirectory, TaskLockOwner.ForCurrentProcess(task.Name, runStartTime, timeoutMinutes))
            Catch ex As Exception
                _logger.LogWarning($"Could not write the lock owner record of task {task.Name}: {ex.Message}")
            End Try
        End Sub

        ''' Removes the lock owner record of this process's run (best effort)
        Private Sub DeleteLockOwner(taskName As String)
            Try
                TaskLockOwner.Delete(_lockOwnerDirectory, taskName, Environment.ProcessId)
            Catch ex As Exception
                _logger.LogWarning($"Could not remove the lock owner record of task {taskName}: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Records a dispatch deferred by the SQL readiness gate. A task that stays
        ''' gated past the stale threshold raises repeating, escalating e-mail
        ''' alerts so an outage that holds SQL-dependent tasks back for hours
        ''' cannot stay silent (before: one log warning per 30 s tick, no e-mail).
        ''' </summary>
        Private Sub RecordGatedRun(taskName As String)
            Try
                Dim now = DateTime.Now
                Dim firstGated = _gatedRunFirstTime.GetOrAdd(taskName, now)
                Dim gatedCount = _gatedRunCounts.AddOrUpdate(taskName, 1, Function(k, v) v + 1)
                Dim gatedFor = now - firstGated

                If gatedFor.TotalMinutes < STALE_TIMEOUT_MINUTES Then Return

                ' Rate-limit repeats to the configured cadence
                Dim lastAlertTime As DateTime = Nothing
                If _gatedTaskAlerts.TryGetValue(taskName, lastAlertTime) Then
                    If (now - lastAlertTime).TotalMinutes < _staleAlertRepeatMinutes Then
                        Return
                    End If
                End If

                Dim notificationManager = ApplicationContainer.GetService(Of NotificationManager)()
                If notificationManager Is Nothing Then Return

                Dim alertNumber = _staleAlertCounts.AddOrUpdate(taskName, 1, Function(k, v) v + 1)

                Dim body As New StringBuilder()
                body.AppendLine($"Task '{taskName}' is due but has been deferred by the SQL Server readiness gate (alert #{alertNumber} for this incident):")
                body.AppendLine()
                body.AppendLine($"Deferred Since: {firstGated:yyyy-MM-dd HH:mm:ss}")
                body.AppendLine($"Deferred Duration: {gatedFor.TotalMinutes:F0} minutes")
                body.AppendLine($"Deferred Ticks: {gatedCount}")
                body.AppendLine()
                body.AppendLine("SQL Server did not answer the readiness probe (see [SqlReadiness] entries in the log).")
                body.AppendLine("The task runs automatically as soon as a probe succeeds; its schedule is not advanced while deferred.")
                body.AppendLine()
                body.AppendLine($"This alert will repeat every {_staleAlertRepeatMinutes} minutes until the task runs again.")

                notificationManager.QueueNotification(
                    $"ALERT #{alertNumber}: Task Deferred - {taskName} (SQL Server not ready for {gatedFor.TotalMinutes:F0} min)",
                    body.ToString(),
                    Logger.LogLevel.Error)

                _gatedTaskAlerts(taskName) = now
                _logger.LogError($"Gated task alert #{alertNumber} sent for {taskName} ({gatedCount} deferrals over {gatedFor.TotalMinutes:F0} minutes)")

            Catch ex As Exception
                _logger.LogError($"Error recording gated run for {taskName}: {ex.Message}")
            End Try
        End Sub

        ''' Clears readiness-gate tracking once the task is dispatched or removed
        Private Sub ClearGatedTracking(taskName As String)
            _gatedRunFirstTime.TryRemove(taskName, Nothing)
            _gatedRunCounts.TryRemove(taskName, Nothing)
            _gatedTaskAlerts.TryRemove(taskName, Nothing)
        End Sub

        ''' <summary>
        ''' Advances the schedule of a task that just finished (successfully or not).
        ''' If a hot reload (CMD_RELOAD_TASKS) replaced the in-memory definition while
        ''' the run was in progress, the live entry in _tasks is a different object
        ''' from the one being executed. Advancing only the executed copy left the
        ''' live entry with the pre-run NextRunTime, and SaveTasks (which persists
        ''' the live entries) then re-dispatched the task on the next tick.
        ''' </summary>
        Private Sub AdvanceSchedule(executedTask As ScheduledTask)
            Dim live As ScheduledTask = Nothing
            _tasks.TryGetValue(executedTask.Name, live)
            If ScheduleAdvancer.Advance(executedTask, live) Then
                _logger.LogInfo($"Task {executedTask.Name} was reloaded during execution; schedule advanced on the reloaded definition (next run {live.NextRunTime:yyyy-MM-dd HH:mm:ss})")
            End If
        End Sub

        ''' Clears blockage/alert tracking after a successful run
        Private Sub ClearBlockedTracking(taskName As String)
            _skippedRunFirstTime.TryRemove(taskName, Nothing)
            _skippedRunCounts.TryRemove(taskName, Nothing)
            _blockedTaskAlerts.TryRemove(taskName, Nothing)
            _staleAlertCounts.TryRemove(taskName, Nothing)
            _longRunSkipLogged.TryRemove(taskName, Nothing)
        End Sub

        Protected Overridable Sub Dispose(disposing As Boolean)
            If Not _disposed Then
                If disposing Then
                    ' Stop the cleanup timer
                    _mutexCleanupTimer?.Dispose()
                    ' Clean up managed resources
                    For Each task In _tasks.Values
                        If TypeOf task Is IDisposable Then
                            DirectCast(task, IDisposable).Dispose()
                        End If
                    Next
                    _tasks.Clear()
                    ' Cleanup any remaining locks
                    For Each taskName In _activeMutexes.Keys
                        TryCleanupAbandonedLock(taskName, forceRelease:=True)
                    Next
                    _activeMutexes.Clear()

                    ' Dispose all SemaphoreSlim objects in _taskLocks
                    For Each kvp In _taskLocks
                        If TypeOf kvp.Value Is SemaphoreSlim Then
                            DirectCast(kvp.Value, SemaphoreSlim).Dispose()
                        End If
                    Next
                    _taskLocks.Clear()

                    ' Clear remaining tracking dictionaries
                    _taskStates.Clear()
                    _taskRunning.Clear()
                    _staleTaskAlerts.Clear()

                End If

                ' Clean up unmanaged resources
                _disposed = True
            End If
        End Sub

        Public Sub Dispose() Implements IDisposable.Dispose
            Dispose(True)
            GC.SuppressFinalize(Me)
        End Sub


        ''' Enhanced internal execution method with improved mutex handling
        ''' Returns True if the task actually executed, False if it was skipped (e.g. lock not acquired).
        Public Async Function ExecuteTaskAsync(_task As ScheduledTask) As Task(Of Boolean)
            Dim semaphoreName = _mutexBasePath & _task.Name
            Dim semaphore As Semaphore = Nothing
            Dim hasLock As Boolean = False
            Dim retryCount As Integer = 0
            Dim taskState = _taskStates.GetOrAdd(_task.Name, New TaskState())
            Dim runLog As New TaskLogCapture()
            Dim memoryBefore As MemorySnapshot? = Nothing
            Dim report As TaskRunReport = Nothing

            Try
                ' Capture every log line of this run (this async flow only) for the notification
                Logger.CurrentCapture = runLog

                ' Record acquisition attempt
                _activeMutexes.TryAdd(_task.Name, DateTime.Now)

                ' Try to acquire semaphore with retries for abandoned scenarios
                ' Using Semaphore instead of Mutex because Mutex has thread affinity:
                ' in async code, the thread that releases may differ from the one that acquired.
                ' Create the Semaphore once and reuse across retries to avoid leaking OS handles.
                Try
                    semaphore = New Semaphore(1, 1, semaphoreName)
                Catch ex As Exception
                    _logger.LogError($"Error creating semaphore for task {_task.Name}: {ex.Message}")
                End Try

                Do While semaphore IsNot Nothing AndAlso retryCount < MAX_CLEANUP_RETRIES
                    Try
                        hasLock = semaphore.WaitOne(TimeSpan.FromSeconds(MUTEX_TIMEOUT_SECONDS))

                        If hasLock Then
                            Exit Do ' Successfully acquired
                        Else
                            _logger.LogWarning($"Task {_task.Name} lock timeout (attempt {retryCount + 1}). Trying cleanup...")

                            ' Attempt to cleanup potentially abandoned lock
                            If TryCleanupAbandonedLock(_task.Name) Then
                                _logger.LogInfo($"Cleaned up abandoned lock for {_task.Name}, retrying...")
                                retryCount += 1
                                Await Task.Delay(1000) ' Brief delay before retry
                            Else
                                ' Genuine busy condition - task is actually running
                                _logger.LogInfo($"Task {_task.Name} is legitimately running. Will retry later.")
                                Exit Do
                            End If
                        End If

                    Catch ex As Exception
                        _logger.LogError($"Error acquiring lock for task {_task.Name}: {ex.Message}")
                        Exit Do
                    End Try
                Loop

                If Not hasLock Then
                    _logger.LogInfo($"Could not acquire lock for task {_task.Name} after {retryCount} retries. Will retry later.")
                    _activeMutexes.TryRemove(_task.Name, Nothing)
                    RecordSkippedRun(_task.Name)
                    Return False
                End If

                ' Update task state and tracking
                taskState.IsRunning = True
                taskState.LastStartTime = DateTime.Now
                taskState.StatusMessage = "Starting execution"
                report = New TaskRunReport(_task.Name, taskState.LastStartTime, runLog)
                memoryBefore = MemorySnapshot.Capture()
                For Each plannedAction In _task.Actions
                    report.AddAction(plannedAction.Name, plannedAction.Type.ToString())
                Next
                _activeMutexes(_task.Name) = DateTime.Now
                WriteLockOwner(_task, taskState.LastStartTime)
                _logger.LogInfo($"Lock acquired for task: {_task.Name}")
                If _taskRunning.TryAdd(_task.Name, True) Then
                    ' Flow the task name into TaskRunner (AsyncLocal) so child
                    ' processes started for this run are tracked under this task
                    ' and can be killed on timeout or stale-lock recovery.
                    _taskRunner.CurrentTaskName = _task.Name
                    Try
                        ' Get credential if needed
                        Dim credential As CredentialInfo = Nothing
                        If Not String.IsNullOrEmpty(_task.CredentialTarget) AndAlso
                   Not String.IsNullOrEmpty(_task.AccountType) Then
                            credential = _credentialManager.GetCredential(_task.CredentialTarget, _task.AccountType)
                        End If

                        Dim actionIndex = -1
                        For Each action In _task.Actions
                            action.Status = TaskActionStatus.Running
                            action.LastRunTime = DateTime.Now
                            actionIndex += 1
                            Dim actionInfo = If(actionIndex < report.Actions.Count,
                                                report.Actions(actionIndex),
                                                report.AddAction(action.Name, action.Type.ToString()))
                            actionInfo.StartTime = action.LastRunTime
                            actionInfo.Status = "Running"

                            Try
                                ' Backstop timeout: TaskRunner enforces the action's
                                ' timeout on the child process itself; this outer guard
                                ' catches the case where the execution path hangs without
                                ' the child exiting (e.g. output streams never closing),
                                ' kills the owning process and releases the lock so the
                                ' next schedule can fire.
                                Dim actionTimeout = TaskRunner.GetActionTimeout(action)
                                Dim backstopTimeout = actionTimeout.Add(TimeSpan.FromMinutes(2))
                                Dim executionTask = ExecuteTaskAction(action, credential)
                                Dim finished = Await Task.WhenAny(executionTask, Task.Delay(backstopTimeout))

                                If finished IsNot executionTask Then
                                    action.Status = TaskActionStatus.TimedOut
                                    actionInfo.Status = "TimedOut"
                                    Dim killedCount = _taskRunner.KillProcessesForTask(_task.Name)
                                    _logger.LogError($"Action {action.Name} of task {_task.Name} exceeded its {actionTimeout.TotalMinutes:F0}-minute timeout. Killed {killedCount} process(es).")
                                    Throw New System.TimeoutException($"Action {action.Name} exceeded its {actionTimeout.TotalMinutes:F0}-minute timeout (killed {killedCount} process(es))")
                                End If

                                Dim success = Await executionTask
                                If success Then
                                    action.Status = TaskActionStatus.Completed
                                    actionInfo.Status = "Completed"
                                    actionInfo.EndTime = DateTime.Now
                                    _logger.LogInfo($"Action {action.Name} completed successfully")
                                Else
                                    Throw New Exception($"Action failed: {action.Name}")
                                End If
                            Catch ex As Exception
                                action.Status = TaskActionStatus.Failed
                                If actionInfo.Status <> "TimedOut" Then actionInfo.Status = "Failed"
                                actionInfo.EndTime = DateTime.Now
                                actionInfo.ErrorMessage = ex.Message
                                _logger.LogError($"Action {action.Name} failed: {ex.Message}")

                                ' No e-mail here: the run report (real start/end times, every
                                ' action, optional log) is sent once, when the run ends.
                                If Not action.ContinueOnError Then
                                    Throw
                                End If
                            End Try
                        Next

                        report.EndTime = DateTime.Now
                        _lastRunReports(_task.Name) = report
                        If report.HasFailures Then
                            ' Only reached when the failed action(s) had ContinueOnError
                            SendRunReport($"Task Completed With Errors: {_task.Name}", report,
                                          Logger.LogLevel.Error)
                        End If

                        AdvanceSchedule(_task)
                        SaveTasks()
                        taskState.StatusMessage = "Execution completed successfully"

                        ' Make a copy of the task for the event to avoid threading issues
                        Dim taskCopy = _task.Clone()

                        ' Raise event safely
                        Try
                            Dim handler = TaskCompletedEvent
                            If handler IsNot Nothing Then
                                If System.Windows.Forms.Application.MessageLoop Then
                                    ' We're in a Windows Forms context, use Control.BeginInvoke
                                    If TypeOf handler.Target Is Control Then
                                        DirectCast(handler.Target, Control).BeginInvoke(Sub()
                                                                                            handler(Me, New TaskCompletedEventArgs(taskCopy))
                                                                                        End Sub)
                                    Else
                                        ' Use SynchronizationContext if available
                                        Dim context = SynchronizationContext.Current
                                        If context IsNot Nothing Then
                                            context.Post(Sub() handler(Me, New TaskCompletedEventArgs(taskCopy)), Nothing)
                                        Else
                                            ' Fallback to direct invocation
                                            handler(Me, New TaskCompletedEventArgs(taskCopy))
                                        End If
                                    End If
                                Else
                                    ' Not in UI context, invoke directly
                                    handler(Me, New TaskCompletedEventArgs(taskCopy))
                                End If
                            End If
                        Catch ex As Exception
                            _logger.LogError($"Error raising TaskCompleted event: {ex.Message}")
                        End Try

                    Finally
                        _taskRunner.CurrentTaskName = Nothing
                        _taskRunning.TryRemove(_task.Name, False)
                        taskState.LastEndTime = DateTime.Now
                        taskState.IsRunning = False
                        ' Clear stale/blocked alert tracking now that the task got to run
                        _staleTaskAlerts.TryRemove(_task.Name, Nothing)
                        ClearBlockedTracking(_task.Name)
                    End Try

                    Return True
                Else
                    ' Task is already tracked as running in-process (secondary guard)
                    _logger.LogWarning($"Task {_task.Name} is already running in-process, skipping.")
                    RecordSkippedRun(_task.Name)
                    Return False
                End If

            Catch ex As Exception
                _logger.LogError($"Fatal error in ExecuteTaskAsync for {_task.Name}: {ex.Message}")
                taskState.IsRunning = False
                taskState.LastError = ex.Message

                ' Always advance the schedule on failure to prevent infinite re-execution
                Try
                    AdvanceSchedule(_task)
                    SaveTasks()
                Catch schedEx As Exception
                    _logger.LogError($"Failed to update next run time for {_task.Name}: {schedEx.Message}")
                End Try

                ' Send email notification for fatal errors
                If report IsNot Nothing Then
                    If Not report.EndTime.HasValue Then report.EndTime = DateTime.Now
                    report.FatalError = ex.Message
                    report.StackTrace = ex.StackTrace
                    _lastRunReports(_task.Name) = report
                    SendRunReport($"FATAL ERROR: Task Execution Failed - {_task.Name}", report,
                                  Logger.LogLevel.Error)
                    Try
                        ' RunTaskAsync must not send a second, poorer e-mail for the same failure
                        ex.Data(NOTIFIED_EXCEPTION_KEY) = True
                    Catch
                    End Try
                Else
                    Try
                        Dim notificationManager = ApplicationContainer.GetService(Of NotificationManager)()
                        If notificationManager IsNot Nothing Then
                            Dim errorBody As New StringBuilder()
                            errorBody.AppendLine($"A fatal error occurred during task execution:")
                            errorBody.AppendLine()
                            errorBody.AppendLine($"Task Name: {_task.Name}")
                            errorBody.AppendLine($"Error Time: {DateTime.Now:yyyy-MM-dd HH:mm:ss}")
                            errorBody.AppendLine($"Error Message: {ex.Message}")
                            errorBody.AppendLine()
                            errorBody.AppendLine($"Stack Trace:")
                            errorBody.AppendLine(ex.StackTrace)

                            notificationManager.QueueNotification(
                                $"FATAL ERROR: Task Execution Failed - {_task.Name}",
                                errorBody.ToString(),
                                Logger.LogLevel.Error)
                        End If
                    Catch notifyEx As Exception
                        _logger.LogError($"Failed to send fatal error notification: {notifyEx.Message}")
                    End Try
                End If

                Throw
            Finally
                ' Cleanup in Finally block
                Try
                    If hasLock AndAlso semaphore IsNot Nothing Then
                        DeleteLockOwner(_task.Name)
                        Try
                            semaphore.Release()
                            _logger.LogInfo($"Released lock for task: {_task.Name}")
                        Catch semEx As SemaphoreFullException
                            ' Semaphore was already released
                            _logger.LogWarning($"Lock already released for task: {_task.Name}")
                        Catch semEx As ObjectDisposedException
                            ' Semaphore was already disposed
                            _logger.LogWarning($"Lock already disposed for task: {_task.Name}")
                        End Try
                    End If
                Catch ex As Exception
                    _logger.LogError($"Error during lock cleanup for {_task.Name}: {ex.Message}")
                Finally
                    ' Dispose semaphore safely
                    Try
                        semaphore?.Dispose()
                    Catch disposeEx As Exception
                        _logger.LogWarning($"Error disposing lock for {_task.Name}: {disposeEx.Message}")
                    End Try

                    _activeMutexes.TryRemove(_task.Name, Nothing)
                    Logger.CurrentCapture = Nothing
                    If taskState.IsRunning Then
                        taskState.IsRunning = False
                        taskState.StatusMessage = "Completed with cleanup"
                    End If

                    ' Optional full GC after every task (Reliability/ForceGcAfterTask), then log
                    ' what the run left behind so a growing task can be identified.
                    MemoryDiagnostics.CollectAfterTask()
                    If memoryBefore.HasValue Then
                        _logger.LogInfo($"[Memory] Task {_task.Name}: {MemoryDiagnostics.FormatDelta(memoryBefore.Value, MemorySnapshot.Capture())}")
                    End If
                End Try
            End Try
        End Function

        ' Helper method for executing individual actions
        Private Async Function ExecuteTaskAction(action As TaskAction, credential As CredentialInfo) As Task(Of Boolean)
            Return Await Task.Run(Async Function()
                                      Try
                                          Select Case action.Type
                                              Case TaskType.PowerShell
                                                  Return Await _taskRunner.ExecutePowerShellTask(action, credential)
                                              Case TaskType.Batch
                                                  Return Await _taskRunner.ExecuteBatchTask(action, credential)
                                              Case TaskType.SQL
                                                  Return Await _taskRunner.ExecuteSqlTask(action, credential)
                                              Case TaskType.Executable
                                                  Return Await _taskRunner.ExecuteExecutableTask(action, credential)
                                              Case Else
                                                  Throw New NotSupportedException($"Task type {action.Type} is not supported")
                                          End Select
                                      Catch ex As Exception
                                          _logger.LogError($"Error executing action {action.Name}: {ex.Message}")
                                          Throw
                                      End Try
                                  End Function)
        End Function

        Public Function GetAllTasks() As IEnumerable(Of ScheduledTask)
            Try
                _logger.LogInfo("Getting all tasks")

                ' First load all tasks from XML to ensure memory cache is up to date
                Dim taskNames = _xmlManager.GetAllTaskNames()
                For Each taskName In taskNames
                    If Not _tasks.ContainsKey(taskName) Then
                        Dim task = _xmlManager.LoadTask(taskName)
                        If task IsNot Nothing Then
                            _tasks(taskName) = task
                        End If
                    End If
                Next

                ' Return tasks from memory
                Return _tasks.Values.Where(Function(t) t IsNot Nothing).ToList()

            Catch ex As Exception
                _logger.LogError($"Error getting all tasks: {ex.Message}")
                _logger.LogError($"StackTrace: {ex.StackTrace}")
                Return New List(Of ScheduledTask)()
            End Try
        End Function

        Public Function GetTask(taskName As String) As ScheduledTask
            Try
                _logger.LogInfo($"Getting task: {taskName}")

                ' First try to get from memory
                Dim task As ScheduledTask = Nothing
                If _tasks.TryGetValue(taskName, task) Then
                    Return task
                End If

                ' If not in memory, try to load from XML
                task = _xmlManager.LoadTask(taskName)
                If task IsNot Nothing Then
                    ' Cache the task in memory
                    _tasks(taskName) = task
                    Return task
                End If

                _logger.LogWarning($"Task not found: {taskName}")
                Return Nothing

            Catch ex As Exception
                _logger.LogError($"Error getting task {taskName}: {ex.Message}")
                _logger.LogError($"StackTrace: {ex.StackTrace}")
                Return Nothing
            End Try
        End Function

        Public Sub LoadTasks()
            Try
                _logger.LogInfo("Loading tasks from XML file")
                Dim taskNames = _xmlManager.GetAllTaskNames()
                If taskNames.Count = 0 Then
                    _logger.LogInfo("No tasks found in the XML file")
                    Return
                End If

                For Each taskName In taskNames
                    Dim task = _xmlManager.LoadTask(taskName)
                    If task IsNot Nothing Then
                        _tasks(taskName) = task
                    End If
                Next
                _logger.LogInfo($"Successfully loaded {_tasks.Count} tasks")
            Catch ex As Exception
                _logger.LogError($"Error loading tasks: {ex.Message}")
                _logger.LogError($"StackTrace: {ex.StackTrace}")
            End Try
        End Sub

        ''' <summary>
        ''' Hot-reload entry point invoked by LiteTaskService.OnCustomCommand
        ''' after the GUI mutates settings.xml. Evicts in-memory entries for
        ''' tasks that no longer exist on disk (skipping anything currently
        ''' executing) and refreshes the rest from XML, so the service stops
        ''' resurrecting deleted tasks via SaveTasks at the next execution.
        ''' </summary>
        Public Sub ReloadTasks()
            Try
                _logger.LogInfo("Reloading tasks from XML (hot reload)")

                Dim newTaskNames = _xmlManager.GetAllTaskNames()
                Dim newNameSet = New HashSet(Of String)(newTaskNames, StringComparer.Ordinal)

                Dim removed = 0
                Dim deferred = 0
                For Each existingName In _tasks.Keys.ToList()
                    If newNameSet.Contains(existingName) Then Continue For

                    Dim isRunning As Boolean = False
                    _taskRunning.TryGetValue(existingName, isRunning)
                    If isRunning Then
                        _logger.LogWarning($"Hot reload: task '{existingName}' is running; eviction deferred to next reload")
                        deferred += 1
                        Continue For
                    End If

                    _tasks.TryRemove(existingName, Nothing)
                    _taskStates.TryRemove(existingName, Nothing)
                    _staleTaskAlerts.TryRemove(existingName, Nothing)
                    _activeMutexes.TryRemove(existingName, Nothing)
                    _pendingDispatch.TryRemove(existingName, Nothing)
                    ClearBlockedTracking(existingName)
                    ClearGatedTracking(existingName)

                    Dim removedLock As Object = Nothing
                    If _taskLocks.TryRemove(existingName, removedLock) Then
                        If TypeOf removedLock Is SemaphoreSlim Then
                            DirectCast(removedLock, SemaphoreSlim).Dispose()
                        End If
                    End If
                    removed += 1
                Next

                Dim refreshed = 0
                For Each taskName In newTaskNames
                    Dim task = _xmlManager.LoadTask(taskName)
                    If task IsNot Nothing Then
                        Dim isExecuting As Boolean = False
                        _taskRunning.TryGetValue(taskName, isExecuting)
                        If isExecuting Then
                            ' The run in progress keeps its own ScheduledTask object; when it
                            ' completes, AdvanceSchedule also advances this refreshed copy so
                            ' the persisted NextRunTime cannot fall back to the pre-run value.
                            _logger.LogWarning($"Hot reload: task '{taskName}' is executing; definition refreshed, schedule will be advanced on the refreshed copy when the run completes")
                        End If
                        _tasks(taskName) = task
                        refreshed += 1
                    End If
                Next

                _logger.LogInfo($"Hot reload complete: {refreshed} task(s) in memory, {removed} evicted, {deferred} deferred")
            Catch ex As Exception
                _logger.LogError($"Error during hot reload: {ex.Message}")
                _logger.LogError($"StackTrace: {ex.StackTrace}")
            End Try
        End Sub

        ''' <summary>
        ''' Renders a run report, appending the captured task log when
        ''' EmailSettings/IncludeTaskLog is enabled (read at send time, so a change
        ''' in Options applies without restarting the service).
        ''' </summary>
        Private Function FormatRunReport(report As TaskRunReport) As String
            Dim includeLog = False
            Dim maxLines = DEFAULT_NOTIFICATION_LOG_LINES
            Try
                Dim emailSettings = _xmlManager.GetEmailSettings()
                Dim value As String = Nothing
                If emailSettings.TryGetValue("IncludeTaskLog", value) Then Boolean.TryParse(value, includeLog)
                Dim parsedLines As Integer
                If emailSettings.TryGetValue("TaskLogMaxLines", value) AndAlso
                   Integer.TryParse(value, parsedLines) AndAlso parsedLines > 0 Then
                    maxLines = Math.Min(parsedLines, TaskLogCapture.DefaultMaxLines)
                End If
            Catch ex As Exception
                _logger.LogWarning($"Could not read task log notification settings: {ex.Message}")
            End Try
            Return report.Format(includeLog, maxLines)
        End Function

        Private Sub SendRunReport(subject As String, report As TaskRunReport, level As Logger.LogLevel)
            Try
                Dim notificationManager = ApplicationContainer.GetService(Of NotificationManager)()
                notificationManager?.QueueNotification(subject, FormatRunReport(report), level)
            Catch notifyEx As Exception
                _logger.LogError($"Failed to send run report notification for {report.TaskName}: {notifyEx.Message}")
            End Try
        End Sub

        Public Sub RemoveTask(taskName As String)
            Try
                _logger?.LogInfo($"Attempting to remove task: {taskName}")

                If String.IsNullOrEmpty(taskName) Then
                    Throw New ArgumentException("Task name cannot be null or empty", NameOf(taskName))
                End If

                ' Try to remove from memory
                Dim task As ScheduledTask = Nothing
                If _tasks.TryRemove(taskName, task) Then
                    _logger?.LogInfo($"Task {taskName} removed from scheduler cache")
                Else
                    _logger?.LogWarning($"Task {taskName} not found in scheduler cache")
                End If

                ' Clean up all associated dictionary entries to prevent memory accumulation
                _taskStates.TryRemove(taskName, Nothing)
                _taskRunning.TryRemove(taskName, Nothing)
                _staleTaskAlerts.TryRemove(taskName, Nothing)
                _activeMutexes.TryRemove(taskName, Nothing)
                _pendingDispatch.TryRemove(taskName, Nothing)
                ClearBlockedTracking(taskName)
                ClearGatedTracking(taskName)

                Dim removedLock As Object = Nothing
                If _taskLocks.TryRemove(taskName, removedLock) Then
                    ' Dispose the SemaphoreSlim if it was used as the lock object
                    If TypeOf removedLock Is SemaphoreSlim Then
                        DirectCast(removedLock, SemaphoreSlim).Dispose()
                    End If
                End If

                ' Try to remove from XML storage
                Try
                    _xmlManager.DeleteTask(taskName)
                    _logger?.LogInfo($"Task {taskName} removed from XML storage")
                Catch xmlEx As Exception
                    _logger?.LogError($"Error removing task {taskName} from XML storage: {xmlEx.Message}")
                    Throw
                End Try

            Catch ex As Exception
                _logger?.LogError($"Error removing task {taskName}: {ex.Message}")
                _logger?.LogError($"StackTrace: {ex.StackTrace}")
                Throw
            End Try
        End Sub

        ' Primary public entry point for running tasks
        Public Async Function RunTaskAsync(task As ScheduledTask) As Task
            If task Is Nothing Then
                _logger.LogError("Cannot run null task")
                Return
            End If

            Try
                _logger.LogInfo($"Starting execution of task: {task.Name}")
                Dim executed = Await ExecuteTaskAsync(task)

                If Not executed Then
                    _logger.LogWarning($"Task {task.Name} was not executed (already running or lock unavailable)")
                    Return
                End If

                ' Handle chained tasks
                If task.NextTaskId.HasValue AndAlso task.NextTaskId.Value > 0 Then
                    Dim nextTask = GetTask(task.NextTaskId.Value.ToString())
                    If nextTask IsNot Nothing Then
                        Await ExecuteTaskAsync(nextTask)
                    End If
                End If

                ' Send success notification with the real timeline of the run(s)
                Try
                    Dim notificationManager = ApplicationContainer.GetService(Of NotificationManager)()
                    If notificationManager IsNot Nothing Then
                        Dim body As New StringBuilder()
                        Dim mainReport As TaskRunReport = Nothing
                        If _lastRunReports.TryRemove(task.Name, mainReport) Then
                            body.Append(FormatRunReport(mainReport))
                        Else
                            body.AppendLine($"Task executed successfully at {DateTime.Now:yyyy-MM-dd HH:mm:ss}")
                        End If
                        If task.NextTaskId.HasValue AndAlso task.NextTaskId.Value > 0 Then
                            Dim chainedReport As TaskRunReport = Nothing
                            Dim chainedName = GetTask(task.NextTaskId.Value.ToString())?.Name
                            If chainedName IsNot Nothing AndAlso _lastRunReports.TryRemove(chainedName, chainedReport) Then
                                body.AppendLine()
                                body.AppendLine("--- Chained task ---")
                                body.Append(FormatRunReport(chainedReport))
                            End If
                        End If
                        notificationManager.QueueNotification(
                            $"Task Completed: {task.Name}",
                            body.ToString(),
                            Logger.LogLevel.Info)
                    End If
                Catch notifyEx As Exception
                    _logger.LogError($"Failed to send success notification: {notifyEx.Message}")
                End Try

            Catch ex As Exception
                _logger.LogError($"Error running task {task.Name}: {ex.Message}")
                _logger.LogError($"Stack trace: {ex.StackTrace}")

                Try
                    Dim notificationManager = ApplicationContainer.GetService(Of NotificationManager)()
                    ' ExecuteTaskAsync already sent the full run report for this failure
                    Dim alreadyNotified = ex.Data IsNot Nothing AndAlso ex.Data.Contains(NOTIFIED_EXCEPTION_KEY)
                    If notificationManager IsNot Nothing AndAlso Not alreadyNotified Then
                        notificationManager.QueueNotification(
                            $"Task Failed: {task.Name}",
                            $"Error time: {DateTime.Now:yyyy-MM-dd HH:mm:ss}{Environment.NewLine}Error: {ex.Message}{Environment.NewLine}Stack Trace: {ex.StackTrace}",
                            Logger.LogLevel.Error)
                    End If
                Catch notifyEx As Exception
                    _logger.LogError($"Failed to send error notification: {notifyEx.Message}")
                End Try

                Throw
            Finally
                ' Release the captured logs of this manual run (and of its chained task)
                _lastRunReports.TryRemove(task.Name, Nothing)
                If task.NextTaskId.HasValue AndAlso task.NextTaskId.Value > 0 Then
                    Dim chained = GetTask(task.NextTaskId.Value.ToString())
                    If chained IsNot Nothing Then _lastRunReports.TryRemove(chained.Name, Nothing)
                End If
            End Try
        End Function

        Public Sub SaveTasks()
            Try
                If _xmlManager Is Nothing Then
                    Throw New InvalidOperationException("XMLManager is not initialized")
                End If

                ' The in-memory _tasks dictionary is the source of truth. Snapshotting
                ' it directly (instead of going through GetAllTasks) prevents
                ' just-deleted tasks from being resurrected by an XML→memory merge.
                Dim currentTasks = _tasks.Values.Where(Function(t) t IsNot Nothing).ToList()
                Dim currentNames = New HashSet(Of String)(currentTasks.Select(Function(t) t.Name), StringComparer.Ordinal)

                Dim existingTaskNames = _xmlManager.GetAllTaskNames()

                For Each existingName In existingTaskNames
                    If Not currentNames.Contains(existingName) Then
                        _logger.LogInfo($"Deleting obsolete task from XML: {existingName}")
                        _xmlManager.DeleteTask(existingName)
                    End If
                Next

                For Each task In currentTasks
                    _xmlManager.SaveTask(task)
                Next

                _logger.LogInfo("Tasks saved successfully")
            Catch ex As Exception
                _logger.LogError($"Error saving tasks: {ex.Message}")
                _logger.LogError($"StackTrace: {ex.StackTrace}")
                Throw New Exception("Failed to save tasks", ex)
            End Try
        End Sub

        Public Sub UpdateTask(updatedTask As ScheduledTask)
            Try
                If updatedTask Is Nothing Then
                    Throw New ArgumentNullException(NameOf(updatedTask))
                End If

                _logger.LogInfo($"Updating task: {updatedTask.Name}")

                If Not _tasks.ContainsKey(updatedTask.Name) Then
                    Throw New ArgumentException($"Task '{updatedTask.Name}' not found")
                End If

                ' Update next run time
                updatedTask.NextRunTime = updatedTask.CalculateNextRunTime()

                ' Save to XML first so the file is the source of truth.
                _xmlManager.SaveTask(updatedTask)

                ' Reload tasks from XML so the in-memory cache matches the persisted
                ' state. LoadTasks() overwrites existing entries in place, so cleared
                ' parameter values take effect on the next scheduled run without
                ' requiring an application restart.
                LoadTasks()

                _logger.LogInfo($"Task {updatedTask.Name} updated successfully")
            Catch ex As Exception
                _logger.LogError($"Error updating task: {ex.Message}")
                Throw New Exception("Failed to update task", ex)
            End Try
        End Sub

    End Class
End Namespace
