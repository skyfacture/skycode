Option Explicit

' ============================================================
' Skycode - Kitify Production Drifter
' Usage:
'   - Run SkycodeKitify with the saved production drifter active in SOLIDWORKS.
'   - One root configuration is generated for every kit SLDASM in the source product's PDM 12-KITS folder.
'   - A sandbox source is matched read-only to the same filename in a vault 11-ROCK DRILL CADS folder.
'   - That product's sibling 12-KITS folder supplies the kits. The vault drifter is not opened or checked out.
'   - Each kit's computed PDM BOM (latest) is its canonical part list, matched by file name + referenced
'     configuration (configuration PartNo for VORING000-style parts). Parts are placed at their PDM kit
'     assembly positions; kit-assembly parts not in the BOM are discarded; an unplaceable BOM line fails.
'   - Envelope NOTE values identify matching kits; the PDM kit's own PartNo/Description are authoritative.
'   - Each kit configuration is named "<PartNo> <Description>" from the PDM kit, without
'     configuration-specific PartNo/Description; file-level expressions resolve each kit identity.
'   - Call KitifyDrifter(sourcePath, outputFolder, showMessage) to identify an open source,
'     choose an output folder, or show a completion message (off by default).
'   - Creates verified kitified output and reports in a new kitified-generated_<partno>_<yyyymmdd>_<run> folder beside
'     the source unless outputFolder is specified.
'   - SOLIDWORKS prompt settings are temporarily changed and restored afterwards; failures are written
'     to run.txt instead of a message box. Some save prompts have still been observed.
'   - The bounding-box proxy is not generated in the combined output. Canonical reference runs
'     (kitified-generated_20261111_110210) have no box in any configuration.
'   - The source assembly is not saved or restructured.
' ============================================================
' Requires the installed SOLIDWORKS type library and the PDMWorks Enterprise type library (EdmLib);
' no constants-library reference.

Private Const PART_DOCUMENT As Long = 1
Private Const ASSEMBLY_DOCUMENT As Long = 2
Private Const DEFAULT_ASSEMBLY_TEMPLATE As Long = 9
Private Const MATRIX_TOLERANCE As Double = 0.00000001
Private Const PRODUCTION_CONFIGURATION As String = "Default"
Private Const PDM_GET_MAKE_READ_ONLY As Long = 1
Private Const PDM_GET_REFERENCES As Long = 4
Private Const PDM_END_OF_LIST As Long = -2147220984
Private Const PDM_PATH_NOT_IN_VAULT As Long = -2147220949
Private Const HKEY_CURRENT_USER As Long = &H80000001
Private Const HKEY_LOCAL_MACHINE As Long = &H80000002
Private Const SW_TOGGLE_EXTREF_NO_PROMPT_OR_SAVE As Long = 15
Private Const SW_TOGGLE_SHOW_ERRORS_EVERY_REBUILD As Long = 77
Private Const SW_TOGGLE_WARN_SAVE_UPDATE_ERRORS As Long = 329
Private Const SW_TOGGLE_WARN_SAVING_REFERENCED_DOC As Long = 334
Private Const SW_TOGGLE_AUTO_DISMISS_OPEN_MESSAGES As Long = 564
Private Const SW_INT_RESOLVE_LIGHTWEIGHT As Long = 4
Private Const SW_INT_ASSEMBLY_REBUILD_ON_LOAD As Long = 81
Private Const SW_INT_REBUILD_ON_ACTIVATION As Long = 230
Private Const SW_RESPONSE_PROMPT As Long = 0
Private Const SW_RESPONSE_ALWAYS As Long = 1
Private Const SW_RESPONSE_NEVER As Long = 2
Private Const SW_REBUILD_ACTIVE_DOC As Long = 2

#If VBA7 Then
Private Declare PtrSafe Function CoRegisterMessageFilter Lib "ole32" ( _
    ByVal lpMessageFilter As LongPtr, ByRef lplpMessageFilter As LongPtr) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private mPreviousMessageFilter As LongPtr
#Else
Private Declare Function CoRegisterMessageFilter Lib "ole32" ( _
    ByVal lpMessageFilter As Long, ByRef lplpMessageFilter As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private mPreviousMessageFilter As Long
#End If
Private mMessageFilterRemoved As Boolean
Private mSavedToggles As Object
Private mSavedIntegers As Object
Private mDeclinerPid As Double
Private mDeclinerScript As String
Private mDeclinerLog As String
Private mDiscardFlag As String

Private mApp As SldWorks.SldWorks
Private mFS As Object
Private mSource As Collection
Private mPdmKits As Collection
Private mPdmVault As Object
Private mGroups As Object
Private mFolder As String
Private mRunId As String
Private mStage As String
Private mLog As Object
Private mWorking As SldWorks.ModelDoc2
Private mSourcePath As String
Private mCombinedPath As String
Private mChildPath As String
Private mPeakGeneratedDocuments As Long
Private mRootMetadata As Collection
Private mProductionRoots As Object
Private mKitRoots As Object
Private mKitGroupRoots As Object
Private mNextSuppliedId As Long

Public Sub SkycodeKitify()
    Dim result As String
    On Error GoTo Failed
    result = KitifyDrifter()
    Debug.Print "Kitified assembly verified: " & result
    Exit Sub
Failed:
    Debug.Print "Kitify FAILED: " & Err.Description
End Sub

Public Function KitifyDrifter( _
    Optional ByVal sourcePath As String = "", _
    Optional ByVal outputFolder As String = "", _
    Optional ByVal showMessage As Boolean = False) As String

    Dim source As SldWorks.ModelDoc2
    Dim original As SldWorks.ModelDoc2
    Dim result As String
    Dim snapshotPath As String
    Dim template As String
    Dim n As Object
    Dim key As Variant
    Dim failureNumber As Long
    Dim failureDescription As String
    Dim errors As Long
    Dim warnings As Long
    Dim reopened As SldWorks.ModelDoc2
    On Error GoTo Failed

    mStage = "Connecting to the running SOLIDWORKS session"
    Initialise
    mStage = "Suppressing SOLIDWORKS prompts"
    SuppressPrompts
    Set original = mApp.ActiveDoc
    mStage = "Selecting the saved production assembly"
    Set source = FindSource(sourcePath)
    mSourcePath = source.GetPathName
    CheckVisibleDocuments
    mFolder = NewOutputFolder(source.GetPathName, outputFolder)
    mRunId = Format$(Now, "yyyymmdd_hhnnss") & "_" & Hex$(CLng(Timer * 1000#))
    Set mLog = mFS.CreateTextFile(mFS.BuildPath(mFolder, "run.txt"), False, True)
    StartCheckoutDecliner
    SetDiscardSourceSavePrompts True
    LogLine "Source: " & source.GetPathName
    LogLine "Source configuration: " & source.ConfigurationManager.ActiveConfiguration.Name
    LogLine "Source initially dirty: " & CStr(source.GetSaveFlag)
    LogLine "Root kit configurations and membership: every latest SLDASM in the source product's PDM 12-KITS folder."
    LogLine "PDM kit PartNo/Description name each kit configuration and are stored on its generated kit child."

    mCombinedPath = mFS.BuildPath(mFolder, mFS.GetBaseName(mSourcePath) & _
        " kitified generated " & mRunId & ".SLDASM")
    mStage = "Creating the production-root copy before source inspection"
    If source.Extension.SaveAs3(mCombinedPath, 0, 3, Nothing, Nothing, errors, warnings) = False Or errors <> 0 Then _
        Err.Raise vbObjectError + 2453, , "Could not create production-root copy; errors=" & errors & _
        "; warnings=" & warnings
    If StrComp(source.GetPathName, mSourcePath, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 2453, , _
        "Save As Copy unexpectedly changed the source document identity."
    If warnings <> 0 Then LogLine "PRODUCTION COPY WARNING: " & warnings
    LogLine "Created production-root copy before resolving or inspecting source components: " & mCombinedPath

    Set mRootMetadata = ReadMetadata(source, source.ConfigurationManager.ActiveConfiguration.Name)
    mStage = "Mapping every production occurrence before planning kits"
    Set mSource = Snapshot(source)
    WriteTree mSource, "source-tree.csv"
    WriteLocations

    mStage = "Loading latest PDM kits from the source product's 12-KITS folder"
    Set mPdmKits = LoadPdmKits(source)

    mStage = "Planning PDM kit configurations and retained production structures"
    Set mGroups = Dictionary()
    AddGroup "ROOT", "", "ROOT", "", ""
    Set mGroups("ROOT")("metadata") = mRootMetadata
    mGroups("ROOT")("sourcePath") = source.GetPathName
    mGroups("ROOT")("sourceConfig") = source.ConfigurationManager.ActiveConfiguration.Name
    DiscoverPdmKits
    AssignDestinations
    CollectKits
    PrepareKitMetadata
    ValidateIdentityPlan
    WritePlan

    template = mApp.GetUserPreferenceStringValue(DEFAULT_ASSEMBLY_TEMPLATE)
    If mFS.FileExists(template) = False Then
        Err.Raise vbObjectError + 2401, , "Set a valid default assembly template in SOLIDWORKS."
    End If
    Set mWorking = mApp.NewDocument(template, 0, 0#, 0#)
    If mWorking Is Nothing Then Err.Raise vbObjectError + 2416, , "Could not create the working kitified assembly."
    mPeakGeneratedDocuments = 1
    CheckVisibleDocuments
    mStage = "Building independent assembly documents inside-out"
    result = BuildGroup("ROOT", template, mFS.GetBaseName(source.GetPathName))

    mStage = "Closing and reopening saved output for persistence verification"
    CloseGenerated
    Set reopened = mApp.OpenDoc6(result, ASSEMBLY_DOCUMENT, 1, "", errors, warnings)
    If reopened Is Nothing Or errors <> 0 Then Err.Raise vbObjectError + 2434, , _
        "Could not reopen saved output; errors=" & errors & "; warnings=" & warnings
    If warnings <> 0 Then LogLine "REOPEN WARNING: " & warnings
    Set mWorking = reopened
    CheckVisibleDocuments
    mStage = "Verifying reopened output against the source assembly"
    ValidateOutput result, "snapshot-"
    ValidateMetadata "snapshot-"
    ValidateAppearances
    mStage = "Cloning production and combining configuration-specific trees"
    snapshotPath = result
    result = CombineConfigurations(source)
    mStage = "Reopening and verifying the production and PDM kit configurations"
    CloseGenerated
    errors = 0
    warnings = 0
    Set reopened = mApp.OpenDoc6(result, ASSEMBLY_DOCUMENT, 1, FirstKitConfiguration(), errors, warnings)
    If reopened Is Nothing Or errors <> 0 Then Err.Raise vbObjectError + 2453, , _
        "Could not reopen combined output; errors=" & errors & "; warnings=" & warnings
    If warnings <> 0 Then LogLine "COMBINED REOPEN WARNING: " & warnings
    Set mWorking = reopened
    CheckVisibleDocuments
    ValidateConfigurations
    For Each n In mSource
        n("validated") = False
    Next n
    ShowConfiguration mWorking, PRODUCTION_CONFIGURATION
    ValidateMetadata "", True
    errors = 0
    warnings = 0
    If mWorking.Save3(1, errors, warnings) = False Or errors <> 0 Then Err.Raise vbObjectError + 2454, , _
        "Could not save combined output; errors=" & errors & "; warnings=" & warnings
    CloseGenerated
    If Not mApp.GetOpenDocumentByName(snapshotPath) Is Nothing Then _
        Err.Raise vbObjectError + 2453, , "Construction snapshot is unexpectedly still loaded: " & snapshotPath
    mFS.DeleteFile snapshotPath, True
    LogLine "Removed verified intermediate construction snapshot: " & snapshotPath
    For Each key In mGroups.Keys
        Set n = mGroups(key)
        If key <> "ROOT" And Len(n("file")) > 0 Then mApp.CloseDoc mFS.GetFileName(n("file"))
    Next key
    LogLine "Source finally dirty: " & CStr(source.GetSaveFlag)
    LogLine "Document budget PASS: maximum 2 visible documents; peak separately opened generated documents=" & _
        CStr(mPeakGeneratedDocuments) & "; saved children closed after each insertion."
    LogLine "Child component geometry remains loaded internally by SOLIDWORKS."
    LogLine "VERIFIED: " & result
    LogLine "Source file was not saved or restructured. See membership.csv and pdm-kit-comparison.csv for PDM kit membership."
    StopCheckoutDecliner
    mLog.Close
    Set mLog = Nothing
    If Not original Is Nothing Then Activate original
    RestorePrompts
    KitifyDrifter = result
    If showMessage Then MsgBox "Kitified assembly verified:" & vbCrLf & result & vbCrLf & _
        "Reports: " & mFolder & vbCrLf & _
        "Review membership.csv and pdm-kit-comparison.csv for PDM kit membership.", vbInformation, "Skycode kitify"
    Exit Function

Failed:
    failureNumber = Err.Number
    failureDescription = mStage & ": " & Err.Description
    If Len(mFolder) > 0 Then failureDescription = failureDescription & vbCrLf & _
        "Partial outputs may remain in: " & mFolder
    failureDescription = failureDescription & vbCrLf & "The source assembly has not been saved by this macro."
    Debug.Print failureDescription
    If Len(mChildPath) > 0 Then
        mApp.CloseDoc mChildPath
        mChildPath = ""
    End If
    CloseWorkingAfterFailure
    StopCheckoutDecliner
    If Not mLog Is Nothing Then
        mLog.WriteLine "FAILED: " & failureDescription
        mLog.Close
        Set mLog = Nothing
    End If
    RestorePrompts
    Err.Raise failureNumber, "Skycode.KitifyDrifter", failureDescription
End Function

Private Sub CloseWorkingAfterFailure()
    On Error Resume Next
    CloseGenerated
    Err.Clear
End Sub

Private Sub SuppressPrompts()
    Set mSavedToggles = Dictionary()
    Set mSavedIntegers = Dictionary()
    On Error Resume Next
    SetPromptToggle SW_TOGGLE_EXTREF_NO_PROMPT_OR_SAVE, True
    SetPromptToggle SW_TOGGLE_SHOW_ERRORS_EVERY_REBUILD, False
    SetPromptToggle SW_TOGGLE_WARN_SAVE_UPDATE_ERRORS, False
    SetPromptToggle SW_TOGGLE_WARN_SAVING_REFERENCED_DOC, False
    SetPromptToggle SW_TOGGLE_AUTO_DISMISS_OPEN_MESSAGES, True
    ReplacePromptInteger SW_INT_RESOLVE_LIGHTWEIGHT, SW_RESPONSE_PROMPT, SW_RESPONSE_ALWAYS
    ReplacePromptInteger SW_INT_ASSEMBLY_REBUILD_ON_LOAD, SW_RESPONSE_PROMPT, SW_RESPONSE_NEVER
    ReplacePromptInteger SW_INT_REBUILD_ON_ACTIVATION, 0, SW_REBUILD_ACTIVE_DOC
    ' An out-of-process host (Access) shows a modal "server busy" dialog during long SOLIDWORKS calls
    ' unless its OLE message filter is removed; never remove SOLIDWORKS' own filter when hosted in-process.
    If mMessageFilterRemoved = False And mApp.GetProcessID <> GetCurrentProcessId() Then
        If CoRegisterMessageFilter(0, mPreviousMessageFilter) = 0 Then mMessageFilterRemoved = True
    End If
    Err.Clear
End Sub

Private Sub SetPromptToggle(ByVal preference As Long, ByVal value As Boolean)
    Dim current As Boolean
    current = CBool(mApp.GetUserPreferenceToggle(preference) <> False)
    If current = value Then Exit Sub
    mSavedToggles.Add preference, current
    mApp.SetUserPreferenceToggle preference, value
End Sub

Private Sub ReplacePromptInteger(ByVal preference As Long, ByVal promptValue As Long, ByVal value As Long)
    Dim current As Long
    current = mApp.GetUserPreferenceIntegerValue(preference)
    If current <> promptValue Then Exit Sub
    mSavedIntegers.Add preference, current
    mApp.SetUserPreferenceIntegerValue preference, value
End Sub

Private Sub RestorePrompts()
    Dim key As Variant
#If VBA7 Then
    Dim ignored As LongPtr
#Else
    Dim ignored As Long
#End If
    On Error Resume Next
    If Not mSavedToggles Is Nothing Then
        For Each key In mSavedToggles.Keys
            mApp.SetUserPreferenceToggle CLng(key), CBool(mSavedToggles(key))
        Next key
        Set mSavedToggles = Nothing
    End If
    If Not mSavedIntegers Is Nothing Then
        For Each key In mSavedIntegers.Keys
            mApp.SetUserPreferenceIntegerValue CLng(key), CLng(mSavedIntegers(key))
        Next key
        Set mSavedIntegers = Nothing
    End If
    If mMessageFilterRemoved Then
        CoRegisterMessageFilter mPreviousMessageFilter, ignored
        mPreviousMessageFilter = 0
        mMessageFilterRemoved = False
    End If
    StopCheckoutDecliner
    Err.Clear
End Sub

' Answer No to SOLIDWORKS PDM dialogs with an explicit No button during the run.
Private Sub StartCheckoutDecliner()
    Dim script As Object
    Dim command As String
    On Error GoTo Failed
    If mDeclinerPid <> 0 Then Exit Sub
    mDeclinerScript = mFS.BuildPath(mFS.GetSpecialFolder(2), "skycode-kitify-decline-" & mRunId & ".ps1")
    mDeclinerLog = mFS.BuildPath(mFolder, "declined-checkouts.txt")
    mDiscardFlag = mFS.BuildPath(mFS.GetSpecialFolder(2), "skycode-kitify-discard-" & mRunId & ".flag")
    If mFS.FileExists(mDiscardFlag) Then mFS.DeleteFile mDiscardFlag, True
    Set script = mFS.CreateTextFile(mDeclinerScript, True, True)
    script.Write CheckoutDeclinerScript()
    script.Close
    ' Running a string scriptblock avoids depending on the PowerShell script execution policy.
    command = "powershell.exe -NoProfile -NonInteractive -WindowStyle Hidden -Command ""& ([scriptblock]::Create(" & _
        "[IO.File]::ReadAllText(" & PsQuote(mDeclinerScript) & "))) " & mApp.GetProcessID & " " & _
        GetCurrentProcessId() & " " & PsQuote(mDeclinerLog) & " " & _
        PsQuote(mFS.BuildPath(mFolder, "run.txt")) & " " & PsQuote(mDiscardFlag) & """"
    mDeclinerPid = Shell(command, vbHide)
    LogLine "PDM prompt helper started as process " & CStr(mDeclinerPid) & "; it requests No where supported" & _
        "; see declined-checkouts.txt."
    Exit Sub
Failed:
    Err.Raise Err.Number, "Skycode.StartCheckoutDecliner", _
        "Could not start the PDM prompt decliner: " & Err.Description
End Sub

' The helper answers Save Modified Documents prompts Don't Save for the whole run while this flag file exists.
' Opened kits and source subassemblies go dirty, and Save all on the "documents being closed" dialog makes
' SOLIDWORKS offer to save vault documents. Generated documents are saved explicitly by the macro.
Private Sub SetDiscardSourceSavePrompts(ByVal enabled As Boolean)
    Dim flag As Object
    If Len(mDiscardFlag) = 0 Then Exit Sub
    If enabled Then
        Set flag = mFS.CreateTextFile(mDiscardFlag, True)
        flag.Close
        LogLine "Save Modified Documents prompts are answered Don't Save for the whole run; generated documents are saved explicitly."
    ElseIf mFS.FileExists(mDiscardFlag) Then
        mFS.DeleteFile mDiscardFlag, True
    End If
End Sub

Private Sub StopCheckoutDecliner()
    Dim stream As Object
    On Error Resume Next
    If mDeclinerPid <> 0 Then
        GetObject("winmgmts:\\.\root\cimv2").Get("Win32_Process.Handle='" & CStr(mDeclinerPid) & "'").Terminate
        mDeclinerPid = 0
    End If
    If Len(mDeclinerScript) > 0 Then
        If mFS.FileExists(mDeclinerScript) Then mFS.DeleteFile mDeclinerScript, True
        mDeclinerScript = ""
    End If
    SetDiscardSourceSavePrompts False
    mDiscardFlag = ""
    If Len(mDeclinerLog) > 0 And Not mLog Is Nothing Then
        If mFS.FileExists(mDeclinerLog) Then
            Set stream = mFS.OpenTextFile(mDeclinerLog, 1, False, -2)
            Do While Not stream.AtEndOfStream
                mLog.WriteLine "PDM PROMPT HELPER: " & stream.ReadLine
            Loop
            stream.Close
        End If
        mDeclinerLog = ""
    End If
    Err.Clear
End Sub

Private Function PsQuote(ByVal value As String) As String
    PsQuote = "'" & Replace(value, "'", "''") & "'"
End Function

Private Function CheckoutDeclinerScript() As String
    Dim s As String
    s = s & "param([int]$SwPid, [int]$HostPid, [string]$LogPath, [string]$RunLog, [string]$DiscardFlag)" & vbCrLf
    s = s & "Add-Type -TypeDefinition @'" & vbCrLf
    s = s & "using System;" & vbCrLf
    s = s & "using System.Collections.Generic;" & vbCrLf
    s = s & "using System.Runtime.InteropServices;" & vbCrLf
    s = s & "using System.Text;" & vbCrLf
    s = s & "public static class SkycodeCheckoutDecliner {" & vbCrLf
    s = s & "  delegate bool EnumProc(IntPtr h, IntPtr l);" & vbCrLf
    s = s & "  [DllImport(""user32.dll"")] static extern bool EnumWindows(EnumProc f, IntPtr l);" & vbCrLf
    s = s & "  [DllImport(""user32.dll"")] static extern bool EnumChildWindows(IntPtr p, EnumProc f, IntPtr l);" & vbCrLf
    s = s & "  [DllImport(""user32.dll"")] static extern bool IsWindowVisible(IntPtr h);" & vbCrLf
    s = s & "  [DllImport(""user32.dll"")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);" & vbCrLf
    s = s & "  [DllImport(""user32.dll"")] static extern int GetDlgCtrlID(IntPtr h);" & vbCrLf
    s = s & "  [DllImport(""user32.dll"")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);" & vbCrLf
    s = s & "  [DllImport(""user32.dll"", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);" & vbCrLf
    s = s & "  [DllImport(""user32.dll"", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);" & vbCrLf
    s = s & "  public static bool IsTargetDialog(uint ownerPid, uint swPid, bool visible, string kind, string title) {" & vbCrLf
    s = s & "    return ownerPid == swPid && visible && kind == ""#32770"" &&" & vbCrLf
    s = s & "      title.Equals(""SOLIDWORKS PDM"", StringComparison.OrdinalIgnoreCase);" & vbCrLf
    s = s & "  }" & vbCrLf
    s = s & "  public static bool IsNoButton(string kind, string text) {" & vbCrLf
    s = s & "    return kind.Equals(""Button"", StringComparison.OrdinalIgnoreCase) &&" & vbCrLf
    s = s & "      text.Replace(""&"", """").Trim().Equals(""No"", StringComparison.OrdinalIgnoreCase);" & vbCrLf
    s = s & "  }" & vbCrLf
    s = s & "  public static bool IsSaveDialog(uint ownerPid, uint swPid, bool visible, string title) {" & vbCrLf
    s = s & "    return ownerPid == swPid && visible &&" & vbCrLf
    s = s & "      (title.Equals(""Save Modified Documents"", StringComparison.OrdinalIgnoreCase) ||" & vbCrLf
    s = s & "       title.Equals(""SOLIDWORKS"", StringComparison.OrdinalIgnoreCase));" & vbCrLf
    s = s & "  }" & vbCrLf
    s = s & "  public static bool IsDontSaveButton(string kind, string text) {" & vbCrLf
    s = s & "    return kind.Equals(""Button"", StringComparison.OrdinalIgnoreCase) &&" & vbCrLf
    s = s & "      text.Replace(""&"", """").Replace('\u2019', '\'').Trim().StartsWith(""Don't Save"", StringComparison.OrdinalIgnoreCase);" & vbCrLf
    s = s & "  }" & vbCrLf
    s = s & "  public static List<string> Decline(uint pid, bool discardSource) {" & vbCrLf
    s = s & "    var declined = new List<string>();" & vbCrLf
    s = s & "    EnumWindows((h, l) => {" & vbCrLf
    s = s & "      uint p; GetWindowThreadProcessId(h, out p);" & vbCrLf
    s = s & "      var c = new StringBuilder(64); GetClassName(h, c, 64);" & vbCrLf
    s = s & "      var title = new StringBuilder(256); GetWindowText(h, title, 256);" & vbCrLf
    s = s & "      bool pdm = IsTargetDialog(p, pid, IsWindowVisible(h), c.ToString(), title.ToString());" & vbCrLf
    s = s & "      bool save = discardSource && IsSaveDialog(p, pid, IsWindowVisible(h), title.ToString());" & vbCrLf
    s = s & "      if (!pdm && !save) return true;" & vbCrLf
    s = s & "      var text = new StringBuilder(); IntPtr no = IntPtr.Zero; int noCount = 0;" & vbCrLf
    s = s & "      IntPtr dontSave = IntPtr.Zero; int dontSaveCount = 0;" & vbCrLf
    s = s & "      EnumChildWindows(h, (ch, l2) => {" & vbCrLf
    s = s & "        var t = new StringBuilder(2048); GetWindowText(ch, t, 2048);" & vbCrLf
    s = s & "        var kind = new StringBuilder(64); GetClassName(ch, kind, 64);" & vbCrLf
    s = s & "        if (IsNoButton(kind.ToString(), t.ToString())) { no = ch; noCount++; }" & vbCrLf
    s = s & "        if (IsDontSaveButton(kind.ToString(), t.ToString())) { dontSave = ch; dontSaveCount++; }" & vbCrLf
    s = s & "        text.Append(t.ToString()).Append(' ');" & vbCrLf
    s = s & "        return true; }, IntPtr.Zero);" & vbCrLf
    s = s & "      var all = text.ToString();" & vbCrLf
    s = s & "      if (pdm && noCount == 1) {" & vbCrLf
    s = s & "        string prefix = PostMessage(h, 0x0111, (IntPtr)(GetDlgCtrlID(no) & 0xFFFF), no) ? ""QUEUED NO: "" : ""ERROR: Could not queue No: "";" & vbCrLf
    s = s & "        declined.Add(prefix + title + "": "" + all.Replace(""\r"", "" "").Replace(""\n"", "" "").Trim());" & vbCrLf
    s = s & "      } else if (save && dontSaveCount == 1) {" & vbCrLf
    s = s & "        string prefix = PostMessage(dontSave, 0x00F5, IntPtr.Zero, IntPtr.Zero) ? ""QUEUED DONT SAVE: "" : ""ERROR: Could not queue Don't Save: "";" & vbCrLf
    s = s & "        declined.Add(prefix + title + "": "" + all.Replace(""\r"", "" "").Replace(""\n"", "" "").Trim());" & vbCrLf
    s = s & "      }" & vbCrLf
    s = s & "      return true; }, IntPtr.Zero);" & vbCrLf
    s = s & "    return declined;" & vbCrLf
    s = s & "  }" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "'@" & vbCrLf
    ' Exit with the host or SOLIDWORKS, or if the run log goes stale, so an orphaned helper never
    ' keeps answering prompts in a later interactive session.
    s = s & "while ((Get-Process -Id $SwPid -ErrorAction SilentlyContinue) -and (Get-Process -Id $HostPid -ErrorAction SilentlyContinue)) {" & vbCrLf
    s = s & "  if ((Test-Path -LiteralPath $RunLog) -and ((Get-Date) - (Get-Item -LiteralPath $RunLog).LastWriteTime).TotalMinutes -gt 120) { break }" & vbCrLf
    s = s & "  $declined = [SkycodeCheckoutDecliner]::Decline([uint32]$SwPid, [bool](Test-Path -LiteralPath $DiscardFlag))" & vbCrLf
    s = s & "  foreach ($d in $declined) { Add-Content -LiteralPath $LogPath -Value ((Get-Date -Format s) + ' ' + $d) }" & vbCrLf
    s = s & "  if ($declined -match '^ERROR:') { break }" & vbCrLf
    s = s & "  if ($declined.Count -gt 0) { Start-Sleep -Milliseconds 1000 } else { Start-Sleep -Milliseconds 250 }" & vbCrLf
    s = s & "}" & vbCrLf
    CheckoutDeclinerScript = s
End Function

Private Sub Initialise()
    Set mApp = Nothing
    Set mFS = Nothing
    Set mSource = Nothing
    Set mPdmKits = Nothing
    Set mPdmVault = Nothing
    Set mGroups = Nothing
    Set mLog = Nothing
    Set mWorking = Nothing
    mSourcePath = ""
    mCombinedPath = ""
    mChildPath = ""
    mPeakGeneratedDocuments = 0
    Set mRootMetadata = Nothing
    Set mProductionRoots = Nothing
    Set mKitRoots = Nothing
    Set mKitGroupRoots = Nothing
    mFolder = ""
    mRunId = ""
    mNextSuppliedId = -1
    Set mFS = CreateObject("Scripting.FileSystemObject")
    Set mApp = ConnectSolidWorks()
End Sub

Private Function ConnectSolidWorks() As SldWorks.SldWorks
    Dim app As SldWorks.SldWorks
    Dim processes As Object
    Dim process As Object
    Dim wmi As Object
    Dim sessionId As Long
    Dim processId As Long
    Dim count As Long
    Dim version As String
    Dim progId As String
    Dim genericError As String
    Dim detail As String

    On Error Resume Next
    Set app = GetObject(, "SldWorks.Application")
    If Err.Number = 0 And Not app Is Nothing Then
        Set ConnectSolidWorks = app
        Exit Function
    End If
    genericError = Err.Number & " " & Err.Description
    Err.Clear
    On Error GoTo Failed

    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    sessionId = wmi.Get("Win32_Process.Handle='" & CStr(GetCurrentProcessId()) & "'").SessionId
    Set processes = wmi.ExecQuery("SELECT ProcessId, ExecutablePath FROM Win32_Process " & _
        "WHERE Name='SLDWORKS.exe' AND SessionId=" & CStr(sessionId))
    For Each process In processes
        count = count + 1
        processId = CLng(process.ProcessId)
        If Not IsNull(process.ExecutablePath) Then version = mFS.GetFileVersion(CStr(process.ExecutablePath))
    Next process
    If count <> 1 Then Err.Raise vbObjectError + 2456, , _
        "Expected exactly one running SOLIDWORKS process in this Windows session; found " & count & _
        ". Close extra instances or start SOLIDWORKS, then retry."
    If Len(version) = 0 Or InStr(version, ".") = 0 Then Err.Raise vbObjectError + 2456, , _
        "Could not determine the running SOLIDWORKS executable's version."
    progId = "SldWorks.Application." & Split(version, ".")(0)
    Set app = GetObject(, progId)
    If app Is Nothing Then Err.Raise vbObjectError + 2456, , progId & " returned no application."
    If app.GetProcessID <> processId Then Err.Raise vbObjectError + 2456, , _
        progId & " did not attach to the expected SOLIDWORKS process."
    Set ConnectSolidWorks = app
    Exit Function

Failed:
    detail = Err.Description
    Err.Raise vbObjectError + 2456, "Skycode.ConnectSolidWorks", _
        "Could not attach to the running SOLIDWORKS session. Generic connection: " & genericError & _
        ". Version-specific connection: " & detail
End Function

Private Function Dictionary() As Object
    Set Dictionary = CreateObject("Scripting.Dictionary")
    Dictionary.CompareMode = vbTextCompare
End Function

Private Function FindSource(ByVal path As String) As SldWorks.ModelDoc2
    Dim doc As SldWorks.ModelDoc2
    Dim found As SldWorks.ModelDoc2
    Dim active As SldWorks.ModelDoc2
    If Len(path) > 0 Then
        Set doc = mApp.GetFirstDocument
        Do While Not doc Is Nothing
            If doc.GetType = ASSEMBLY_DOCUMENT And Len(doc.GetPathName) > 0 Then
                If StrComp(doc.GetPathName, path, vbTextCompare) = 0 Then
                    Set found = doc
                    Exit Do
                End If
            End If
            Set doc = doc.GetNext
        Loop
    Else
        Set active = mApp.ActiveDoc
        If Not active Is Nothing Then
            If active.GetType = ASSEMBLY_DOCUMENT Then
                If Len(active.GetPathName) = 0 Then Err.Raise vbObjectError + 2403, , _
                    "Save the active production assembly before running Kitify."
                Set found = active
            End If
        End If
        If found Is Nothing Then
            Set doc = mApp.GetFirstDocument
            Do While Not doc Is Nothing
                If doc.GetType = ASSEMBLY_DOCUMENT And Len(doc.GetPathName) > 0 Then
                    If Not found Is Nothing Then Err.Raise vbObjectError + 2402, , _
                        "Activate the intended production assembly or pass its sourcePath."
                    Set found = doc
                End If
                Set doc = doc.GetNext
            Loop
        End If
    End If
    If found Is Nothing Then Err.Raise vbObjectError + 2403, , _
        "Open and activate the saved production assembly, or pass its sourcePath."
    Set FindSource = found
End Function

Private Function FindPdmKitsFolder(ByVal sourcePath As String) As String
    Dim ancestor As String
    Dim candidate As String
    Dim cadFolder As String
    Dim parent As String
    Dim folder As Object
    ancestor = mFS.GetParentFolderName(sourcePath)
    Do While Len(ancestor) > 0
        candidate = mFS.BuildPath(ancestor, "12-KITS")
        cadFolder = mFS.BuildPath(ancestor, "11-ROCK DRILL CADS")
        If mFS.FolderExists(candidate) And mFS.FolderExists(cadFolder) Then
            If StrComp(Left$(sourcePath, Len(cadFolder) + 1), cadFolder & "\", vbTextCompare) <> 0 Then
                Err.Raise vbObjectError + 2460, , _
                    "The candidate 12-KITS folder is not a sibling of the source's product CAD folder: " & candidate
            End If
            Set folder = mPdmVault.GetFolderFromPath(candidate)
            If folder Is Nothing Then Err.Raise vbObjectError + 2460, , _
                "The source-relative 12-KITS folder is not in the source PDM vault: " & candidate
            FindPdmKitsFolder = candidate
            Exit Function
        End If
        parent = mFS.GetParentFolderName(ancestor)
        If StrComp(parent, ancestor, vbTextCompare) = 0 Then Exit Do
        ancestor = parent
    Loop
    Err.Raise vbObjectError + 2460, , _
        "Could not find the source product's direct 12-KITS sibling folder beside 11-ROCK DRILL CADS: " & sourcePath
End Function

Private Function IsPdmPathMiss(ByVal failureNumber As Long, ByVal failureDescription As String) As Boolean
    IsPdmPathMiss = failureNumber = PDM_PATH_NOT_IN_VAULT Or _
        InStr(1, failureDescription, "key you specified was not found", vbTextCompare) > 0
End Function

Private Function ResolvePdmDrifter(ByVal sourcePath As String, ByRef vaultName As String) As String
    Dim failureNumber As Long
    Dim failureDescription As String
    Set mPdmVault = CreateObject("ConisioLib.EdmVault")
    On Error Resume Next
    vaultName = CStr(mPdmVault.GetVaultNameFromPath(sourcePath))
    failureNumber = Err.Number
    failureDescription = Err.Description
    Err.Clear
    On Error GoTo 0
    If failureNumber = 0 And Len(vaultName) > 0 Then
        mPdmVault.LoginAuto vaultName, 0
        ResolvePdmDrifter = sourcePath
        Exit Function
    End If
    If failureNumber <> 0 And IsPdmPathMiss(failureNumber, failureDescription) = False Then _
        Err.Raise failureNumber, "Skycode.ResolvePdmDrifter", failureDescription
    LogLine "Source is outside PDM; searching read-only auto-login vault views for " & mFS.GetFileName(sourcePath)
    ResolvePdmDrifter = FindCanonicalDrifter(sourcePath, vaultName)
End Function

Private Function AutoLoginVaultViews() As Collection
    Dim reg As Object
    Dim names As Variant
    Dim index As Long
    Dim vaultName As String
    Dim root As Variant
    Dim autoLogin As Variant
    Dim view As Object
    Dim views As New Collection
    Set reg = GetObject("winmgmts:\\.\root\default:StdRegProv")
    reg.EnumKey HKEY_LOCAL_MACHINE, _
        "SOFTWARE\SolidWorks\Applications\PDMWorks Enterprise\Databases", names
    If IsArray(names) Then
        For index = LBound(names) To UBound(names)
            vaultName = CStr(names(index))
            root = ""
            autoLogin = 0
            reg.GetStringValue HKEY_LOCAL_MACHINE, _
                "SOFTWARE\SolidWorks\Applications\PDMWorks Enterprise\Databases\" & vaultName, _
                "ShellRoot", root
            reg.GetDWORDValue HKEY_CURRENT_USER, _
                "SOFTWARE\SolidWorks\Applications\PDMWorks Enterprise\Vaults\" & vaultName, _
                "AutoLogin", autoLogin
            If Len(CStr(root & "")) > 0 And autoLogin <> 0 Then
                Set view = Dictionary()
                view.Add "name", vaultName
                view.Add "root", CStr(root)
                views.Add view
            End If
        Next index
    End If
    Set AutoLoginVaultViews = views
End Function

Private Function CanonicalKitFolder(ByVal vault As Object, ByVal filePath As String, ByVal fileName As String) As String
    Dim cadFolder As String
    Dim kitsFolder As String
    Dim folder As Object
    If StrComp(mFS.GetFileName(filePath), fileName, vbTextCompare) <> 0 Then Exit Function
    cadFolder = mFS.GetParentFolderName(filePath)
    If StrComp(mFS.GetFileName(cadFolder), "11-ROCK DRILL CADS", vbTextCompare) <> 0 Then Exit Function
    kitsFolder = mFS.BuildPath(mFS.GetParentFolderName(cadFolder), "12-KITS")
    If mFS.FolderExists(kitsFolder) = False Then Exit Function
    Set folder = vault.GetFolderFromPath(kitsFolder)
    If folder Is Nothing Then Exit Function
    CanonicalKitFolder = kitsFolder
End Function

Private Function FirstSearchResult(ByVal search As Object) As Object
    Dim failureNumber As Long
    Dim failureDescription As String
    On Error Resume Next
    Set FirstSearchResult = search.GetFirstResult
    failureNumber = Err.Number
    failureDescription = Err.Description
    Err.Clear
    On Error GoTo 0
    If failureNumber <> 0 And failureNumber <> PDM_END_OF_LIST Then _
        Err.Raise failureNumber, "Skycode.FirstSearchResult", failureDescription
End Function

Private Function NextSearchResult(ByVal search As Object) As Object
    Dim failureNumber As Long
    Dim failureDescription As String
    On Error Resume Next
    Set NextSearchResult = search.GetNextResult
    failureNumber = Err.Number
    failureDescription = Err.Description
    Err.Clear
    On Error GoTo 0
    If failureNumber <> 0 And failureNumber <> PDM_END_OF_LIST Then _
        Err.Raise failureNumber, "Skycode.NextSearchResult", failureDescription
End Function

Private Function FindCanonicalDrifter(ByVal sourcePath As String, ByRef vaultName As String) As String
    Dim views As Collection
    Dim view As Object
    Dim vault As Object
    Dim search As Object
    Dim result As Object
    Dim matches As Object
    Dim rejected As String
    Dim searched As String
    Dim loginFailures As String
    Dim fileName As String
    Dim path As String
    Dim key As Variant
    Dim failureNumber As Long
    Dim failureDescription As String
    fileName = mFS.GetFileName(sourcePath)
    Set views = AutoLoginVaultViews()
    If views.Count = 0 Then Err.Raise vbObjectError + 2460, , _
        "No auto-login SOLIDWORKS PDM vault view is available for " & fileName
    Set matches = Dictionary()
    For Each view In views
        searched = searched & CStr(view("name")) & " (" & CStr(view("root")) & "); "
        Set vault = CreateObject("ConisioLib.EdmVault")
        On Error Resume Next
        vault.LoginAuto CStr(view("name")), 0
        failureNumber = Err.Number
        failureDescription = Err.Description
        Err.Clear
        On Error GoTo 0
        If failureNumber <> 0 Or CBool(vault.IsLoggedIn <> False) = False Then
            loginFailures = loginFailures & CStr(view("name")) & ": " & failureDescription & "; "
        Else
            Set search = vault.CreateSearch
            search.FileName = fileName
            Set result = FirstSearchResult(search)
            Do While Not result Is Nothing
                path = CStr(result.Path)
                If Len(CanonicalKitFolder(vault, path, fileName)) > 0 Then
                    If matches.Exists(path) = False Then matches.Add path, vault
                ElseIf Len(path) > 0 Then
                    rejected = rejected & path & "; "
                End If
                Set result = NextSearchResult(search)
            Loop
        End If
    Next view
    If matches.Count = 1 Then
        For Each key In matches.Keys
            path = CStr(key)
        Next key
        Set mPdmVault = matches(path)
        vaultName = CStr(mPdmVault.GetVaultNameFromPath(path))
        LogLine "Matched read-only PDM drifter: " & path
        FindCanonicalDrifter = path
        Exit Function
    End If
    If matches.Count = 0 Then Err.Raise vbObjectError + 2460, , _
        "No read-only PDM drifter named " & fileName & _
        " is directly in 11-ROCK DRILL CADS beside 12-KITS. Searched: " & searched & _
        "Rejected: " & rejected & "Login: " & loginFailures
    path = ""
    For Each key In matches.Keys
        path = path & CStr(key) & "; "
    Next key
    Err.Raise vbObjectError + 2460, , "Multiple PDM drifters match " & fileName & ": " & path
End Function

Private Function OpenPdmAssembly(ByVal path As String) As SldWorks.ModelDoc2
    Dim previousVisible As Boolean
    Dim model As SldWorks.ModelDoc2
    Dim errors As Long
    Dim warnings As Long
    Dim failureNumber As Long
    Dim failureDescription As String
    previousVisible = mApp.GetDocumentVisible(ASSEMBLY_DOCUMENT)
    On Error GoTo Failed
    mApp.DocumentVisible False, ASSEMBLY_DOCUMENT
    Set model = mApp.OpenDoc6(path, ASSEMBLY_DOCUMENT, 3, "", errors, warnings)
    mApp.DocumentVisible previousVisible, ASSEMBLY_DOCUMENT
    If model Is Nothing Or errors <> 0 Then Err.Raise vbObjectError + 2461, , _
        "Could not open latest PDM kit read-only: " & path & "; errors=" & errors & "; warnings=" & warnings
    If warnings <> 0 Then LogLine "PDM KIT LOAD WARNING " & path & ": " & warnings
    If model.Visible Then Err.Raise vbObjectError + 2461, , _
        "PDM kit unexpectedly opened visibly: " & path
    Set OpenPdmAssembly = model
    Exit Function
Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    mApp.DocumentVisible previousVisible, ASSEMBLY_DOCUMENT
    Err.Raise failureNumber, "Skycode.OpenPdmAssembly", failureDescription
End Function

Private Function LoadPdmKits(ByVal source As SldWorks.ModelDoc2) As Collection
    Dim kits As New Collection
    Dim vaultName As String
    Dim folderPath As String
    Dim folder As Object
    Dim file As Object
    Dim kit As Object
    Dim model As SldWorks.ModelDoc2
    Dim nodes As Collection
    Dim node As Object
    Dim occurrences As Collection
    Dim members As Object
    Dim memberKey As Variant
    Dim bomLines As Object
    Dim discarded As Collection
    Dim position As Object
    Dim folderId As Variant
    Dim latestVersion As Variant
    Dim localVersion As Long
    Dim canonicalPath As String
    Dim path As String
    Dim fileName As String
    Dim failureNumber As Long
    Dim failureDescription As String
    Dim entry As Object
    Dim total As Long
    Dim vaultRoot As String
    Dim shadowed As Object
    Dim shadowNote As String
    canonicalPath = ResolvePdmDrifter(source.GetPathName, vaultName)
    folderPath = FindPdmKitsFolder(canonicalPath)
    Set folder = mPdmVault.GetFolderFromPath(folderPath)
    If folder Is Nothing Then Err.Raise vbObjectError + 2460, , _
        "Could not resolve the source-relative PDM kit folder: " & folderPath
    LogLine "PDM vault: " & vaultName
    LogLine "PDM canonical drifter: " & canonicalPath
    If StrComp(canonicalPath, source.GetPathName, vbTextCompare) <> 0 Then _
        LogLine "Canonical PDM drifter was not opened, saved, or checked out."
    LogLine "PDM kit folder: " & folderPath
    Set position = folder.GetFirstFilePosition
    Do
        Set file = Nothing
        On Error Resume Next
        Set file = folder.GetNextFile(position)
        failureNumber = Err.Number
        failureDescription = Err.Description
        Err.Clear
        On Error GoTo 0
        If failureNumber <> 0 Then
            If failureNumber = PDM_END_OF_LIST Then Exit Do
            Err.Raise failureNumber, "Skycode.LoadPdmKits", failureDescription
        End If
        fileName = CStr(file.Name)
        If LCase$(mFS.GetExtensionName(fileName)) = "sldasm" Then
            folderId = CLng(folder.ID)
            latestVersion = CLng(file.CurrentVersion)
            localVersion = CLng(file.GetLocalVersionNo(folderId))
            path = CStr(file.GetLocalPath(folderId))
            mStage = "Loading latest PDM kit " & fileName
            ' Late-bound GetFileCopy reports a file locked by the open source session as error 438.
            ' A cached latest copy is already readable; do not copy over files SOLIDWORKS has open.
            If localVersion <> CLng(latestVersion) Or Len(path) = 0 Or mFS.FileExists(path) = False Then
                LogLine "Fetching PDM kit version " & CStr(latestVersion) & " (local=" & CStr(localVersion) & "): " & fileName
                On Error Resume Next
                file.GetFileCopy 0, latestVersion, folderId, _
                    PDM_GET_MAKE_READ_ONLY Or PDM_GET_REFERENCES, ""
                failureNumber = Err.Number
                failureDescription = Err.Description
                Err.Clear
                On Error GoTo 0
                If failureNumber <> 0 Then Err.Raise vbObjectError + 2462, , _
                    "Could not fetch latest PDM kit " & fileName & ": " & failureDescription & _
                    " (" & CStr(failureNumber) & ")"
                localVersion = CLng(file.GetLocalVersionNo(folderId))
                path = CStr(file.GetLocalPath(folderId))
                If localVersion <> CLng(latestVersion) Or Len(path) = 0 Or mFS.FileExists(path) = False Then _
                    Err.Raise vbObjectError + 2462, , _
                    "PDM did not materialize the latest kit version and its missing references: " & fileName & _
                    "; expected=" & CStr(latestVersion) & "; local=" & CStr(localVersion) & "; path=" & path
            Else
                LogLine "Using cached latest PDM kit without recopying files open in SOLIDWORKS: " & fileName & _
                    "; version=" & CStr(localVersion)
            End If
            Set model = OpenPdmAssembly(path)
            Set nodes = Snapshot(model)
            ' SOLIDWORKS holds one document per file name, so kit references whose names match the open
            ' pack-and-go source resolve to the source copies rather than the vault files PDM's BOM describes.
            vaultRoot = CStr(mPdmVault.RootFolderPath)
            If Right$(vaultRoot, 1) <> "\" Then vaultRoot = vaultRoot & "\"
            Set shadowed = Dictionary()
            For Each node In nodes
                If Len(CStr(node("path"))) > 0 And InStr(1, CStr(node("path")), vaultRoot, vbTextCompare) <> 1 Then
                    If shadowed.Exists(CStr(node("path"))) = False Then shadowed.Add CStr(node("path")), node("instance")
                End If
            Next node
            For Each memberKey In shadowed.Keys
                LogLine "PDM kit reference resolved to an already-open non-vault document: " & fileName & _
                    "; occurrence=" & shadowed(memberKey) & "; path=" & memberKey
            Next memberKey
            Set bomLines = ReadPdmKitBom(file, fileName, model.ConfigurationManager.ActiveConfiguration.Name)
            Set members = Dictionary()
            Set occurrences = New Collection
            Set discarded = New Collection
            For Each memberKey In bomLines.Keys
                members.Add CStr(memberKey), 0&
            Next memberKey
            total = 0
            For Each node In nodes
                If IsLeaf(node) Then
                    memberKey = KitBomKey(CStr(node("path")), CStr(node("config")))
                    If bomLines.Exists(CStr(memberKey)) Then
                        If CLng(members(CStr(memberKey))) < CLng(bomLines(CStr(memberKey))("quantity")) Then
                            occurrences.Add KitBomMember(node, "PDM BOM line placed from the PDM kit assembly")
                            members(CStr(memberKey)) = CLng(members(CStr(memberKey))) + 1
                            total = total + 1
                        Else
                            node("reason") = "Exceeds the PDM BOM quantity; discarded"
                            discarded.Add node
                        End If
                    Else
                        node("reason") = "Not in the PDM BOM; discarded"
                        discarded.Add node
                    End If
                End If
            Next node
            ' PDM BOMs also list parts the kit assembly carries only as envelopes (or inside envelopes);
            ' they still have kit positions, so fill remaining PDM BOM quantities from them.
            For Each node In nodes
                If IsLeaf(node) = False And node("assembly") = False And node("suppressedChain") = False And _
                    node("placed") And mFS.FileExists(CStr(node("path"))) Then
                    memberKey = KitBomKey(CStr(node("path")), CStr(node("config")))
                    If bomLines.Exists(CStr(memberKey)) Then
                        If CLng(members(CStr(memberKey))) < CLng(bomLines(CStr(memberKey))("quantity")) Then
                            occurrences.Add KitBomMember(node, _
                                "PDM BOM line placed from an envelope occurrence in the PDM kit assembly")
                            members(CStr(memberKey)) = CLng(members(CStr(memberKey))) + 1
                            total = total + 1
                            LogLine "PDM BOM line placed from kit assembly envelope: " & fileName & _
                                "; occurrence=" & node("instance") & "; configuration=" & node("config")
                        End If
                    End If
                End If
            Next node
            For Each node In discarded
                LogLine "PDM kit assembly occurrence discarded: " & fileName & "; occurrence=" & node("instance") & _
                    "; configuration=" & node("config") & "; reason=" & node("reason")
            Next node
            shadowNote = ""
            If shadowed.Count > 0 Then shadowNote = "; " & CStr(shadowed.Count) & _
                " kit references resolved to already-open source copies outside the vault (first: " & _
                shadowed.Keys()(0) & "). The pack-and-go source differs from the latest vault version; " & _
                "refresh it from PDM and restart SOLIDWORKS."
            For Each memberKey In bomLines.Keys
                If CLng(members(CStr(memberKey))) <> CLng(bomLines(CStr(memberKey))("quantity")) Then _
                    Err.Raise vbObjectError + 2463, , _
                    "PDM kit assembly cannot reproduce its PDM BOM: " & fileName & "; line=" & _
                    bomLines(CStr(memberKey))("label") & " (" & CStr(memberKey) & "); PDM BOM=" & _
                    CStr(bomLines(CStr(memberKey))("quantity")) & "; kit assembly=" & _
                    CStr(members(CStr(memberKey))) & shadowNote
            Next memberKey
            Set kit = Dictionary()
            kit.Add "name", fileName
            kit.Add "path", path
            kit.Add "identity", Identity(path)
            kit.Add "partKey", PartKey(Identity(path))
            kit.Add "note", ReadNote(model, model.ConfigurationManager.ActiveConfiguration.Name)
            Set kit("metadata") = ReadMetadata(model, model.ConfigurationManager.ActiveConfiguration.Name)
            kit.Add "partNo", MetadataValue(kit("metadata"), "PartNo")
            kit.Add "description", MetadataValue(kit("metadata"), "Description")
            kit.Add "group", ""
            kit.Add "parent", ""
            kit.Add "sourceEnvelope", ""
            kit.Add "rootConfiguration", ""
            kit.Add "memberCount", total
            Set kit("members") = members
            Set kit("occurrences") = occurrences
            Set kit("bomLines") = bomLines
            Set kit("discarded") = discarded
            kits.Add kit
            LogLine "Read-only PDM kit: " & fileName & "; PDM BOM part occurrences=" & total & _
                "; PDM BOM lines=" & bomLines.Count & "; discarded kit assembly occurrences=" & discarded.Count
            LogDirtyDocuments "before closing PDM kit " & fileName
            mApp.CloseDoc model.GetTitle
            Set model = Nothing
            LogDirtyDocuments "after closing PDM kit " & fileName
        End If
    Loop
    If kits.Count = 0 Then Err.Raise vbObjectError + 2462, , _
        "No SLDASM kit assemblies were found in the source-relative PDM folder: " & folderPath
    Set LoadPdmKits = kits
End Function

Private Function Identity(ByVal path As String) As String
    Identity = UCase$(Replace(mFS.GetBaseName(path), "-kitified", "", 1, -1, vbTextCompare))
End Function

Private Function PartKey(ByVal value As String) As String
    Dim pattern As Object
    Dim matches As Object
    Dim match As Object
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.Pattern = "(^|[^A-Z0-9])(BG[ ]*)?([0-9]{3,4})[ -]?([0-9]{3,4})[ -]?([0-9]{2})([^0-9]|$)"
    Set matches = pattern.Execute(UCase$(value))
    If matches.Count = 0 Then Exit Function
    Set match = matches(0)
    If Len(match.SubMatches(1)) > 0 Then PartKey = "BG"
    PartKey = PartKey & match.SubMatches(2) & match.SubMatches(3) & match.SubMatches(4)
End Function

' Kit membership is exact per PDM BOM line: file name plus referenced configuration. For non-numeric
' files (VORING000 etc.) the configuration carries the configuration PartNo, so different O-rings never merge.
Private Function KitBomKey(ByVal path As String, ByVal configuration As String) As String
    KitBomKey = UCase$(mFS.GetFileName(path)) & "|" & UCase$(Trim$(configuration))
End Function

' Reads the computed PDM BOM the same way as Skycode - export kitified drifter csv.bas (AppendPdmBom).
' Late-bound IEdmBomView calls fail with "Library not registered" in 64-bit VBA; EdmLib types are required.
Private Function ReadPdmKitBom(ByVal file As Object, ByVal expectedName As String, _
    ByVal configuration As String) As Object
    Dim file7 As EdmLib.IEdmFile7
    Dim bom As EdmLib.IEdmBomView3
    Dim stream As Object
    Dim rows As Collection
    Dim header As Collection
    Dim row As Collection
    Dim indices As Object
    Dim multipliers As Object
    Dim lines As Object
    Dim line As Object
    Dim column As Variant
    Dim depthKey As Variant
    Dim rawPath As String
    Dim level As String
    Dim name As String
    Dim extension As String
    Dim partNumber As String
    Dim lineConfiguration As String
    Dim key As String
    Dim field As String
    Dim quantity As Double
    Dim depth As Long
    Dim nextDepth As Long
    Dim index As Long
    Dim r As Long
    Set file7 = file
    ' Flag 2 (latest, as the PDM BOM tab shows) rather than the export macro's As-built 3: kitify opens
    ' the latest kit versions, and As-built lists references the latest kit assemblies no longer contain.
    Set bom = file7.GetComputedBOM(1, 0, configuration, 2)
    If bom Is Nothing Then Err.Raise vbObjectError + 2463, , _
        "PDM returned no computed BOM for " & expectedName & "; configuration=" & configuration
    rawPath = mFS.BuildPath(mFS.GetSpecialFolder(2), mFS.GetTempName & ".csv")
    bom.SaveToCSV rawPath, True
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "unicode"
    stream.Open
    stream.LoadFromFile rawPath
    Set rows = ParseBomCsv(stream.ReadText)
    stream.Close
    mFS.DeleteFile rawPath, True
    If rows.Count < 2 Then Err.Raise vbObjectError + 2463, , "PDM BOM contains no root row: " & expectedName

    Set header = rows(1)
    Set indices = Dictionary()
    For index = 1 To header.Count
        field = CStr(header(index))
        If indices.Exists(field) Then Err.Raise vbObjectError + 2463, , "Duplicate PDM BOM column: " & field
        indices.Add field, index
    Next index
    For Each column In Array("Level", "File Name", "Part Number", "Configuration", "Qty")
        If indices.Exists(CStr(column)) = False Then Err.Raise vbObjectError + 2463, , _
            "Missing PDM BOM column " & CStr(column) & " in " & expectedName
    Next column

    Set lines = Dictionary()
    Set multipliers = Dictionary()
    For r = 2 To rows.Count
        Set row = rows(r)
        If row.Count <> header.Count Then Err.Raise vbObjectError + 2463, , _
            "Invalid field count in the PDM BOM of " & expectedName & " at CSV row " & CStr(r)
        level = Trim$(CStr(row(indices("Level"))))
        name = Trim$(CStr(row(indices("File Name"))))
        depth = UBound(Split(level, ".")) + 1
        If r = 2 Then
            If level <> "1" Or StrComp(name, expectedName, vbTextCompare) <> 0 Then _
                Err.Raise vbObjectError + 2463, , "PDM BOM root does not match " & expectedName
            multipliers.Add 1&, 1#
        Else
            If Left$(level, 2) <> "1." Or multipliers.Exists(depth - 1) = False Then Err.Raise vbObjectError + 2463, , _
                "Invalid PDM BOM level in " & expectedName & " at CSV row " & CStr(r) & ": " & level
            field = Trim$(CStr(row(indices("Qty"))))
            If IsNumeric(field) = False Then Err.Raise vbObjectError + 2463, , _
                "Invalid PDM BOM quantity in " & expectedName & " at CSV row " & CStr(r) & ": " & field
            quantity = CDbl(field)
            If quantity <= 0 Or quantity <> Int(quantity) Then Err.Raise vbObjectError + 2463, , _
                "Invalid PDM BOM quantity in " & expectedName & " at CSV row " & CStr(r) & ": " & field
            quantity = quantity * CDbl(multipliers(depth - 1))
            For Each depthKey In multipliers.Keys
                If CLng(depthKey) >= depth Then multipliers.Remove depthKey
            Next depthKey
            multipliers.Add depth, quantity
            lineConfiguration = Trim$(CStr(row(indices("Configuration"))))
            partNumber = Trim$(CStr(row(indices("Part Number"))))
            extension = LCase$(mFS.GetExtensionName(name))
            If extension = "sldasm" Then
                nextDepth = 0
                If r < rows.Count Then nextDepth = UBound(Split(Trim$(CStr(rows(r + 1)(indices("Level")))), ".")) + 1
                If nextDepth <= depth Then Err.Raise vbObjectError + 2463, , _
                    "PDM BOM assembly line has no child parts in " & expectedName & ": " & name & " @ " & lineConfiguration
            ElseIf extension = "sldprt" Then
                key = KitBomKey(name, lineConfiguration)
                If lines.Exists(key) = False Then
                    Set line = Dictionary()
                    line.Add "file", name
                    line.Add "configuration", lineConfiguration
                    line.Add "partNumber", partNumber
                    If Len(PartKey(mFS.GetBaseName(name))) > 0 Then
                        line.Add "label", UCase$(mFS.GetBaseName(name))
                    Else
                        line.Add "label", partNumber
                        If StrComp(partNumber, lineConfiguration, vbTextCompare) <> 0 Then _
                            LogLine "PDM BOM WARNING " & expectedName & ": non-numeric file " & name & _
                                " configuration " & lineConfiguration & " has PDM Part Number " & partNumber & _
                                "; matched by file and configuration."
                    End If
                    line.Add "quantity", 0&
                    lines.Add key, line
                ElseIf StrComp(CStr(lines(key)("partNumber")), partNumber, vbTextCompare) <> 0 Then
                    Err.Raise vbObjectError + 2463, , "PDM BOM line has conflicting part numbers in " & expectedName & _
                        ": " & name & " @ " & lineConfiguration
                End If
                lines(key)("quantity") = CLng(lines(key)("quantity")) + CLng(quantity)
            Else
                Err.Raise vbObjectError + 2463, , "Unsupported PDM BOM line in " & expectedName & ": " & name
            End If
        End If
    Next r
    If lines.Count = 0 Then Err.Raise vbObjectError + 2463, , "PDM BOM lists no parts: " & expectedName
    Set ReadPdmKitBom = lines
End Function

' Copied from Skycode - export kitified drifter csv.bas.
Private Function ParseBomCsv(ByVal text As String) As Collection
    Dim rows As New Collection
    Dim row As New Collection
    Dim value As String
    Dim ch As String
    Dim quoted As Boolean
    Dim closedQuote As Boolean
    Dim i As Long
    i = 1
    Do While i <= Len(text)
        ch = Mid$(text, i, 1)
        If quoted Then
            If ch = """" Then
                If i < Len(text) And Mid$(text, i + 1, 1) = """" Then
                    value = value & """"
                    i = i + 1
                Else
                    quoted = False
                    closedQuote = True
                End If
            Else
                value = value & ch
            End If
        ElseIf ch = "," Then
            row.Add value
            value = ""
            closedQuote = False
        ElseIf ch = vbCr Or ch = vbLf Then
            row.Add value
            rows.Add row
            Set row = New Collection
            value = ""
            closedQuote = False
            If ch = vbCr And i < Len(text) Then
                If Mid$(text, i + 1, 1) = vbLf Then i = i + 1
            End If
        ElseIf ch = """" And Len(value) = 0 And Not closedQuote Then
            quoted = True
        Else
            If closedQuote Or ch = """" Then Err.Raise vbObjectError + 2603, , "Invalid quoted field in PDM CSV."
            value = value & ch
        End If
        i = i + 1
    Loop
    If quoted Then Err.Raise vbObjectError + 2603, , "Unterminated quoted field in PDM CSV."
    If row.Count > 0 Or Len(value) > 0 Or closedQuote Then
        row.Add value
        rows.Add row
    End If
    Set ParseBomCsv = rows
End Function

Private Function NormalizeLabel(ByVal value As String) As String
    Dim pattern As Object
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.Global = True
    pattern.Pattern = "[^A-Z0-9]"
    NormalizeLabel = pattern.Replace(UCase$(Trim$(value)), "")
End Function

Private Function MetadataValue(ByVal metadata As Collection, ByVal propertyName As String) As String
    Dim entry As Object
    For Each entry In metadata
        If StrComp(CStr(entry("name")), propertyName, vbTextCompare) = 0 Then
            If Len(MetadataValue) = 0 Or CStr(entry("scope")) = "CONFIG" Then _
                MetadataValue = CStr(entry("value"))
        End If
    Next entry
End Function

Private Function FileIdentityValue(ByVal metadata As Collection, ByVal propertyName As String) As String
    Dim entry As Object
    For Each entry In metadata
        If entry("scope") = "" And StrComp(CStr(entry("name")), propertyName, vbTextCompare) = 0 Then
            If CLng(entry("type")) <> 30 Then Err.Raise vbObjectError + 2453, , _
                "Production file-level " & propertyName & " must be a text property."
            FileIdentityValue = CStr(entry("value"))
            Exit Function
        End If
    Next entry
End Function

Private Function IsIdentityHelper(ByVal name As String) As Boolean
    IsIdentityHelper = (StrComp(name, "KitPartNo", vbTextCompare) = 0 Or _
        StrComp(name, "KitDescription", vbTextCompare) = 0)
End Function

Private Sub ValidateIdentityPlan()
    Dim entry As Object
    Dim group As Object
    Dim key As Variant
    Dim name As Variant
    For Each entry In mRootMetadata
        If IsIdentityHelper(CStr(entry("name"))) Then Err.Raise vbObjectError + 2453, , _
            "Production metadata uses reserved identity helper property: " & entry("name")
    Next entry
    For Each name In Array("PartNo", "Description")
        If Len(Trim$(FileIdentityValue(mRootMetadata, CStr(name)))) = 0 Then _
            Err.Raise vbObjectError + 2453, , "Missing production file-level identity: " & name
    Next name
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            For Each name In Array("PartNo", "Description")
                If Len(Trim$(MetadataValue(group("metadata"), CStr(name)))) = 0 Then _
                    Err.Raise vbObjectError + 2453, , "Missing kit identity: " & _
                    group("pdmIdentity") & "; " & name
            Next name
        End If
    Next key
End Sub

Private Function NewOutputFolder(ByVal sourcePath As String, ByVal requested As String) As String
    Dim parent As String
    Dim candidate As String
    Dim run As Long
    Dim folderPrefix As String
    If Len(requested) > 0 Then
        candidate = mFS.GetAbsolutePathName(requested)
        If mFS.FolderExists(candidate) Or mFS.FileExists(candidate) Then
            Err.Raise vbObjectError + 2406, , "Output folder must not already exist: " & candidate
        End If
    Else
        parent = mFS.GetParentFolderName(sourcePath)
        folderPrefix = "kitified-generated_" & mFS.GetBaseName(sourcePath) & "_" & Format$(Now, "yyyymmdd") & "_"
        run = HighestRunNumber(parent, folderPrefix) + 1
        candidate = mFS.BuildPath(parent, folderPrefix & CStr(run))
        Do While mFS.FolderExists(candidate) Or mFS.FileExists(candidate)
            run = run + 1
            candidate = mFS.BuildPath(parent, folderPrefix & CStr(run))
        Loop
    End If
    mFS.CreateFolder candidate
    NewOutputFolder = candidate
End Function

Private Function HighestRunNumber(ByVal parent As String, ByVal folderPrefix As String) As Long
    Dim item As Object
    Dim suffix As String
    For Each item In mFS.GetFolder(parent).SubFolders
        If Left$(item.Name, Len(folderPrefix)) = folderPrefix Then
            suffix = Mid$(item.Name, Len(folderPrefix) + 1)
            If Len(suffix) > 0 And Not suffix Like "*[!0-9]*" Then
                If CLng(suffix) > HighestRunNumber Then HighestRunNumber = CLng(suffix)
            End If
        End If
    Next item
End Function

Private Function Snapshot(ByVal model As SldWorks.ModelDoc2) As Collection
    Dim assembly As SldWorks.AssemblyDoc
    Dim root As SldWorks.Component2
    Dim nodes As New Collection
    Dim status As Long
    Set assembly = model
    Activate model
    status = assembly.ResolveAllLightWeightComponents(False)
    LogLine "Resolve lightweight status (" & model.GetTitle & "): " & CStr(status)
    Set root = model.ConfigurationManager.ActiveConfiguration.GetRootComponent3(True)
    If root Is Nothing Then Err.Raise vbObjectError + 2407, , "Assembly root is unavailable: " & model.GetTitle
    WalkChildren root, 0, False, nodes
    If nodes.Count = 0 Then Err.Raise vbObjectError + 2408, , "Assembly tree is empty: " & model.GetTitle
    Set Snapshot = nodes
End Function

Private Sub WalkChildren(ByVal parent As SldWorks.Component2, ByVal parentId As Long, _
    ByVal excluded As Boolean, ByVal nodes As Collection)
    Dim children As Variant
    Dim item As Variant
    Dim component As SldWorks.Component2
    Dim model As SldWorks.ModelDoc2
    Dim transform As SldWorks.MathTransform
    Dim n As Object
    Dim id As Long
    children = parent.GetChildren
    If IsEmpty(children) Then Exit Sub
    For Each item In children
        Set component = item
        Set n = Dictionary()
        id = nodes.Count + 1
        n.Add "id", id
        n.Add "parent", parentId
        n.Add "instance", component.Name2
        n.Add "path", component.GetPathName
        n.Add "identity", Identity(CStr(n("path")))
        n.Add "partKey", PartKey(CStr(n("identity")))
        n.Add "config", component.ReferencedConfiguration
        n.Add "suppressed", CBool(component.IsSuppressed <> False)
        n.Add "envelope", CBool(component.IsEnvelope <> False)
        n.Add "excluded", CBool(excluded Or n("suppressed") Or n("envelope"))
        n.Add "suppressedChain", n("suppressed")
        If parentId > 0 Then n("suppressedChain") = CBool(n("suppressed") Or nodes(parentId)("suppressedChain"))
        n.Add "assembly", CBool(LCase$(mFS.GetExtensionName(n("path"))) = "sldasm")
        n.Add "note", ""
        n.Add "category", ""
        n.Add "destination", ""
        n.Add "validated", False
        n.Add "inKit", False
        n.Add "fixed", CBool(component.IsFixed <> False)
        n.Add "reason", ""
        Set model = component.GetModelDoc2
        If n("excluded") = False Then
            If model Is Nothing Then Err.Raise vbObjectError + 2409, , _
                "Unresolved active component: " & component.Name2
            If model.GetType <> 1 And model.GetType <> ASSEMBLY_DOCUMENT Then _
                Err.Raise vbObjectError + 2410, , "Unsupported component: " & component.Name2
            If Len(n("path")) = 0 Or mFS.FileExists(n("path")) = False Then _
                Err.Raise vbObjectError + 2411, , "Save/resolve external component: " & component.Name2
        End If
        If Not model Is Nothing Then n("note") = ReadNote(model, CStr(n("config")))
        If n("assembly") And n("excluded") = False Then _
            Set n("metadata") = ReadMetadata(model, CStr(n("config")))
        n("category") = Category(CStr(n("note")))
        Set transform = component.Transform2
        If transform Is Nothing Then
            If n("excluded") = False Then Err.Raise vbObjectError + 2412, , _
                "No installed transform: " & component.Name2
            n.Add "matrix", IdentityMatrix()
            n.Add "placed", False
        Else
            n.Add "matrix", transform.ArrayData
            n.Add "placed", True
        End If
        nodes.Add n
        WalkChildren component, id, CBool(n("excluded")), nodes
    Next item
End Sub

Private Function ReadNote(ByVal model As SldWorks.ModelDoc2, ByVal config As String) As String
    Dim manager As SldWorks.CustomPropertyManager
    Dim raw As String
    Dim resolved As String
    Dim wasResolved As Boolean
    Dim linked As Boolean
    Set manager = model.Extension.CustomPropertyManager(config)
    manager.Get6 "NOTE", False, raw, resolved, wasResolved, linked
    If Len(Trim$(resolved)) = 0 Then resolved = raw
    If Len(Trim$(resolved)) = 0 And Len(config) > 0 Then
        Set manager = model.Extension.CustomPropertyManager("")
        manager.Get6 "NOTE", False, raw, resolved, wasResolved, linked
        If Len(Trim$(resolved)) = 0 Then resolved = raw
    End If
    ReadNote = Trim$(resolved)
End Function

Private Function IsSourceProperty(ByVal name As String) As Boolean
    Select Case UCase$(name)
        Case "SKYCODE.KIND", "SKYCODE.CATEGORY", "SKYCODE.PROVENANCE", "SKYCODE.GENERATED"
            IsSourceProperty = False
        Case Else
            IsSourceProperty = True
    End Select
End Function

Private Function ReadMetadata(ByVal model As SldWorks.ModelDoc2, ByVal config As String, _
    Optional ByVal excludeIdentityHelpers As Boolean = False) As Collection
    Dim result As New Collection
    Dim manager As SldWorks.CustomPropertyManager
    Dim scope As Variant
    Dim names As Variant
    Dim name As Variant
    Dim entry As Object
    Dim raw As String
    Dim resolved As String
    Dim wasResolved As Boolean
    Dim linked As Boolean
    Dim status As Long
    For Each scope In Array("", config)
        Set manager = model.Extension.CustomPropertyManager(CStr(scope))
        names = manager.GetNames
        If IsArray(names) Then
            For Each name In names
                If IsSourceProperty(CStr(name)) And _
                    (excludeIdentityHelpers = False Or IsIdentityHelper(CStr(name)) = False) Then
                    status = manager.Get6(CStr(name), False, raw, resolved, wasResolved, linked)
                    If status = 1 Or (linked And wasResolved = False) Then _
                        Err.Raise vbObjectError + 2448, , "Cannot resolve source metadata: " & _
                        model.GetPathName & "; configuration=" & config & "; property=" & name
                    If Len(resolved) = 0 Then resolved = raw
                    Set entry = Dictionary()
                    entry.Add "scope", CStr(IIf(Len(scope) = 0, "", "CONFIG"))
                    entry.Add "name", CStr(name)
                    entry.Add "type", manager.GetType2(CStr(name))
                    entry.Add "value", resolved
                    result.Add entry
                End If
            Next name
        End If
    Next scope
    Set ReadMetadata = result
End Function

Private Sub ApplyMetadata(ByVal model As SldWorks.ModelDoc2, ByVal metadata As Collection)
    Dim manager As SldWorks.CustomPropertyManager
    Dim scope As Variant
    Dim names As Variant
    Dim name As Variant
    Dim entry As Object
    Dim config As String
    config = model.ConfigurationManager.ActiveConfiguration.Name
    For Each scope In Array("", config)
        Set manager = model.Extension.CustomPropertyManager(CStr(scope))
        names = manager.GetNames
        If IsArray(names) Then
            For Each name In names
                If IsSourceProperty(CStr(name)) Then
                    If manager.Delete2(CStr(name)) <> 0 Then Err.Raise vbObjectError + 2449, , _
                        "Could not clear previous working-document metadata: " & name
                End If
            Next name
        End If
    Next scope
    For Each entry In metadata
        scope = ""
        If entry("scope") = "CONFIG" Then scope = config
        Set manager = model.Extension.CustomPropertyManager(CStr(scope))
        If manager.Add3(CStr(entry("name")), CLng(entry("type")), CStr(entry("value")), 2) <> 0 Then _
            Err.Raise vbObjectError + 2449, , "Could not preserve source metadata: " & entry("name")
    Next entry
End Sub

Private Sub ValidateMetadata(Optional ByVal reportPrefix As String = "", Optional ByVal rootOnly As Boolean = False)
    Dim report As Object
    Dim key As Variant
    Dim group As Object
    Dim model As SldWorks.ModelDoc2
    Dim actual As Collection
    Dim expected As Collection
    Dim values As Object
    Dim entry As Object
    Dim found As Object
    Dim propertyKey As String
    Dim name As Variant
    Dim present As Boolean
    Dim count As Long
    Dim missingStatus As String
    Set report = NewCsvReport()
    WriteCsvLine report, "Group,GeneratedAssembly,Scope,Property,SourceFile,SourceConfiguration,ExpectedValue,ActualValue,Type,Status"
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If (key = "ROOT" Or group("count") > 0 Or group("kind") = "KIT") And _
            (rootOnly = False Or key = "ROOT") Then
            Set model = mApp.GetOpenDocumentByName(group("file"))
            If model Is Nothing Then Err.Raise vbObjectError + 2450, , "Generated metadata document is not loaded: " & key
            Set expected = group("metadata")
            Set actual = ReadMetadata(model, CStr(group("configuration")), _
                CBool(rootOnly And key = "ROOT"))
            If actual.Count <> expected.Count Then Err.Raise vbObjectError + 2450, , _
                "Missing or leaked identity properties in generated group: " & key
            Set values = Dictionary()
            For Each entry In actual
                values.Add entry("scope") & "|" & entry("name"), entry
            Next entry
            For Each entry In expected
                propertyKey = entry("scope") & "|" & entry("name")
                If values.Exists(propertyKey) = False Then Err.Raise vbObjectError + 2450, , _
                    "Missing preserved property in group " & key & ": " & propertyKey
                Set found = values(propertyKey)
                If found("value") <> entry("value") Or found("type") <> entry("type") Then _
                    Err.Raise vbObjectError + 2450, , "Changed metadata in group " & key & ": " & propertyKey
                WriteCsvLine report, Csv(CStr(key)) & "," & Csv(group("file")) & "," & Csv(entry("scope")) & "," & _
                    Csv(entry("name")) & "," & Csv(group("sourcePath")) & "," & Csv(group("sourceConfig")) & "," & _
                    Csv(entry("value")) & "," & Csv(found("value")) & "," & entry("type") & ",PASS"
                count = count + 1
            Next entry
            If group("kind") <> "COLLECTION" Then
                For Each name In Array("PartNo", "Description")
                    present = False
                    For Each entry In expected
                        If StrComp(entry("name"), CStr(name), vbTextCompare) = 0 And _
                            Len(Trim$(entry("value"))) > 0 Then present = True
                    Next entry
                    If present = False Then
                        missingStatus = "SOURCE_MISSING"
                        If group("kind") = "KIT" Then
                            missingStatus = "PDM_KIT_METADATA_MISSING"
                            LogLine "PDM KIT METADATA MISSING: " & key & "; " & name
                        Else
                            LogLine "IDENTITY METADATA MISSING: " & key & "; " & name & "; " & group("sourcePath")
                        End If
                        WriteCsvLine report, Csv(CStr(key)) & "," & Csv(group("file")) & ",effective," & Csv(CStr(name)) & "," & _
                            Csv(group("sourcePath")) & "," & Csv(group("sourceConfig")) & ",,,," & missingStatus
                    End If
                Next name
            End If
        End If
    Next key
    SaveCsvReport report, reportPrefix & "metadata.csv"
    LogLine "Metadata preservation PASS: " & count & _
        " properties retain scope, type and resolved value after reopen; category kits have no invented service number."
End Sub

Private Sub AddTextMetadata(ByVal metadata As Collection, ByVal name As String, ByVal value As String)
    Dim entry As Object
    Set entry = Dictionary()
    entry.Add "scope", ""
    entry.Add "name", name
    entry.Add "type", 30&
    entry.Add "value", value
    metadata.Add entry
End Sub

Private Sub SetTextMetadata(ByVal metadata As Collection, ByVal name As String, ByVal value As String)
    Dim entry As Object
    Dim found As Boolean
    For Each entry In metadata
        If StrComp(CStr(entry("name")), name, vbTextCompare) = 0 Then
            entry("value") = value
            found = True
        End If
    Next entry
    If found = False Then AddTextMetadata metadata, name, value
End Sub

Private Sub NormalizeKitIdentityProperty(ByVal metadata As Collection, ByVal name As String, ByVal value As String)
    Dim i As Long
    Dim entry As Object
    Dim present As Boolean
    For i = metadata.Count To 1 Step -1
        Set entry = metadata(i)
        If StrComp(CStr(entry("name")), name, vbTextCompare) = 0 Then
            present = True
            metadata.Remove i
        End If
    Next i
    If present Then AddTextMetadata metadata, name, value
End Sub

Private Function KitMetadata(ByVal provenance As String) As Collection
    Dim metadata As New Collection
    Dim pattern As Object
    Dim matches As Object
    Dim normalized As String
    Dim partNo As String
    Dim description As String
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.Global = True
    pattern.Pattern = "\s+"
    normalized = Trim$(pattern.Replace(provenance, " "))
    pattern.Global = False
    pattern.Pattern = "-[0-9]+$"
    normalized = pattern.Replace(normalized, "")
    pattern.Pattern = "^((BG\s*)?[0-9]{3,4}(\s+[0-9]{2,4}){1,2})\s+(.+)$"
    Set matches = pattern.Execute(normalized)
    If matches.Count <> 1 Then Err.Raise vbObjectError + 2454, , _
        "Cannot split envelope provenance into PartNo and Description: " & provenance
    partNo = Trim$(matches(0).SubMatches(0))
    description = Trim$(matches(0).SubMatches(3))
    If Len(partNo) = 0 Or Len(description) = 0 Then Err.Raise vbObjectError + 2454, , _
        "Envelope provenance has an empty PartNo or Description: " & provenance
    AddTextMetadata metadata, "PartNo", partNo
    AddTextMetadata metadata, "Description", description
    Set KitMetadata = metadata
End Function

Private Sub PrepareKitMetadata()
    Dim kit As Object
    Dim group As Object
    Dim envelope As Collection
    Dim partNo As String
    Dim description As String
    Dim envelopePartNo As String
    Dim envelopeDescription As String
    Dim configName As String
    Dim usedNames As Object
    Set usedNames = Dictionary()
    For Each kit In mPdmKits
        Set group = mGroups(CStr(kit("group")))
        partNo = SingleSpaced(MetadataValue(group("metadata"), "PartNo"))
        description = SingleSpaced(MetadataValue(group("metadata"), "Description"))
        Set envelope = Nothing
        If Len(CStr(group("sourceEnvelope"))) > 0 Then Set envelope = TryKitMetadata(CStr(group("provenance")))
        If Not envelope Is Nothing Then
            envelopePartNo = MetadataValue(envelope, "PartNo")
            envelopeDescription = MetadataValue(envelope, "Description")
            If Len(partNo) = 0 Then
                partNo = envelopePartNo
                SetTextMetadata group("metadata"), "PartNo", partNo
                LogLine "PDM KIT METADATA MISSING: " & kit("name") & "; PartNo taken from envelope NOTE: " & partNo
            ElseIf NormalizeLabel(partNo) <> NormalizeLabel(envelopePartNo) Then
                LogLine "ENVELOPE NOTE DIFFERS FROM PDM KIT PartNo (PDM used): " & kit("name") & _
                    "; PDM=" & partNo & "; NOTE=" & envelopePartNo
            End If
            If Len(description) = 0 Then
                description = envelopeDescription
                SetTextMetadata group("metadata"), "Description", description
                LogLine "PDM KIT METADATA MISSING: " & kit("name") & "; Description taken from envelope NOTE: " & description
            ElseIf NormalizeLabel(description) <> NormalizeLabel(envelopeDescription) Then
                LogLine "ENVELOPE NOTE DIFFERS FROM PDM KIT Description (PDM used): " & kit("name") & _
                    "; PDM=" & description & "; NOTE=" & envelopeDescription
            End If
        End If
        NormalizeKitIdentityProperty group("metadata"), "PartNo", partNo
        NormalizeKitIdentityProperty group("metadata"), "Description", description
        If Len(partNo) = 0 Then
            partNo = mFS.GetBaseName(CStr(kit("name")))
            LogLine "PDM KIT METADATA MISSING: " & kit("name") & "; PartNo; configuration uses the PDM filename."
        End If
        If Len(description) = 0 Then LogLine "PDM KIT METADATA MISSING: " & kit("name") & "; Description"
        configName = ConfigurationName(Trim$(partNo & " " & description))
        If StrComp(configName, PRODUCTION_CONFIGURATION, vbTextCompare) = 0 Or usedNames.Exists(configName) Then _
            Err.Raise vbObjectError + 2464, , _
            "PDM kit configuration name is duplicated or reserved: " & configName
        usedNames.Add configName, True
        group("rootConfiguration") = configName
        group("configPartNo") = partNo
        group("configDescription") = description
        kit("rootConfiguration") = configName
        LogLine "Planned PDM kit configuration: " & configName & " -> " & kit("name")
    Next kit
End Sub

Private Function TryKitMetadata(ByVal provenance As String) As Collection
    On Error Resume Next
    Set TryKitMetadata = KitMetadata(provenance)
    If Err.Number <> 0 Then
        LogLine "Envelope NOTE cannot be split into PartNo/Description; PDM kit values used: " & provenance
        Set TryKitMetadata = Nothing
    End If
    Err.Clear
End Function

Private Function SingleSpaced(ByVal value As String) As String
    Dim pattern As Object
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.Global = True
    pattern.Pattern = "\s+"
    SingleSpaced = Trim$(pattern.Replace(value, " "))
End Function

Public Sub TestKitifyMetadata()
    Dim metadata As Collection
    Dim entry As Object
    Set metadata = KitMetadata(" 7372" & vbTab & "1045  03 RDX5 IB SEAL KIT-12 ")
    Set entry = metadata(1)
    If entry("value") <> "7372 1045 03" Then Err.Raise vbObjectError + 2454, , "Kit PartNo split regression."
    Set entry = metadata(2)
    If entry("value") <> "RDX5 IB SEAL KIT" Then Err.Raise vbObjectError + 2454, , "Kit Description split regression."
    Set metadata = KitMetadata("BG 007 731 31 DRIFTER KIT")
    Set entry = metadata(1)
    If entry("value") <> "BG 007 731 31" Then Err.Raise vbObjectError + 2454, , "BG PartNo split regression."
    Set entry = metadata(2)
    If entry("value") <> "DRIFTER KIT" Then Err.Raise vbObjectError + 2454, , "BG Description split regression."
    Set metadata = New Collection
    AddTextMetadata metadata, "PartNo", "file identity"
    Set entry = Dictionary()
    entry.Add "scope", "CONFIG"
    entry.Add "name", "PARTNO"
    entry.Add "type", 30&
    entry.Add "value", "configuration identity"
    metadata.Add entry
    NormalizeKitIdentityProperty metadata, "PartNo", MetadataValue(metadata, "PartNo")
    If metadata.Count <> 1 Then Err.Raise vbObjectError + 2454, , "Kit identity scope normalization count regression."
    Set entry = metadata(1)
    If entry("scope") <> "" Or entry("value") <> "configuration identity" Then _
        Err.Raise vbObjectError + 2454, , "Kit identity scope normalization value regression."
    NormalizeKitIdentityProperty metadata, "Description", ""
    If metadata.Count <> 1 Then Err.Raise vbObjectError + 2454, , "Missing kit identity was invented."
    If FileIdentityValue(metadata, "partno") <> "configuration identity" Then _
        Err.Raise vbObjectError + 2454, , "Production file identity lookup regression."
    If Len(FileIdentityValue(metadata, "Description")) <> 0 Then _
        Err.Raise vbObjectError + 2454, , "Missing production identity was invented."
    If IsIdentityHelper("kitpartno") = False Or IsIdentityHelper("KITDESCRIPTION") = False Or _
        IsIdentityHelper("PartNo") Then Err.Raise vbObjectError + 2454, , "Reserved helper detection regression."
    TestInvalidKitMetadata
    Debug.Print "Kit metadata tests PASS"
End Sub

Private Sub TestInvalidKitMetadata()
    Dim metadata As Collection
    On Error GoTo ExpectedFailure
    Set metadata = KitMetadata("BEARING")
    Err.Raise vbObjectError + 2455, , "Expected invalid provenance to fail."
ExpectedFailure:
    If Err.Number <> vbObjectError + 2454 Then Err.Raise Err.Number, , Err.Description
End Sub

Private Function Category(ByVal note As String) As String
    Dim text As String
    text = UCase$(Trim$(note))
    text = Replace(Replace(Replace(text, "_", " "), "-", " "), ".", "")
    Do While InStr(text, "  ") > 0
        text = Replace(text, "  ", " ")
    Loop
    If Right$(text, 5) = " KITS" Then text = Left$(text, Len(text) - 5)
    If Right$(text, 4) = " KIT" Then text = Left$(text, Len(text) - 4)
    Select Case text
        Case "SEAL", "SEALS": text = "SEAL"
        Case "FASTENER", "FASTENERS": text = "FASTENER"
        Case "BEARING", "BEARINGS": text = "BEARING"
        Case "HYDR", "HYDRAULIC", "HYDR FITTING", "HYDR FITTINGS", _
            "HYDRAULIC FITTING", "HYDRAULIC FITTINGS": text = "HYDR FITTING"
    End Select
    Category = Trim$(text)
End Function

Private Sub AddGroup(ByVal key As String, ByVal parent As String, ByVal kind As String, _
    ByVal categoryName As String, ByVal provenance As String)
    Dim group As Object
    Dim metadata As New Collection
    If mGroups.Exists(key) Then Exit Sub
    Set group = Dictionary()
    group.Add "parent", parent
    group.Add "kind", kind
    group.Add "category", categoryName
    group.Add "provenance", provenance
    group.Add "file", ""
    group.Add "count", 0&
    group.Add "building", False
    group.Add "nodeName", ""
    group.Add "configuration", ""
    group.Add "metadata", metadata
    group.Add "sourcePath", ""
    group.Add "sourceConfig", ""
    group.Add "colourIndex", -1&
    group.Add "pdmPath", ""
    group.Add "pdmIdentity", ""
    group.Add "sourceEnvelope", ""
    group.Add "totalCount", 0&
    group.Add "rootConfiguration", ""
    group.Add "inKit", False
    Set group("requirements") = Dictionary()
    Set group("members") = New Collection
    Set group("validatedMembers") = Dictionary()
    mGroups.Add key, group
End Sub

Private Function IsLeaf(ByVal n As Object) As Boolean
    IsLeaf = CBool(n("excluded") = False And n("assembly") = False)
End Function

Private Function SourceDestination(ByVal id As Long) As String
    Dim n As Object
    Dim key As String
    Dim parentKey As String
    If id = 0 Then
        SourceDestination = "ROOT"
        Exit Function
    End If
    Set n = mSource(id)
    key = "A" & Format$(id, "0000")
    parentKey = SourceDestination(n("parent"))
    AddGroup key, parentKey, "STRUCTURE", "", n("instance")
    mGroups(key)("nodeName") = mFS.GetBaseName(n("path"))
    Set mGroups(key)("metadata") = n("metadata")
    mGroups(key)("sourcePath") = n("path")
    mGroups(key)("sourceConfig") = n("config")
    SourceDestination = key
End Function

Private Function FindPdmKitForEnvelope(ByVal note As String) As Object
    Dim kit As Object
    Dim candidate As Object
    Dim noteKey As String
    Dim notePartKey As String
    Dim matched As Boolean
    noteKey = NormalizeLabel(note)
    notePartKey = PartKey(note)
    For Each kit In mPdmKits
        matched = False
        If Len(notePartKey) > 0 And notePartKey = kit("partKey") Then matched = True
        If noteKey = NormalizeLabel(CStr(kit("identity"))) Or _
            noteKey = NormalizeLabel(CStr(kit("partNo"))) Or _
            noteKey = NormalizeLabel(CStr(kit("description"))) Or _
            noteKey = NormalizeLabel(CStr(kit("partNo")) & CStr(kit("description"))) Or _
            noteKey = NormalizeLabel(CStr(kit("note"))) Then matched = True
        If matched Then
            If Not candidate Is Nothing Then Err.Raise vbObjectError + 2464, , _
                "Envelope NOTE matches more than one PDM kit assembly: " & note & _
                "; candidates=" & candidate("name") & ", " & kit("name")
            Set candidate = kit
        End If
    Next kit
    If candidate Is Nothing Then Err.Raise vbObjectError + 2464, , _
        "Envelope NOTE does not identify a PDM kit in the source product's 12-KITS folder: " & note
    Set FindPdmKitForEnvelope = candidate
End Function

Private Function ConfigurationName(ByVal value As String) As String
    Dim pattern As Object
    Dim result As String
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.Global = True
    pattern.Pattern = "[\\/:*?""<>|@\[\]]"
    result = SingleSpaced(pattern.Replace(value, "_"))
    If Len(result) = 0 Then Err.Raise vbObjectError + 2464, , _
        "PDM kit name cannot be represented as a SOLIDWORKS configuration name: " & value
    ConfigurationName = result
End Function

Private Function FirstKitConfiguration() As String
    Dim key As Variant
    Dim group As Object
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            FirstKitConfiguration = CStr(group("rootConfiguration"))
            Exit Function
        End If
    Next key
    Err.Raise vbObjectError + 2464, , "No PDM kit configurations were planned."
End Function

Private Sub DiscoverPdmKits()
    Dim n As Object
    Dim kit As Object
    Dim group As Object
    Dim key As String
    Dim kitIndex As Long
    For Each kit In mPdmKits
        kitIndex = kitIndex + 1
        key = "K" & Format$(kitIndex, "0000")
        kit("group") = key
        AddGroup key, "ROOT", "KIT", Category(CStr(kit("note"))), CStr(kit("note"))
        Set group = mGroups(key)
        Set group("requirements") = CopyDictionary(kit("members"))
        For Each n In kit("occurrences")
            group("members").Add n
        Next n
        Set group("bomLines") = kit("bomLines")
        Set group("discarded") = kit("discarded")
        group("pdmPath") = kit("path")
        group("pdmIdentity") = kit("identity")
        group("totalCount") = kit("memberCount")
        Set group("metadata") = kit("metadata")
    Next kit

    For Each n In mSource
        If n("envelope") And n("suppressed") = False Then
            If Len(Trim$(CStr(n("note")))) = 0 Then Err.Raise vbObjectError + 2464, , _
                "Envelope has no NOTE value for PDM kit identification: " & n("instance")
            Set kit = FindPdmKitForEnvelope(CStr(n("note")))
            If Len(CStr(kit("sourceEnvelope"))) > 0 Then Err.Raise vbObjectError + 2464, , _
                "Multiple source envelopes identify the same PDM kit: " & kit("name")
            kit("sourceEnvelope") = n("instance")
            Set group = mGroups(CStr(kit("group")))
            group("sourceEnvelope") = n("instance")
            group("provenance") = CStr(n("note"))
            group("category") = Category(CStr(n("note")))
            LogLine "Envelope NOTE matched PDM kit: " & n("note") & " -> " & kit("name")
        End If
    Next n
End Sub

Private Function KitBomMember(ByVal node As Object, ByVal reason As String) As Object
    Dim member As Object
    Set member = CopyNode(node)
    member("id") = mNextSuppliedId
    mNextSuppliedId = mNextSuppliedId - 1
    member("instance") = "PDM:" & CStr(node("instance"))
    member("envelope") = False
    member("excluded") = False
    member("reason") = reason
    Set KitBomMember = member
End Function

Private Function CopyNode(ByVal source As Object) As Object
    Dim result As Object
    Dim key As Variant
    Set result = Dictionary()
    For Each key In source.Keys
        result.Add CStr(key), source(key)
    Next key
    Set CopyNode = result
End Function

Private Function CopyDictionary(ByVal source As Object) As Object
    Dim result As Object
    Dim key As Variant
    Set result = Dictionary()
    For Each key In source.Keys
        result.Add CStr(key), CLng(source(key))
    Next key
    Set CopyDictionary = result
End Function

Private Sub AssignDestinations()
    AssignPdmDestinations
    Exit Sub
End Sub

' Kit members are the PDM kit assembly occurrences selected by the kit's PDM BOM (LoadPdmKits).
' Source occurrences are never moved into kits; they all stay in the production structure.
Private Sub AssignPdmDestinations()
    Dim s As Object
    Dim group As Object
    Dim key As Variant
    Dim memberKey As Variant
    Dim destination As String
    Dim found As Long
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            For Each memberKey In group("requirements").Keys
                found = 0
                For Each s In group("members")
                    If KitBomKey(CStr(s("path")), CStr(s("config"))) = CStr(memberKey) Then found = found + 1
                Next s
                If found <> CLng(group("requirements")(CStr(memberKey))) Then Err.Raise vbObjectError + 2466, , _
                    "PDM kit membership differs from its PDM BOM: " & group("pdmIdentity") & _
                    "; part=" & memberKey & "; PDM BOM=" & CStr(group("requirements")(CStr(memberKey))) & _
                    "; members=" & found
            Next memberKey
            group("count") = group("members").Count
            group("parent") = "ROOT"
            mGroups("ROOT")("count") = CLng(mGroups("ROOT")("count")) + CLng(group("count"))
        End If
    Next key
    For Each s In mSource
        If IsLeaf(s) Then
            destination = SourceDestination(CLng(s("parent")))
            s("destination") = destination
            s("reason") = "Retained in the production structure; kits are built from their PDM BOMs"
            Do While Len(destination) > 0
                Set group = mGroups(destination)
                group("count") = CLng(group("count")) + 1
                destination = CStr(group("parent"))
            Loop
        End If
    Next s
End Sub

Private Function SafeName(ByVal value As String) As String
    Dim pattern As Object
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.Global = True
    pattern.Pattern = "[^A-Za-z0-9_-]"
    SafeName = Left$(pattern.Replace(value, "_"), 55)
End Function

Private Sub CollectKits()
    Dim key As Variant
    Dim group As Object
    Dim colourIndex As Long
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            group("colourIndex") = colourIndex
            colourIndex = colourIndex + 1
        End If
    Next key
End Sub

Private Function KitAppearance(ByVal index As Long) As Variant
    Dim colours As Variant
    Dim rgb As Variant
    Dim values(0 To 8) As Double
    colours = Array(Array(1#, 0#, 1#), Array(1#, 0.4, 0.7), _
        Array(0#, 1#, 0#), Array(0#, 1#, 1#), _
        Array(0.65, 0#, 0.65), Array(0.75, 0.2, 0.45), _
        Array(0#, 0.6, 0#), Array(0#, 0.6, 0.6), _
        Array(1#, 0.55, 1#), Array(1#, 0.7, 0.85), _
        Array(0.55, 1#, 0.55), Array(0.55, 1#, 1#))
    rgb = colours(index Mod (UBound(colours) + 1))
    ' SOLIDWORKS persists RGB channels at 8-bit precision.
    values(0) = Fix(CDbl(rgb(0)) * 255#) / 255#
    values(1) = Fix(CDbl(rgb(1)) * 255#) / 255#
    values(2) = Fix(CDbl(rgb(2)) * 255#) / 255#
    values(3) = 1#
    values(4) = 1#
    values(5) = 0.2
    values(6) = 0.2
    KitAppearance = values
End Function

Private Sub AssertNoMates(ByVal model As SldWorks.ModelDoc2)
    Dim feature As SldWorks.Feature
    Dim mate As SldWorks.Feature
    Set feature = model.FirstFeature
    Do While Not feature Is Nothing
        If feature.GetTypeName2 = "MateGroup" Then
            Set mate = feature.GetFirstSubFeature
            If Not mate Is Nothing Then Err.Raise vbObjectError + 2451, , _
                "Generated assembly contains mates: " & model.GetTitle & "; " & mate.Name
        End If
        Set feature = feature.GetNextFeature
    Loop
End Sub

Private Sub ValidateAppearances()
    Dim key As Variant
    Dim group As Object
    Dim model As SldWorks.ModelDoc2
    Dim expected As Variant
    Dim actual As Variant
    Dim i As Long
    Dim report As Object
    Set report = NewCsvReport()
    WriteCsvLine report, "Group,Kind,Red,Green,Blue,Status"
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If key = "ROOT" Or group("count") > 0 Or group("kind") = "KIT" Then
            Set model = mApp.GetOpenDocumentByName(group("file"))
            If model Is Nothing Then Err.Raise vbObjectError + 2452, , _
                "Generated appearance document is not loaded: " & key
            AssertNoMates model
            If group("kind") = "KIT" Then
                expected = KitAppearance(CLng(group("colourIndex")))
                actual = model.MaterialPropertyValues
                If Not IsArray(actual) Then Err.Raise vbObjectError + 2452, , _
                    "Generated appearance is unavailable: " & key
                For i = 0 To 8
                    If Abs(CDbl(actual(i)) - CDbl(expected(i))) > MATRIX_TOLERANCE Then _
                        Err.Raise vbObjectError + 2452, , "Generated appearance differs after reopen: " & key & _
                            "; property=" & i & "; expected=" & expected(i) & "; actual=" & actual(i)
                Next i
                WriteCsvLine report, Csv(CStr(key)) & "," & Csv(group("kind")) & "," & _
                    Csv(CStr(actual(0))) & "," & Csv(CStr(actual(1))) & "," & Csv(CStr(actual(2))) & ",PASS"
            Else
                If model.Extension.HasMaterialPropertyValues Then Err.Raise vbObjectError + 2452, , _
                    "Unexpected assembly appearance outside an individual kit: " & key
                WriteCsvLine report, Csv(CStr(key)) & "," & Csv(group("kind")) & ",,,,PASS"
            End If
        End If
    Next key
    SaveCsvReport report, "appearance.csv"
    LogLine "Appearance PASS: individual PDM kit assemblies are coloured; structures and snapshot root have no assembly colour override."
    LogLine "Mates PASS: no mates in any generated assembly; all occurrences verified fixed."
End Sub

Private Function KitFileName(ByVal key As String, ByVal group As Object) As String
    Dim name As String
    Dim pattern As Object
    name = Trim$(CStr(group("provenance")))
    name = Replace(Replace(Replace(name, vbCr, " "), vbLf, " "), vbTab, " ")
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.Global = True
    pattern.Pattern = "[<>:""/\\|?*]"
    name = pattern.Replace(name, "_")
    pattern.Global = False
    pattern.Pattern = "[ .]+$"
    name = pattern.Replace(name, "")
    pattern.Pattern = "^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\.|$)"
    If Len(name) = 0 Or pattern.Test(name) Then Err.Raise vbObjectError + 2447, , _
        "Envelope NOTE does not provide a valid Windows kit filename: " & group("provenance")
    KitFileName = name & ".SLDASM"
End Function

Private Function IdentityMatrix() As Variant
    Dim data(0 To 15) As Double
    data(0) = 1#
    data(4) = 1#
    data(8) = 1#
    data(12) = 1#
    IdentityMatrix = data
End Function

Private Function BuildGroup(ByVal key As String, ByVal template As String, ByVal sourceName As String) As String
    Dim group As Object
    Dim child As Object
    Dim n As Object
    Dim childKey As Variant
    Dim model As SldWorks.ModelDoc2
    Dim assembly As SldWorks.AssemblyDoc
    Dim childModel As SldWorks.ModelDoc2
    Dim manager As SldWorks.CustomPropertyManager
    Dim childPath As String
    Dim fileName As String
    Dim errors As Long
    Dim warnings As Long
    Dim saved As Boolean
    Dim saveOptions As Long
    Set group = mGroups(key)
    mStage = "Building group " & key
    If group("count") = 0 And group("kind") <> "KIT" And key <> "ROOT" Then Exit Function
    If Len(group("file")) > 0 Then
        BuildGroup = group("file")
        Exit Function
    End If
    If group("building") Then Err.Raise vbObjectError + 2415, , "Cycle in generated hierarchy."
    group("building") = True
    For Each childKey In mGroups.Keys
        Set child = mGroups(childKey)
        If child("parent") = key And (child("count") > 0 Or child("kind") = "KIT") Then
            childPath = BuildGroup(CStr(childKey), template, sourceName)
        End If
    Next childKey

    Set model = mWorking
    If model Is Nothing Then Err.Raise vbObjectError + 2416, , "The working kitified assembly is unavailable."
    Set assembly = model
    Activate model
    Set manager = model.Extension.CustomPropertyManager("")
    PutProperty manager, "Skycode.Kind", CStr(group("kind"))
    PutProperty manager, "Skycode.Category", CStr(group("category"))
    PutProperty manager, "Skycode.Provenance", CStr(group("provenance"))
    PutProperty manager, "Skycode.Generated", "Kitify; fixed snapshot; do not edit by hand"
    ApplyMetadata model, group("metadata")
    If model.Extension.HasMaterialPropertyValues Then
        If model.Extension.RemoveMaterialProperty(2, Empty) = False Then Err.Raise vbObjectError + 2452, , _
            "Could not clear previous working-document appearance: " & key
    End If
    If group("kind") = "KIT" Then model.MaterialPropertyValues = KitAppearance(CLng(group("colourIndex")))

    If group("kind") = "KIT" Then
        For Each n In group("members")
            InsertFixed model, assembly, n("path"), n("config"), n("matrix")
        Next n
    Else
        For Each n In mSource
            If IsLeaf(n) And n("inKit") = False And n("destination") = key Then _
                InsertFixed model, assembly, n("path"), n("config"), n("matrix")
        Next n
    End If
    For Each childKey In mGroups.Keys
        Set child = mGroups(childKey)
        If child("parent") = key And (child("count") > 0 Or child("kind") = "KIT") Then
            Set childModel = OpenGeneratedChild(CStr(child("file")), CStr(child("configuration")))
            InsertFixed model, assembly, child("file"), _
                CStr(child("configuration")), IdentityMatrix()
            SaveLoadedGeneratedDocuments
            Set childModel = Nothing
            LogLine "Closing inserted child document: " & mChildPath
            mApp.CloseDoc mChildPath
            LogLine "Closed inserted child document: " & mChildPath
            mChildPath = ""
        End If
    Next childKey
    If model.ForceRebuild3(False) = False Then Err.Raise vbObjectError + 2418, , _
        "Generated assembly rebuild failed: " & key
    AssertNoMates model
    If key = "ROOT" Then
        fileName = sourceName & " kitified snapshot " & mRunId & ".SLDASM"
    ElseIf group("kind") = "KIT" Then
        fileName = ConfigurationName(CStr(group("pdmIdentity"))) & " kitified " & mRunId & ".SLDASM"
    Else
        fileName = group("nodeName") & "_" & mRunId & "_" & key & ".SLDASM"
    End If
    group("file") = mFS.BuildPath(mFolder, fileName)
    If mFS.FileExists(group("file")) Then Err.Raise vbObjectError + 2419, , "Refusing to overwrite an existing assembly."
    LogLine "Saving group copy/root: " & key
    group("configuration") = model.ConfigurationManager.ActiveConfiguration.Name
    saveOptions = 3
    If key = "ROOT" Then saveOptions = 1
    saved = model.Extension.SaveAs3(group("file"), 0, saveOptions, Nothing, Nothing, errors, warnings)
    LogLine "Group save returned: " & key & "; saved=" & CStr(saved) & _
        "; errors=" & CStr(errors) & "; warnings=" & CStr(warnings)
    If saved = False Or errors <> 0 Then Err.Raise vbObjectError + 2420, , _
        "Save failed: " & group("file") & "; errors=" & errors & "; warnings=" & warnings
    If warnings <> 0 Then LogLine "SAVE WARNING " & group("file") & ": " & warnings
    group("building") = False
    BuildGroup = group("file")
    LogLine "Saved " & fileName & " (" & group("count") & " part occurrences)"
    If key <> "ROOT" Then ClearWorkingAssembly
End Function

Private Function TopLevelComponents(ByVal model As SldWorks.ModelDoc2) As Object
    Dim root As SldWorks.Component2
    Dim components As Variant
    Dim item As Variant
    Dim component As SldWorks.Component2
    Dim result As Object
    Set result = Dictionary()
    Set root = model.ConfigurationManager.ActiveConfiguration.GetRootComponent3(True)
    If root Is Nothing Then Err.Raise vbObjectError + 2453, , "Active configuration root is unavailable: " & model.GetPathName
    components = root.GetChildren
    If IsArray(components) Then
        For Each item In components
            Set component = item
            result.Add component.Name2, component
        Next item
    End If
    Set TopLevelComponents = result
End Function


Private Sub ShowConfiguration(ByVal model As SldWorks.ModelDoc2, ByVal name As String)
    Activate model
    If StrComp(model.ConfigurationManager.ActiveConfiguration.Name, name, vbTextCompare) = 0 Then Exit Sub
    If model.ShowConfiguration2(name) = False Then Err.Raise vbObjectError + 2453, , _
        "Could not activate configuration: " & name & "; " & model.GetPathName
    If model.ForceRebuild3(False) = False Then Err.Raise vbObjectError + 2453, , _
        "Could not rebuild activated configuration: " & name & "; " & model.GetPathName
End Sub

Private Sub SetSuppressed(ByVal component As SldWorks.Component2, ByVal suppressed As Boolean)
    Dim status As Long
    Dim state As Long
    state = 2
    If suppressed Then state = 0
    status = component.SetSuppression2(state)
    If status <> 2 Then _
        Err.Raise vbObjectError + 2453, , "Could not set configuration suppression: " & component.Name2 & _
            "; suppressed=" & suppressed & "; status=" & status
End Sub

Private Function CombineConfigurations(ByVal source As SldWorks.ModelDoc2) As String
    Dim path As String
    Dim configuration As SldWorks.Configuration
    Dim configurations As Variant
    Dim name As Variant
    Dim components As Object
    Dim component As SldWorks.Component2
    Dim assembly As SldWorks.AssemblyDoc
    Dim childModel As SldWorks.ModelDoc2
    Dim group As Object
    Dim key As Variant
    Dim n As Object
    Dim manager As SldWorks.CustomPropertyManager
    Dim sourceConfig As String
    Dim kitConfig As String
    Dim kitRoot As String
    Dim componentName As Variant
    Dim matched As Boolean
    Dim errors As Long
    Dim warnings As Long
    sourceConfig = source.ConfigurationManager.ActiveConfiguration.Name
    path = mCombinedPath
    If Len(path) = 0 Or mFS.FileExists(path) = False Then Err.Raise vbObjectError + 2419, , _
        "Production-root copy is missing: " & path
    CloseGenerated
    errors = 0
    warnings = 0
    Set mWorking = mApp.OpenDoc6(path, ASSEMBLY_DOCUMENT, 1, sourceConfig, errors, warnings)
    If mWorking Is Nothing Or errors <> 0 Then Err.Raise vbObjectError + 2453, , _
        "Could not open production clone; errors=" & errors & "; warnings=" & warnings
    If warnings <> 0 Then LogLine "PRODUCTION CLONE OPEN WARNING: " & warnings
    CheckVisibleDocuments
    ShowConfiguration mWorking, sourceConfig
    Set configuration = mWorking.ConfigurationManager.ActiveConfiguration
    configurations = mWorking.GetConfigurationNames
    For Each name In configurations
        If StrComp(CStr(name), sourceConfig, vbTextCompare) <> 0 Then
            If mWorking.DeleteConfiguration2(CStr(name)) = False Then Err.Raise vbObjectError + 2453, , _
                "Could not remove unused configuration from production clone: " & name
        End If
    Next name
    configuration.Name = PRODUCTION_CONFIGURATION
    If StrComp(configuration.Name, PRODUCTION_CONFIGURATION, vbBinaryCompare) <> 0 Then _
        Err.Raise vbObjectError + 2453, , "Could not name the production configuration Default."
    ApplyMetadata mWorking, mRootMetadata
    Set components = TopLevelComponents(mWorking)
    Set mProductionRoots = Dictionary()
    For Each name In components.Keys
        Set component = components(name)
        mProductionRoots.Add CStr(name), CBool(component.IsSuppressed <> False)
    Next name

    Set assembly = mWorking
    For Each n In mSource
        If IsLeaf(n) And n("inKit") = False And n("destination") = "ROOT" Then _
            InsertFixed mWorking, assembly, n("path"), n("config"), n("matrix")
    Next n
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("parent") = "ROOT" And (group("count") > 0 Or group("kind") = "KIT") Then
            Set childModel = OpenGeneratedChild(CStr(group("file")), CStr(group("configuration")))
            InsertFixed mWorking, assembly, group("file"), CStr(group("configuration")), IdentityMatrix()
            SaveLoadedGeneratedDocuments
            Set childModel = Nothing
            LogLine "Closing inserted child document: " & mChildPath
            mApp.CloseDoc mChildPath
            LogLine "Closed inserted child document: " & mChildPath
            mChildPath = ""
        End If
    Next key
    Set components = TopLevelComponents(mWorking)
    Set mKitRoots = Dictionary()
    For Each name In components.Keys
        If mProductionRoots.Exists(CStr(name)) = False Then mKitRoots.Add CStr(name), True
    Next name
    If mKitRoots.Count = 0 Then Err.Raise vbObjectError + 2453, , "No generated branches were added to the clone."
    Set mKitGroupRoots = Dictionary()
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            matched = False
            For Each componentName In components.Keys
                Set component = components(componentName)
                If StrComp(component.GetPathName, CStr(group("file")), vbTextCompare) = 0 Then
                    mKitGroupRoots.Add CStr(key), CStr(componentName)
                    matched = True
                    Exit For
                End If
            Next componentName
            If matched = False Then Err.Raise vbObjectError + 2453, , _
                "Could not map PDM kit to its top-level generated branch: " & group("pdmIdentity")
        End If
    Next key
    ApplyMetadata mWorking, mRootMetadata
    Set manager = mWorking.Extension.CustomPropertyManager("")
    PutProperty manager, "Skycode.Kind", "ROOT"
    PutProperty manager, "Skycode.Generated", "Kitify; Default production / PDM kit configurations"
    ShowConfiguration mWorking, PRODUCTION_CONFIGURATION
    Set components = TopLevelComponents(mWorking)
    For Each name In mProductionRoots.Keys
        Set component = components(name)
        If CBool(component.IsSuppressed <> False) <> CBool(mProductionRoots(name)) Then _
            Err.Raise vbObjectError + 2453, , "Production suppression changed in Default: " & name
    Next name
    For Each name In mKitRoots.Keys
        Set component = components(name)
        SetSuppressed component, True
    Next name
    Set manager = mWorking.Extension.CustomPropertyManager(PRODUCTION_CONFIGURATION)
    PutProperty manager, "KitPartNo", FileIdentityValue(mRootMetadata, "PartNo")
    PutProperty manager, "KitDescription", FileIdentityValue(mRootMetadata, "Description")
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            kitConfig = CStr(group("rootConfiguration"))
            ShowConfiguration mWorking, PRODUCTION_CONFIGURATION
            Set configuration = mWorking.AddConfiguration3(kitConfig, _
                "PDM kit: " & CStr(group("pdmIdentity")), "", 0)
            If configuration Is Nothing Then Err.Raise vbObjectError + 2453, , _
                "Could not create PDM kit configuration: " & kitConfig
            ShowConfiguration mWorking, kitConfig
            Set components = TopLevelComponents(mWorking)
            For Each name In mProductionRoots.Keys
                Set component = components(name)
                SetSuppressed component, True
            Next name
            For Each name In mKitRoots.Keys
                Set component = components(name)
                SetSuppressed component, True
            Next name
            kitRoot = CStr(mKitGroupRoots(CStr(key)))
            Set component = components(kitRoot)
            SetSuppressed component, False
            If mWorking.ForceRebuild3(False) = False Then Err.Raise vbObjectError + 2453, , _
                "PDM kit configuration rebuild failed: " & kitConfig
            Set manager = mWorking.Extension.CustomPropertyManager(kitConfig)
            RemoveConfigIdentityProperties manager, kitConfig
            PutProperty manager, "KitPartNo", MetadataValue(group("metadata"), "PartNo")
            PutProperty manager, "KitDescription", MetadataValue(group("metadata"), "Description")
            LogLine "Created root kit configuration: " & kitConfig & " -> " & group("pdmIdentity")
        End If
    Next key
    Set manager = mWorking.Extension.CustomPropertyManager("")
    PutProperty manager, "PartNo", "$PRP:""KitPartNo"""
    PutProperty manager, "Description", "$PRP:""KitDescription"""
    ShowConfiguration mWorking, FirstKitConfiguration()
    If mWorking.ForceRebuild3(False) = False Then Err.Raise vbObjectError + 2453, , _
        "Could not rebuild combined identity expressions."
    errors = 0
    warnings = 0
    If mWorking.Save3(1, errors, warnings) = False Or errors <> 0 Then Err.Raise vbObjectError + 2453, , _
        "Could not save combined configurations; errors=" & errors & "; warnings=" & warnings
    If warnings <> 0 Then LogLine "COMBINED SAVE WARNING: " & warnings
    mGroups("ROOT")("file") = path
    mGroups("ROOT")("configuration") = PRODUCTION_CONFIGURATION
    LogLine "Combined output: " & path
    LogLine "Default retains production; each PDM kit assembly has exactly one root configuration with only that kit branch active."
    CombineConfigurations = path
End Function

Private Sub ValidateConfigurations()
    Dim report As Object
    Dim name As Variant
    Dim key As Variant
    Dim configurationNames As Variant
    Dim expectedConfigurations As Object
    Dim group As Object
    Dim config As String
    Dim selectedGroup As String
    Dim selectedRoot As String
    Dim components As Object
    Dim component As SldWorks.Component2
    Dim expected As Boolean
    Dim actual As Collection
    Dim production As Object
    Dim n As Object
    Dim s As Object
    Dim rootName As String
    Dim count As Long
    Set report = NewCsvReport()
    WriteCsvLine report, "Configuration,Branch,Occurrence,Suppressed,Status"
    Set expectedConfigurations = Dictionary()
    expectedConfigurations.Add PRODUCTION_CONFIGURATION, True
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then expectedConfigurations.Add CStr(group("rootConfiguration")), True
    Next key
    configurationNames = mWorking.GetConfigurationNames
    If Not IsArray(configurationNames) Then Err.Raise vbObjectError + 2453, , _
        "Combined output configuration list is unavailable."
    For Each name In configurationNames
        If expectedConfigurations.Exists(CStr(name)) = False Then Err.Raise vbObjectError + 2453, , _
            "Unexpected configuration in combined output: " & name
        expectedConfigurations.Remove CStr(name)
    Next name
    If expectedConfigurations.Count <> 0 Then Err.Raise vbObjectError + 2453, , _
        "One or more PDM kit configurations are missing from the combined output."
    For Each key In Array(PRODUCTION_CONFIGURATION)
        config = CStr(key)
        ValidateRootConfiguration config, "", report
        mGroups("ROOT")("configuration") = PRODUCTION_CONFIGURATION
        ValidateMetadata "production-", True
        Set actual = Snapshot(mWorking)
        WriteTree actual, "production-tree.csv"
        Set production = Dictionary()
        For Each n In actual
            rootName = Split(CStr(n("instance")), "/")(0)
            If mProductionRoots.Exists(rootName) Then production.Add CStr(n("instance")), n
        Next n
        If production.Count <> mSource.Count Then Err.Raise vbObjectError + 2453, , _
            "Production tree occurrence count changed in Default."
        For Each s In mSource
            If production.Exists(CStr(s("instance"))) = False Then Err.Raise vbObjectError + 2453, , _
                "Production occurrence missing from Default: " & s("instance")
            Set n = production(s("instance"))
            If StrComp(n("path"), s("path"), vbTextCompare) <> 0 Or n("config") <> s("config") Or _
                n("suppressed") <> s("suppressed") Or n("envelope") <> s("envelope") Or n("fixed") <> s("fixed") Then _
                Err.Raise vbObjectError + 2453, , "Production occurrence changed in Default: " & s("instance")
            If s("excluded") = False Then
                If MatrixError(n("matrix"), s("matrix")) > MATRIX_TOLERANCE Then _
                    Err.Raise vbObjectError + 2453, , "Production transform changed in Default: " & s("instance")
            End If
            count = count + 1
        Next s
    Next key
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            config = CStr(group("rootConfiguration"))
            ValidateRootConfiguration config, CStr(key), report
            ValidateKitConfigurationContents CStr(key), config, report
        End If
    Next key
    ValidateKitConfigurationIdentity
    ShowConfiguration mWorking, FirstKitConfiguration()
    SaveCsvReport report, "configurations.csv"
    LogLine "Configuration PASS: Default production tree preserved; " & _
        CStr(mPdmKits.Count) & " root kit configurations match PDM membership; source occurrences checked=" & count
End Sub

Private Sub ValidateKitConfigurationIdentity()
    Dim report As Object
    Dim key As Variant
    Dim group As Object
    Dim config As String
    Dim kitPartNo As String
    Dim kitDescription As String
    Dim manager As SldWorks.CustomPropertyManager
    Set report = NewCsvReport()
    WriteCsvLine report, "Configuration,PDMKitAssembly,PDMPartNo,PDMDescription,ConfigIdentityProperties,ResolvedPartNo,ResolvedDescription,Status"
    ValidateConfigurationIdentity PRODUCTION_CONFIGURATION, _
        FileIdentityValue(mRootMetadata, "PartNo"), FileIdentityValue(mRootMetadata, "Description")
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            config = CStr(group("rootConfiguration"))
            kitPartNo = CStr(group("configPartNo"))
            kitDescription = CStr(group("configDescription"))
            If StrComp(config, ConfigurationName(Trim$(kitPartNo & " " & kitDescription)), vbBinaryCompare) <> 0 Then _
                Err.Raise vbObjectError + 2453, , "Kit configuration name does not match PDM PartNo/Description: " & config
            Set manager = mWorking.Extension.CustomPropertyManager(config)
            If HasConfigIdentityProperties(manager) Then Err.Raise vbObjectError + 2453, , _
                "Kit configuration contains configuration-specific PartNo or Description: " & config
            ValidateConfigurationIdentity config, MetadataValue(group("metadata"), "PartNo"), _
                MetadataValue(group("metadata"), "Description")
            WriteCsvLine report, Csv(config) & "," & Csv(group("pdmIdentity")) & "," & Csv(kitPartNo) & "," & _
                Csv(kitDescription) & ",absent," & Csv(MetadataValue(group("metadata"), "PartNo")) & "," & _
                Csv(MetadataValue(group("metadata"), "Description")) & ",PASS"
        End If
    Next key
    SaveCsvReport report, "kit-configurations.csv"
    LogLine "Configuration identity PASS: Default and all kit expressions resolve to their expected values; " & _
        "kit configuration-specific PartNo/Description are absent."
End Sub

Private Sub ValidateConfigurationIdentity(ByVal config As String, ByVal partNo As String, ByVal description As String)
    Dim fileManager As SldWorks.CustomPropertyManager
    Dim configManager As SldWorks.CustomPropertyManager
    Dim propertyName As Variant
    Dim helper As String
    Dim expected As String
    Dim raw As String
    Dim resolved As String
    Dim wasResolved As Boolean
    Dim linked As Boolean
    Dim status As Long
    ShowConfiguration mWorking, config
    If mWorking.ForceRebuild3(False) = False Then Err.Raise vbObjectError + 2453, , _
        "Could not rebuild identity expressions: " & config
    Set fileManager = mWorking.Extension.CustomPropertyManager("")
    Set configManager = mWorking.Extension.CustomPropertyManager(config)
    For Each propertyName In Array("PartNo", "Description")
        helper = "Kit" & CStr(propertyName)
        expected = partNo
        If propertyName = "Description" Then expected = description
        status = configManager.Get6(helper, False, raw, resolved, wasResolved, linked)
        If status <> 2 Or resolved <> expected Then Err.Raise vbObjectError + 2453, , _
            "Configuration identity helper mismatch: " & config & "; " & helper & "; expected=" & expected & _
            "; actual=" & resolved & "; status=" & status
        status = fileManager.Get6(CStr(propertyName), False, raw, resolved, wasResolved, linked)
        If status <> 2 Or raw <> "$PRP:""" & helper & """" Or resolved <> expected Then _
            Err.Raise vbObjectError + 2453, , "File identity expression mismatch: " & config & "; " & _
            propertyName & "; expected=" & expected & "; actual=" & resolved & "; expression=" & raw & _
            "; status=" & status
    Next propertyName
End Sub

Private Function IsConfigIdentityProperty(ByVal name As String) As Boolean
    IsConfigIdentityProperty = (StrComp(name, "PartNo", vbTextCompare) = 0 Or _
        StrComp(name, "Description", vbTextCompare) = 0)
End Function

Private Function HasConfigIdentityProperties(ByVal manager As SldWorks.CustomPropertyManager) As Boolean
    Dim names As Variant
    Dim name As Variant
    names = manager.GetNames
    If IsArray(names) Then
        For Each name In names
            If IsConfigIdentityProperty(CStr(name)) Then
                HasConfigIdentityProperties = True
                Exit Function
            End If
        Next name
    End If
End Function

Private Sub RemoveConfigIdentityProperties(ByVal manager As SldWorks.CustomPropertyManager, ByVal config As String)
    Dim names As Variant
    Dim name As Variant
    names = manager.GetNames
    If IsArray(names) Then
        For Each name In names
            If IsConfigIdentityProperty(CStr(name)) Then
                If manager.Delete2(CStr(name)) <> 0 Then Err.Raise vbObjectError + 2453, , _
                    "Could not remove configuration-specific property " & name & " from " & config
            End If
        Next name
    End If
    If HasConfigIdentityProperties(manager) Then Err.Raise vbObjectError + 2453, , _
        "Configuration-specific PartNo or Description remains in " & config
End Sub

Private Sub ValidateRootConfiguration(ByVal config As String, ByVal selectedGroup As String, _
    ByVal report As Object)
    Dim name As Variant
    Dim selectedRoot As String
    Dim generatedGroupKey As String
    Dim components As Object
    Dim component As SldWorks.Component2
    Dim expected As Boolean
    Dim rootName As String
    ShowConfiguration mWorking, config
    Set components = TopLevelComponents(mWorking)
    If components.Count <> mProductionRoots.Count + mKitRoots.Count Then _
        Err.Raise vbObjectError + 2453, , "Unexpected combined top-level occurrence count: " & config
    If Len(selectedGroup) > 0 Then selectedRoot = CStr(mKitGroupRoots(selectedGroup))
    For Each name In components.Keys
        Set component = components(name)
        If mProductionRoots.Exists(CStr(name)) Then
            expected = True
            If StrComp(config, PRODUCTION_CONFIGURATION, vbTextCompare) = 0 Then _
                expected = CBool(mProductionRoots(name))
            rootName = "production"
        ElseIf mKitRoots.Exists(CStr(name)) Then
            expected = True
            If Len(selectedGroup) > 0 Then expected = (StrComp(CStr(name), selectedRoot, vbTextCompare) <> 0)
            rootName = "generated"
            If StrComp(CStr(name), selectedRoot, vbTextCompare) = 0 Then rootName = "PDM kit"
        Else
            Err.Raise vbObjectError + 2453, , "Unexpected combined occurrence: " & name
        End If
        If CBool(component.IsSuppressed <> False) <> expected Then Err.Raise vbObjectError + 2453, , _
            "Reopened configuration suppression mismatch: " & config & "; " & name & _
            "; expected suppressed=" & CStr(expected)
        generatedGroupKey = GeneratedGroupForPath(CStr(component.GetPathName))
        If Len(generatedGroupKey) > 0 Then
            If MatrixError(component.Transform2.ArrayData, IdentityMatrix()) > MATRIX_TOLERANCE Then _
                Err.Raise vbObjectError + 2453, , _
                "Generated root branch does not retain its identity transform: " & config & "; " & name
        End If
        WriteCsvLine report, Csv(config) & "," & rootName & "," & Csv(CStr(name)) & "," & _
            CStr(expected) & ",PASS"
    Next name
End Sub

Private Sub ValidateKitConfigurationContents(ByVal groupKey As String, ByVal config As String, _
    ByVal report As Object)
    Dim group As Object
    Dim actual As Collection
    Dim n As Object
    Dim counts As Object
    Dim key As Variant
    Dim expected As Long
    Dim found As Long
    Set group = mGroups(groupKey)
    Set actual = Snapshot(mWorking)
    Set counts = Dictionary()
    For Each n In actual
        If IsLeaf(n) And n("excluded") = False Then
            key = KitBomKey(CStr(n("path")), CStr(n("config")))
            If counts.Exists(CStr(key)) = False Then counts.Add CStr(key), 0&
            counts(CStr(key)) = CLng(counts(CStr(key))) + 1
        End If
    Next n
    For Each key In group("requirements").Keys
        expected = CLng(group("requirements")(CStr(key)))
        found = 0
        If counts.Exists(CStr(key)) Then found = CLng(counts(CStr(key)))
        If found <> expected Then Err.Raise vbObjectError + 2453, , _
            "Root configuration differs from the PDM kit BOM: " & config & "; part=" & key & _
            "; PDM BOM=" & expected & "; generated=" & found
        WriteCsvLine report, Csv(config) & ",PDM_MEMBER," & Csv(CStr(key)) & "," & CStr(found) & ",PASS"
        counts.Remove CStr(key)
    Next key
    If counts.Count > 0 Then
        For Each key In counts.Keys
            Err.Raise vbObjectError + 2453, , _
                "Unexpected part in PDM kit configuration: " & config & "; part=" & key & _
                "; generated=" & counts(key)
        Next key
    End If
End Sub

Private Sub CheckVisibleDocuments()
    Dim doc As SldWorks.ModelDoc2
    Dim allowed As Boolean
    Dim count As Long
    Set doc = mApp.GetFirstDocument
    Do While Not doc Is Nothing
        If doc.Visible Then
            count = count + 1
            allowed = CBool(StrComp(doc.GetPathName, mSourcePath, vbTextCompare) = 0)
            If Not mWorking Is Nothing Then
                If doc Is mWorking Then allowed = True
            End If
            If allowed = False Or count > 2 Then Err.Raise vbObjectError + 2444, , _
                "Close other CAD document windows before running kitify: " & doc.GetTitle
        End If
        Set doc = doc.GetNext
    Loop
End Sub

Private Function OpenGeneratedChild(ByVal path As String, ByVal configuration As String) As SldWorks.ModelDoc2
    Dim previous As Boolean
    Dim child As SldWorks.ModelDoc2
    Dim errors As Long
    Dim warnings As Long
    Dim failureNumber As Long
    Dim failureDescription As String
    If Len(mChildPath) > 0 Then Err.Raise vbObjectError + 2445, , _
        "Close the previous generated child before loading another: " & mChildPath
    CheckVisibleDocuments
    previous = mApp.GetDocumentVisible(ASSEMBLY_DOCUMENT)
    On Error GoTo Failed
    mApp.DocumentVisible False, ASSEMBLY_DOCUMENT
    mChildPath = path
    LogLine "Loading one hidden child document: " & path
    Set child = mApp.OpenDoc6(path, ASSEMBLY_DOCUMENT, 1, configuration, errors, warnings)
    mApp.DocumentVisible previous, ASSEMBLY_DOCUMENT
    If child Is Nothing Or errors <> 0 Then Err.Raise vbObjectError + 2417, , _
        "Could not load generated child: " & path & "; errors=" & errors & "; warnings=" & warnings
    If warnings <> 0 Then LogLine "CHILD LOAD WARNING " & path & ": " & warnings
    LogLine "Loaded child dirty: " & CStr(child.GetSaveFlag)
    If child.Visible Then Err.Raise vbObjectError + 2445, , "Generated child unexpectedly has a visible window: " & path
    If mPeakGeneratedDocuments < 2 Then mPeakGeneratedDocuments = 2
    Set OpenGeneratedChild = child
    Exit Function
Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    mApp.DocumentVisible previous, ASSEMBLY_DOCUMENT
    Err.Raise failureNumber, "Skycode.OpenGeneratedChild", failureDescription
End Function

Private Sub ClearWorkingAssembly()
    Dim assembly As SldWorks.AssemblyDoc
    Dim components As Variant
    Dim item As Variant
    Dim component As SldWorks.Component2
    Set assembly = mWorking
    SaveLoadedGeneratedDocuments
    LogLine "Clearing working assembly references"
    mWorking.ClearSelection2 True
    components = assembly.GetComponents(True)
    If IsArray(components) Then
        For Each item In components
            Set component = item
            If component.Select4(True, Nothing, False) = False Then Err.Raise vbObjectError + 2446, , _
                "Could not select the working assembly contents for release."
        Next item
        LogLine "Deleting selected working assembly references"
        If mWorking.Extension.DeleteSelection2(0) = False Then Err.Raise vbObjectError + 2446, , _
            "Could not clear the working assembly after saving its child copy."
        LogLine "Deleted selected working assembly references"
    End If
    If assembly.GetComponentCount(True) <> 0 Then Err.Raise vbObjectError + 2446, , _
        "Working assembly still contains components from the previous child."
    CheckVisibleDocuments
End Sub

Private Sub SaveLoadedGeneratedDocuments()
    Dim key As Variant
    Dim group As Object
    Dim model As SldWorks.ModelDoc2
    Dim path As String
    Dim errors As Long
    Dim warnings As Long
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        path = group("file")
        If Len(path) > 0 Then
            If StrComp(mFS.GetParentFolderName(path), mFolder, vbTextCompare) <> 0 Then _
                Err.Raise vbObjectError + 2447, , "Refusing to save a document outside this output run: " & path
            Set model = mApp.GetOpenDocumentByName(path)
            If Not model Is Nothing Then
                If Not model Is mWorking Then
                    If model.GetSaveFlag Then
                        LogLine "Saving rebuilt generated child: " & path
                        If model.Save3(1, errors, warnings) = False Or errors <> 0 Then _
                            Err.Raise vbObjectError + 2447, , "Could not save rebuilt generated child: " & path & _
                            "; errors=" & errors & "; warnings=" & warnings
                        LogLine "Saved rebuilt generated child: " & path
                        If warnings <> 0 Then LogLine "GENERATED CHILD SAVE WARNING " & path & ": " & warnings
                    End If
                End If
            End If
        End If
    Next key
End Sub

Private Function InsertLoadedComponent(ByVal model As SldWorks.ModelDoc2, ByVal assembly As SldWorks.AssemblyDoc, _
    ByVal path As String, ByVal config As String) As SldWorks.Component2
    Dim opened As SldWorks.ModelDoc2
    Dim docType As Long
    Dim previousVisible As Boolean
    Dim errors As Long
    Dim warnings As Long
    If StrComp(Right$(path, 7), ".SLDASM", vbTextCompare) = 0 Then
        docType = ASSEMBLY_DOCUMENT
    ElseIf StrComp(Right$(path, 7), ".SLDPRT", vbTextCompare) = 0 Then
        docType = PART_DOCUMENT
    Else
        Err.Raise vbObjectError + 2421, , "Cannot load a kit-supplied component of this type: " & path
    End If
    previousVisible = mApp.GetDocumentVisible(docType)
    mApp.DocumentVisible False, docType
    Set opened = mApp.OpenDoc6(path, docType, 3, config, errors, warnings)
    mApp.DocumentVisible previousVisible, docType
    If opened Is Nothing Or errors <> 0 Then Err.Raise vbObjectError + 2421, , _
        "Could not load kit-supplied component: " & path & "; errors=" & errors & "; warnings=" & warnings
    If opened.Visible Then Err.Raise vbObjectError + 2421, , _
        "Kit-supplied component unexpectedly has a visible window: " & path
    If warnings <> 0 Then LogLine "KIT COMPONENT LOAD WARNING " & path & ": " & warnings
    LogLine "Loaded read-only kit-supplied component for insertion: " & path & "; config=" & config
    Activate model
    Set InsertLoadedComponent = assembly.AddComponent5(path, 0, "", True, config, 0#, 0#, 0#)
End Function

Private Sub InsertFixed(ByVal model As SldWorks.ModelDoc2, ByVal assembly As SldWorks.AssemblyDoc, _
    ByVal path As String, ByVal config As String, ByVal data As Variant)
    Dim component As SldWorks.Component2
    Dim utility As SldWorks.MathUtility
    Activate model
    Set component = assembly.AddComponent5(path, 0, "", True, config, 0#, 0#, 0#)
    If component Is Nothing Then Set component = InsertLoadedComponent(model, assembly, path, config)
    If component Is Nothing Then Err.Raise vbObjectError + 2421, , "Insertion failed: " & path
    If StrComp(component.ReferencedConfiguration, config, vbTextCompare) <> 0 Then _
        Err.Raise vbObjectError + 2422, , "Inserted configuration does not match: " & path
    model.ClearSelection2 True
    If component.Select4(False, Nothing, False) = False Then Err.Raise vbObjectError + 2423, , _
        "Could not select inserted component: " & path
    assembly.UnfixComponent
    Set utility = mApp.GetMathUtility
    mStage = "Positioning " & path
    component.Transform2 = utility.CreateTransform(data)
    model.ClearSelection2 True
    If component.Select4(False, Nothing, False) = False Then Err.Raise vbObjectError + 2423, , _
        "Could not reselect positioned component: " & path
    assembly.FixComponent
    model.ClearSelection2 True
    If component.IsFixed = False Then Err.Raise vbObjectError + 2424, , "Component was not fixed: " & path
    If MatrixError(component.Transform2.ArrayData, data) > MATRIX_TOLERANCE Then _
        Err.Raise vbObjectError + 2425, , "Inserted transform does not match source: " & path
End Sub

Private Sub CloseGenerated()
    If Not mWorking Is Nothing Then
        mApp.CloseDoc mWorking.GetTitle
        Set mWorking = Nothing
    End If
End Sub

Private Sub PutProperty(ByVal manager As SldWorks.CustomPropertyManager, ByVal name As String, ByVal value As String)
    Dim status As Long
    status = manager.Add3(name, 30, value, 2)
    If status <> 0 Then Err.Raise vbObjectError + 2426, , "Could not write generated property: " & name
End Sub

Private Sub Activate(ByVal model As SldWorks.ModelDoc2)
    Dim activated As SldWorks.ModelDoc2
    Dim errors As Long
    Set activated = mApp.ActivateDoc3(model.GetTitle, False, SW_REBUILD_ACTIVE_DOC, errors)
    If activated Is Nothing Or errors <> 0 Then Err.Raise vbObjectError + 2427, , _
        "Activation failed: " & model.GetTitle & "; errors=" & errors
End Sub

Private Function MatrixError(ByVal a As Variant, ByVal b As Variant) As Double
    Dim i As Long
    Dim difference As Double
    For i = 0 To 12
        difference = Abs(CDbl(a(i)) - CDbl(b(i)))
        If difference > MatrixError Then MatrixError = difference
    Next i
End Function

Private Function GeneratedGroupForPath(ByVal path As String) As String
    Dim key As Variant
    Dim group As Object
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If key <> "ROOT" And Len(CStr(group("file"))) > 0 Then
            If StrComp(CStr(group("file")), path, vbTextCompare) = 0 Then
                GeneratedGroupForPath = CStr(key)
                Exit Function
            End If
        End If
    Next key
End Function

Private Sub ValidateOutput(ByVal path As String, Optional ByVal reportPrefix As String = "")
    Dim model As SldWorks.ModelDoc2
    Dim actual As Collection
    Dim n As Object
    Dim s As Object
    Dim parent As Object
    Dim group As Object
    Dim member As Object
    Dim matched As Boolean
    Dim kitMemberBranch As Boolean
    Dim parentGroupKey As String
    Dim memberKey As String
    Dim key As Variant
    Dim count As Long
    Dim maxError As Double
    Dim difference As Double
    Dim expectedPath As String
    Dim report As Object
    Set model = mApp.GetOpenDocumentByName(path)
    If model Is Nothing Then Err.Raise vbObjectError + 2428, , "Saved output is not loaded."
    For Each s In mSource
        s("validated") = False
    Next s
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        Set group("validatedMembers") = Dictionary()
    Next key
    Set actual = Snapshot(model)
    WriteTree actual, reportPrefix & "generated-tree.csv"
    Set report = NewCsvReport()
    WriteCsvLine report, "SourceOccurrence,GeneratedOccurrence,TransformMaxError,Status"
    For Each n In actual
        If n("excluded") Then GoTo NextGeneratedOccurrence
        If n("fixed") = False Then Err.Raise vbObjectError + 2435, , _
            "Reopened output contains an unfixed occurrence: " & n("instance")
        If n("assembly") Then
            If StrComp(mFS.GetParentFolderName(n("path")), mFolder, vbTextCompare) <> 0 Then _
                Err.Raise vbObjectError + 2429, , "Output references an external/production assembly: " & n("path")
            If MatrixError(n("matrix"), IdentityMatrix()) > MATRIX_TOLERANCE Then _
                Err.Raise vbObjectError + 2436, , "Generated assembly does not share the root frame: " & n("instance")
        ElseIf IsLeaf(n) Then
            matched = False
            kitMemberBranch = False
            parentGroupKey = ""
            If n("parent") > 0 Then
                Set parent = actual(n("parent"))
                parentGroupKey = GeneratedGroupForPath(CStr(parent("path")))
            End If
            If Len(parentGroupKey) > 0 Then
                Set group = mGroups(parentGroupKey)
                kitMemberBranch = CBool(group("kind") = "KIT")
            End If
            If kitMemberBranch Then
                For Each member In group("members")
                    memberKey = CStr(member("id"))
                    If group("validatedMembers").Exists(memberKey) = False And _
                        StrComp(CStr(member("path")), CStr(n("path")), vbTextCompare) = 0 And _
                        StrComp(CStr(member("config")), CStr(n("config")), vbTextCompare) = 0 Then
                        difference = MatrixError(member("matrix"), n("matrix"))
                        If difference <= MATRIX_TOLERANCE Then
                            group("validatedMembers").Add memberKey, True
                            WriteCsvLine report, Csv(member("instance")) & "," & Csv(n("instance")) & "," & _
                                Csv(CStr(difference)) & ",PDM_KIT_PASS"
                            If difference > maxError Then maxError = difference
                            count = count + 1
                            matched = True
                            Exit For
                        End If
                    End If
                Next member
            Else
                For Each s In mSource
                    If IsLeaf(s) And s("inKit") = False And s("validated") = False Then
                        If StrComp(s("path"), n("path"), vbTextCompare) = 0 And s("config") = n("config") Then
                            expectedPath = ""
                            If s("destination") <> "ROOT" Then expectedPath = CStr(mGroups(s("destination"))("file"))
                            If n("parent") = 0 Then
                                matched = CBool(s("destination") = "ROOT")
                            ElseIf Len(parentGroupKey) > 0 Then
                                matched = CBool(parentGroupKey = CStr(s("destination")))
                            Else
                                matched = CBool(StrComp(expectedPath, CStr(parent("path")), vbTextCompare) = 0)
                            End If
                            difference = MatrixError(s("matrix"), n("matrix"))
                            If difference > MATRIX_TOLERANCE Then matched = False
                            If matched Then
                                WriteCsvLine report, Csv(s("instance")) & "," & Csv(n("instance")) & "," & _
                                    Csv(CStr(difference)) & ",PASS"
                                If difference > maxError Then maxError = difference
                                s("validated") = True
                                count = count + 1
                                Exit For
                            End If
                        End If
                    End If
                Next s
            End If
            If matched = False Then Err.Raise vbObjectError + 2430, , _
                "Unexpected, duplicated, misplaced or incorrectly configured output occurrence: " & n("instance")
        Else
            Err.Raise vbObjectError + 2431, , "Unexpected excluded output occurrence: " & n("instance")
        End If
NextGeneratedOccurrence:
    Next n
    For Each s In mSource
        If IsLeaf(s) And s("inKit") = False And s("validated") = False Then Err.Raise vbObjectError + 2432, , _
            "Missing source occurrence: " & s("instance")
    Next s
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            For Each member In group("members")
                If group("validatedMembers").Exists(CStr(member("id"))) = False Then Err.Raise _
                    vbObjectError + 2432, , "Missing PDM kit occurrence: " & group("pdmIdentity") & _
                    "; kit occurrence=" & member("instance")
            Next member
        End If
    Next key
    SaveCsvReport report, reportPrefix & "validation.csv"
    LogLine "Source conservation PASS: " & count & " occurrences; max matrix error=" & CStr(maxError)
    ValidateGroupParents actual
End Sub

Private Sub ValidateGroupParents(ByVal actual As Collection)
    Dim key As Variant
    Dim group As Object
    Dim n As Object
    Dim parent As Object
    Dim found As Boolean
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If key <> "ROOT" And (group("count") > 0 Or group("kind") = "KIT") Then
            found = False
            For Each n In actual
                If n("excluded") = False And StrComp(n("path"), group("file"), vbTextCompare) = 0 Then
                    If group("parent") = "ROOT" Then
                        found = CBool(n("parent") = 0)
                    ElseIf n("parent") > 0 Then
                        Set parent = actual(n("parent"))
                        found = CBool(StrComp(parent("path"), mGroups(group("parent"))("file"), vbTextCompare) = 0)
                    End If
                    Exit For
                End If
            Next n
            If found = False Then Err.Raise vbObjectError + 2433, , "Generated group has the wrong parent: " & key
        End If
    Next key
    LogLine "PDM kit roots PASS: every PDM kit has a separate generated top-level branch."
    LogLine "PDM kit membership PASS: overlapping source occurrences are repeated only across their respective kit branches."
    LogLine "Structure hierarchy PASS: all planned assembly parents and identity frames verified."
End Sub

Private Sub WriteTree(ByVal nodes As Collection, ByVal fileName As String)
    Dim report As Object
    Dim n As Object
    Set report = NewCsvReport()
    WriteCsvLine report, "Id,ParentId,Occurrence,File,Configuration,NOTE,Category,Assembly,Suppressed,Envelope,Excluded,Fixed,RootTransform"
    For Each n In nodes
        WriteCsvLine report, CStr(n("id")) & "," & CStr(n("parent")) & "," & Csv(n("instance")) & "," & _
            Csv(n("path")) & "," & Csv(n("config")) & "," & Csv(n("note")) & "," & Csv(n("category")) & "," & _
            CStr(n("assembly")) & "," & CStr(n("suppressed")) & "," & CStr(n("envelope")) & "," & _
            CStr(n("excluded")) & "," & CStr(n("fixed")) & "," & Csv(MatrixText(n("matrix")))
    Next n
    SaveCsvReport report, fileName
End Sub

Private Sub WriteLocations()
    Dim locations As Object
    Dim n As Object
    Dim parent As Object
    Dim key As Variant
    Dim location As String
    Dim report As Object
    Set locations = Dictionary()
    For Each n In mSource
        If IsLeaf(n) And Len(n("category")) > 0 Then
            location = "(root)"
            If n("parent") > 0 Then
                Set parent = mSource(n("parent"))
                location = parent("instance")
            End If
            key = Csv(location) & "," & Csv(n("category"))
            If locations.Exists(key) = False Then locations.Add key, 0&
            locations(key) = locations(key) + 1
        End If
    Next n
    Set report = NewCsvReport()
    WriteCsvLine report, "SourceParentOccurrence,NormalizedNOTE,DirectPartCount"
    For Each key In locations.Keys
        WriteCsvLine report, key & "," & CStr(locations(key))
    Next key
    SaveCsvReport report, "source-kit-locations.csv"
    LogLine "Mapped " & mSource.Count & " source nodes; NOTE locations=" & locations.Count
End Sub

Private Sub WritePlan()
    Dim report As Object
    Dim comparison As Object
    Dim n As Object
    Dim group As Object
    Dim memberKey As Variant
    Dim membersByKey As Object
    Dim member As Object
    Dim line As Object
    Dim key As Variant
    Dim found As Long
    Dim bomQuantity As String
    Set report = NewCsvReport()
    WriteCsvLine report, "Id,Occurrence,File,Configuration,NOTE,Destination,KitConfiguration,Reason"
    Set comparison = NewCsvReport()
    WriteCsvLine comparison, "Classification,PDMKitAssembly,KitConfiguration,PartIdentity,File,ReferencedConfiguration," & _
        "PDMPartNumber,PDMBOMQuantity,GeneratedMembers,Status"
    For Each n In mSource
        If IsLeaf(n) Then
            WriteCsvLine report, n("id") & "," & Csv(n("instance")) & "," & Csv(n("path")) & "," & _
                Csv(n("config")) & "," & Csv(n("note")) & "," & Csv(n("destination")) & ",," & Csv(n("reason"))
        End If
    Next n
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            For Each member In group("members")
                WriteCsvLine report, member("id") & "," & Csv(member("instance")) & "," & Csv(member("path")) & "," & _
                    Csv(member("config")) & ",," & Csv(CStr(key)) & "," & _
                    Csv(group("rootConfiguration")) & "," & Csv(member("reason"))
            Next member
            For Each member In group("discarded")
                WriteCsvLine report, "," & Csv("PDM:" & member("instance")) & "," & Csv(member("path")) & "," & _
                    Csv(member("config")) & ",,DISCARDED," & _
                    Csv(group("rootConfiguration")) & "," & Csv(member("reason"))
            Next member
        End If
    Next key
    SaveCsvReport report, "membership.csv"
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        If group("kind") = "KIT" Then
            Set membersByKey = Dictionary()
            For Each member In group("members")
                memberKey = KitBomKey(CStr(member("path")), CStr(member("config")))
                If membersByKey.Exists(CStr(memberKey)) = False Then membersByKey.Add CStr(memberKey), 0&
                membersByKey(CStr(memberKey)) = CLng(membersByKey(CStr(memberKey))) + 1
            Next member
            For Each memberKey In group("bomLines").Keys
                Set line = group("bomLines")(CStr(memberKey))
                found = 0
                If membersByKey.Exists(CStr(memberKey)) Then found = CLng(membersByKey(CStr(memberKey)))
                WriteCsvLine comparison, "PDM_BOM_LINE," & Csv(group("pdmIdentity")) & "," & _
                    Csv(group("rootConfiguration")) & "," & Csv(line("label")) & "," & Csv(line("file")) & "," & _
                    Csv(line("configuration")) & "," & Csv(line("partNumber")) & "," & CStr(line("quantity")) & "," & _
                    CStr(found) & "," & IIf(found = CLng(line("quantity")), "PASS", "FAIL")
            Next memberKey
            For Each member In group("discarded")
                memberKey = KitBomKey(CStr(member("path")), CStr(member("config")))
                bomQuantity = "0"
                If group("bomLines").Exists(CStr(memberKey)) Then _
                    bomQuantity = CStr(group("bomLines")(CStr(memberKey))("quantity"))
                WriteCsvLine comparison, "DISCARDED," & Csv(group("pdmIdentity")) & "," & _
                    Csv(group("rootConfiguration")) & "," & Csv("PDM:" & member("instance")) & "," & _
                    Csv(mFS.GetFileName(CStr(member("path")))) & "," & Csv(member("config")) & ",," & _
                    bomQuantity & ",0," & Csv(member("reason"))
            Next member
        End If
    Next key
    SaveCsvReport comparison, "pdm-kit-comparison.csv"
    Set report = NewCsvReport()
    WriteCsvLine report, "Group,Parent,Kind,PDMKitAssembly,Configuration,PartCount,Provenance"
    For Each key In mGroups.Keys
        Set group = mGroups(key)
        WriteCsvLine report, Csv(CStr(key)) & "," & Csv(group("parent")) & "," & Csv(group("kind")) & "," & _
            Csv(group("pdmIdentity")) & "," & Csv(group("rootConfiguration")) & "," & _
            group("count") & "," & Csv(group("provenance"))
    Next key
    SaveCsvReport report, "groups.csv"
End Sub

Private Function NewCsvReport() As Object
    Dim report As Object
    Set report = CreateObject("ADODB.Stream")
    report.Type = 2
    report.Charset = "utf-8"
    report.LineSeparator = -1
    report.Open
    Set NewCsvReport = report
End Function

Private Sub WriteCsvLine(ByVal report As Object, ByVal value As String)
    report.WriteText value, 1
End Sub

Private Sub SaveCsvReport(ByVal report As Object, ByVal fileName As String)
    report.SaveToFile mFS.BuildPath(mFolder, fileName), 1
    report.Close
End Sub

Private Function Csv(ByVal value As String) As String
    Csv = """" & Replace(value, """", """""") & """"
End Function

Private Function MatrixText(ByVal data As Variant) As String
    Dim i As Long
    For i = 0 To 15
        If i > 0 Then MatrixText = MatrixText & ";"
        MatrixText = MatrixText & CStr(data(i))
    Next i
End Function

Private Sub LogLine(ByVal text As String)
    Debug.Print text
    If Not mLog Is Nothing Then mLog.WriteLine text
End Sub

' Diagnostic only: records every loaded document with unsaved changes. It never saves, closes or modifies one.
Private Sub LogDirtyDocuments(ByVal context As String)
    Dim model As SldWorks.ModelDoc2
    Dim count As Long
    On Error Resume Next
    Set model = mApp.GetFirstDocument
    Do While Not model Is Nothing
        If CBool(model.GetSaveFlag <> False) Then
            count = count + 1
            LogLine "DIRTY DOCUMENT " & context & ": " & model.GetPathName & "; readOnly=" & _
                CStr(model.IsOpenedReadOnly)
        End If
        Set model = model.GetNext
    Loop
    If count = 0 Then LogLine "No dirty documents " & context
    Err.Clear
End Sub