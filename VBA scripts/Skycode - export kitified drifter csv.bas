Option Explicit

' Requires the SOLIDWORKS and SOLIDWORKS PDM type libraries.
Private Const ASSEMBLY_DOCUMENT As Long = 2
Private Const PDM_END_OF_LIST As Long = -2147220984
Private Const PDM_PATH_NOT_IN_VAULT As Long = -2147220949
Private Const HKEY_CURRENT_USER As Long = &H80000001
Private Const HKEY_LOCAL_MACHINE As Long = &H80000002
Private Const CSV_HEADER As String = "Level,File Name,Part Number,Configuration,Description,Qty,State,Revision,Version,Date Modified,ID,G.P.N,NOTE,OEM,OLD PartNo,Found In,Material,Weight"

#If VBA7 Then
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
#Else
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
#End If

Public Sub ExportKitifiedDrifterCsv()
    Dim app As SldWorks.SldWorks
    Dim model As SldWorks.ModelDoc2
    Dim picker As Object
    Dim folder As Object
    Dim sourcePath As String
    Dim outputPath As String
    On Error GoTo Failed

    Set app = ConnectBomSolidWorks()
    Set model = app.ActiveDoc
    If model Is Nothing Then Err.Raise vbObjectError + 2600, , "Activate a saved drifter assembly in SOLIDWORKS."
    If model.GetType <> ASSEMBLY_DOCUMENT Or Len(model.GetPathName) = 0 Then _
        Err.Raise vbObjectError + 2600, , "Activate a saved drifter assembly in SOLIDWORKS."
    sourcePath = ProductionSourcePath(model.GetPathName)

    Set picker = CreateObject("Shell.Application")
    Set folder = picker.BrowseForFolder(0, "Select a local folder for the merged drifter BOM CSV", &H51)
    If folder Is Nothing Then Exit Sub
    outputPath = ExportDrifterBomToFolder(sourcePath, CStr(folder.Self.Path))
    MsgBox "Drifter and kit BOMs exported:" & vbCrLf & outputPath, vbInformation, "Skycode BOM export"
    Exit Sub
Failed:
    MsgBox "Drifter BOM export failed: " & Err.Description, vbCritical, "Skycode BOM export"
End Sub

Public Function ExportDrifterBomToFolder(ByVal sourcePath As String, ByVal outputFolder As String) As String
    Dim fs As Object
    Dim vault As EdmLib.IEdmVault5
    Dim pdmFile As EdmLib.IEdmFile5
    Dim kitFolder As EdmLib.IEdmFolder5
    Dim sourceFolder As EdmLib.IEdmFolder5
    Dim position As EdmLib.IEdmPos5
    Dim report As Object
    Dim canonicalPath As String
    Dim kitsPath As String
    Dim outputPath As String
    Dim rawPath As String
    Dim fileName As String
    Dim kitCount As Long
    Dim totalRows As Long
    Dim failureNumber As Long
    Dim failureDescription As String
    Dim cleanupDescription As String
    Dim stage As String
    On Error GoTo Failed

    Set fs = CreateObject("Scripting.FileSystemObject")
    If LCase$(fs.GetExtensionName(sourcePath)) <> "sldasm" Then _
        Err.Raise vbObjectError + 2601, , "The source must be a production SLDASM path."
    If Not fs.FolderExists(outputFolder) Then _
        Err.Raise vbObjectError + 2601, , "Output folder does not exist: " & outputFolder
    stage = "Resolving the source in PDM"
    canonicalPath = ResolveBomDrifter(sourcePath, vault, fs)
    kitsPath = BomKitsFolder(canonicalPath, vault, fs)
    Set kitFolder = vault.GetFolderFromPath(kitsPath)
    If kitFolder Is Nothing Then Err.Raise vbObjectError + 2601, , "PDM kit folder not found: " & kitsPath
    If PathIsInPdm(vault, outputFolder) Then _
        Err.Raise vbObjectError + 2601, , "Choose a local output folder outside the PDM vault."
    outputPath = fs.BuildPath(outputFolder, fs.GetBaseName(canonicalPath) & ".csv")
    If fs.FileExists(outputPath) Then _
        Err.Raise vbObjectError + 2601, , "Output already exists; choose another folder: " & outputPath

    rawPath = fs.BuildPath(fs.GetSpecialFolder(2), fs.GetTempName & ".csv")
    If fs.FileExists(rawPath) Then Err.Raise vbObjectError + 2601, , "Temporary file already exists: " & rawPath
    Set report = CreateObject("ADODB.Stream")
    report.Type = 2
    report.Charset = "utf-8"
    report.Open
    report.WriteText CSV_HEADER & vbCrLf
    stage = "Exporting the PDM drifter BOM"
    Set pdmFile = vault.GetFileFromPath(canonicalPath, sourceFolder)
    If pdmFile Is Nothing Then Err.Raise vbObjectError + 2601, , "PDM drifter not found: " & canonicalPath
    totalRows = AppendPdmBom(pdmFile, fs.GetFileName(canonicalPath), rawPath, report, fs)

    stage = "Enumerating the source product's PDM kits"
    Set position = kitFolder.GetFirstFilePosition
    Do
        Set pdmFile = Nothing
        On Error Resume Next
        Set pdmFile = kitFolder.GetNextFile(position)
        failureNumber = Err.Number
        failureDescription = Err.Description
        Err.Clear
        On Error GoTo Failed
        If failureNumber <> 0 Then
            If failureNumber = PDM_END_OF_LIST Then Exit Do
            Err.Raise failureNumber, , failureDescription
        End If
        If pdmFile Is Nothing Then Exit Do
        fileName = CStr(pdmFile.Name)
        If LCase$(fs.GetExtensionName(fileName)) = "sldasm" Then
            stage = "Exporting PDM kit " & fileName
            totalRows = totalRows + AppendPdmBom(pdmFile, fileName, rawPath, report, fs)
            kitCount = kitCount + 1
        End If
    Loop
    If kitCount = 0 Then Err.Raise vbObjectError + 2601, , "No PDM kit assemblies found in " & kitsPath

    stage = "Writing the merged CSV"
    report.SaveToFile outputPath, 1
    report.Close
    Set report = Nothing
    Debug.Print "Exported " & CStr(totalRows) & " BOM rows, including " & CStr(kitCount) & " kits: " & outputPath
    ExportDrifterBomToFolder = outputPath
    Exit Function

Failed:
    failureNumber = Err.Number
    failureDescription = stage & ": " & Err.Description
    On Error Resume Next
    If Not report Is Nothing Then report.Close
    If Not fs Is Nothing And Len(rawPath) > 0 Then
        If fs.FileExists(rawPath) Then fs.DeleteFile rawPath, True
    End If
    If Err.Number <> 0 Then cleanupDescription = "; temporary-file cleanup failed: " & Err.Description
    On Error GoTo 0
    Err.Raise failureNumber, "Skycode.ExportDrifterBomToFolder", failureDescription & cleanupDescription
End Function

Private Function AppendPdmBom(ByVal file As EdmLib.IEdmFile5, ByVal expectedName As String, _
                              ByVal rawPath As String, ByVal report As Object, ByVal fs As Object) As Long
    Dim file7 As EdmLib.IEdmFile7
    Dim bom As EdmLib.IEdmBomView3
    Dim stream As Object
    Dim rows As Collection
    Dim header As Collection
    Dim row As Collection
    Dim indices As Object
    Dim expected As Variant
    Dim column As Variant
    Dim field As String
    Dim line As String
    Dim index As Long
    Dim r As Long
    Dim count As Long
    Set file7 = file
    Set bom = file7.GetComputedBOM(1, 0, "Default", 3)
    If bom Is Nothing Then Err.Raise vbObjectError + 2602, , "PDM returned no computed BOM for " & expectedName
    bom.SaveToCSV rawPath, True
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "unicode"
    stream.Open
    stream.LoadFromFile rawPath
    Set rows = ParseBomCsv(stream.ReadText)
    stream.Close
    fs.DeleteFile rawPath, True
    If rows.Count < 2 Then Err.Raise vbObjectError + 2602, , "PDM BOM contains no root row: " & expectedName

    Set header = rows(1)
    Set indices = CreateObject("Scripting.Dictionary")
    indices.CompareMode = vbTextCompare
    For index = 1 To header.Count
        field = CStr(header(index))
        If indices.Exists(field) Then Err.Raise vbObjectError + 2602, , "Duplicate BOM column: " & field
        indices.Add field, index
    Next index
    expected = Split(CSV_HEADER, ",")
    For Each column In expected
        If Not indices.Exists(CStr(column)) And CStr(column) <> "G.P.N" Then _
            Err.Raise vbObjectError + 2602, , "Missing PDM BOM column " & CStr(column) & " in " & expectedName
    Next column
    For Each column In indices.Keys
        If Not BomHeaderContains(expected, CStr(column)) Then _
            Err.Raise vbObjectError + 2602, , "Unexpected PDM BOM column " & CStr(column) & " in " & expectedName
    Next column

    For r = 2 To rows.Count
        Set row = rows(r)
        If row.Count <> header.Count Then Err.Raise vbObjectError + 2602, , _
            "Invalid field count in " & expectedName & " at CSV row " & CStr(r)
        If r = 2 Then
            If CStr(row(indices("Level"))) <> "1" Or _
               StrComp(Trim$(CStr(row(indices("File Name")))), expectedName, vbTextCompare) <> 0 Then _
                Err.Raise vbObjectError + 2602, , "PDM BOM root does not match " & expectedName
            If StrComp(CStr(row(indices("Part Number"))), fs.GetBaseName(expectedName), vbTextCompare) <> 0 Then _
                Err.Raise vbObjectError + 2602, , "PDM BOM root part number does not match " & expectedName
        ElseIf Left$(CStr(row(indices("Level"))), 2) <> "1." Then
            Err.Raise vbObjectError + 2602, , "Invalid child level in " & expectedName & " at CSV row " & CStr(r)
        End If
        line = ""
        For index = LBound(expected) To UBound(expected)
            If index > LBound(expected) Then line = line & ","
            field = ""
            If indices.Exists(CStr(expected(index))) Then field = CStr(row(indices(CStr(expected(index)))))
            line = line & EncodeBomField(field)
        Next index
        report.WriteText line & vbCrLf
        count = count + 1
    Next r
    AppendPdmBom = count
End Function

Private Function BomHeaderContains(ByVal expected As Variant, ByVal name As String) As Boolean
    Dim column As Variant
    For Each column In expected
        If StrComp(CStr(column), name, vbTextCompare) = 0 Then
            BomHeaderContains = True
            Exit Function
        End If
    Next column
End Function

Private Function EncodeBomField(ByVal value As String) As String
    If InStr(value, ",") > 0 Or InStr(value, """") > 0 Or _
       InStr(value, vbCr) > 0 Or InStr(value, vbLf) > 0 Then
        EncodeBomField = """" & Replace(value, """", """""") & """"
    Else
        EncodeBomField = value
    End If
End Function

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

Private Function ProductionSourcePath(ByVal activePath As String) As String
    Dim fs As Object
    Dim folder As String
    Dim name As String
    Dim source As String
    Dim line As String
    Dim log As Object
    Dim marker As Long
    Set fs = CreateObject("Scripting.FileSystemObject")
    name = fs.GetBaseName(activePath)
    marker = InStrRev(name, " kitified generated ", -1, vbTextCompare)
    If marker = 0 Then
        ProductionSourcePath = activePath
        Exit Function
    End If
    folder = fs.GetParentFolderName(activePath)
    If Not fs.FileExists(fs.BuildPath(folder, "run.txt")) Then _
        Err.Raise vbObjectError + 2604, , "The kitified assembly has no run.txt identifying its source."
    Set log = fs.OpenTextFile(fs.BuildPath(folder, "run.txt"), 1, False, -1)
    Do Until log.AtEndOfStream
        line = log.ReadLine
        If StrComp(Left$(line, Len("Source: ")), "Source: ", vbTextCompare) = 0 Then
            source = Mid$(line, Len("Source: ") + 1)
            Exit Do
        End If
        marker = InStr(1, line, " - Source: ", vbTextCompare)
        If marker > 0 Then
            source = Mid$(line, marker + Len(" - Source: "))
            Exit Do
        End If
    Loop
    log.Close
    marker = InStrRev(name, " kitified generated ", -1, vbTextCompare)
    If Len(source) = 0 Or StrComp(fs.GetBaseName(source), Left$(name, marker - 1), vbTextCompare) <> 0 Then _
        Err.Raise vbObjectError + 2604, , "The kitified assembly does not match the source recorded in run.txt."
    ProductionSourcePath = source
End Function

Private Function PathIsInPdm(ByVal vault As EdmLib.IEdmVault5, ByVal path As String) As Boolean
    Dim vaultName As String
    Dim number As Long
    Dim description As String
    On Error Resume Next
    vaultName = vault.GetVaultNameFromPath(path)
    number = Err.Number
    description = Err.Description
    Err.Clear
    On Error GoTo 0
    If number <> 0 And number <> PDM_PATH_NOT_IN_VAULT And _
       InStr(1, description, "key you specified was not found", vbTextCompare) = 0 Then _
        Err.Raise number, , description
    PathIsInPdm = Len(vaultName) > 0
End Function

Private Function ResolveBomDrifter(ByVal sourcePath As String, ByRef vault As EdmLib.IEdmVault5, _
                                   ByVal fs As Object) As String
    Dim views As Collection
    Dim view As Variant
    Dim candidate As EdmLib.IEdmVault5
    Dim search As Object
    Dim result As Object
    Dim matches As Object
    Dim path As String
    Dim key As Variant
    Dim number As Long
    Dim description As String
    Dim loginFailures As String
    Dim vaultName As String
    Set vault = New EdmLib.EdmVault5
    If PathIsInPdm(vault, sourcePath) Then
        vaultName = vault.GetVaultNameFromPath(sourcePath)
        vault.LoginAuto vaultName, 0
        ResolveBomDrifter = sourcePath
        Exit Function
    End If
    Set views = BomAutoLoginViews()
    Set matches = CreateObject("Scripting.Dictionary")
    matches.CompareMode = vbTextCompare
    For Each view In views
        Set candidate = New EdmLib.EdmVault5
        On Error Resume Next
        candidate.LoginAuto CStr(view), 0
        number = Err.Number
        description = Err.Description
        Err.Clear
        On Error GoTo 0
        If number <> 0 Or Not CBool(candidate.IsLoggedIn <> False) Then
            loginFailures = loginFailures & CStr(view) & ": " & description & "; "
        Else
            Set search = candidate.CreateSearch
            search.FileName = fs.GetFileName(sourcePath)
            Set result = BomSearchResult(search, True)
            Do While Not result Is Nothing
                path = CStr(result.Path)
                If StrComp(fs.GetFileName(path), fs.GetFileName(sourcePath), vbTextCompare) = 0 Then
                    If StrComp(fs.GetFileName(fs.GetParentFolderName(path)), "11-ROCK DRILL CADS", vbTextCompare) = 0 Then
                        If Len(BomKitsFolder(path, candidate, fs, False)) > 0 Then
                            If Not matches.Exists(path) Then matches.Add path, candidate
                        End If
                    End If
                End If
                Set result = BomSearchResult(search, False)
            Loop
        End If
    Next view
    If matches.Count <> 1 Then
        path = ""
        For Each key In matches.Keys
            path = path & CStr(key) & "; "
        Next key
        Err.Raise vbObjectError + 2605, , "Expected one PDM drifter matching " & fs.GetFileName(sourcePath) & _
            "; found " & CStr(matches.Count) & ". Matches: " & path & "Login failures: " & loginFailures
    End If
    For Each key In matches.Keys
        path = CStr(key)
    Next key
    Set vault = matches(path)
    ResolveBomDrifter = path
End Function

Private Function BomAutoLoginViews() As Collection
    Dim reg As Object
    Dim names As Variant
    Dim name As Variant
    Dim root As Variant
    Dim enabled As Variant
    Dim views As New Collection
    Set reg = GetObject("winmgmts:\\.\root\default:StdRegProv")
    reg.EnumKey HKEY_LOCAL_MACHINE, "SOFTWARE\SolidWorks\Applications\PDMWorks Enterprise\Databases", names
    If IsArray(names) Then
        For Each name In names
            root = ""
            enabled = 0
            reg.GetStringValue HKEY_LOCAL_MACHINE, "SOFTWARE\SolidWorks\Applications\PDMWorks Enterprise\Databases\" & _
                CStr(name), "ShellRoot", root
            reg.GetDWORDValue HKEY_CURRENT_USER, "SOFTWARE\SolidWorks\Applications\PDMWorks Enterprise\Vaults\" & _
                CStr(name), "AutoLogin", enabled
            If Len(CStr(root & "")) > 0 And enabled <> 0 Then views.Add CStr(name)
        Next name
    End If
    Set BomAutoLoginViews = views
End Function

Private Function BomSearchResult(ByVal search As Object, ByVal first As Boolean) As Object
    Dim number As Long
    Dim description As String
    On Error Resume Next
    If first Then
        Set BomSearchResult = search.GetFirstResult
    Else
        Set BomSearchResult = search.GetNextResult
    End If
    number = Err.Number
    description = Err.Description
    Err.Clear
    On Error GoTo 0
    If number <> 0 And number <> PDM_END_OF_LIST Then Err.Raise number, , description
End Function

Private Function BomKitsFolder(ByVal sourcePath As String, ByVal vault As EdmLib.IEdmVault5, _
                               ByVal fs As Object, Optional ByVal required As Boolean = True) As String
    Dim cadFolder As String
    Dim path As String
    Dim folder As EdmLib.IEdmFolder5
    cadFolder = fs.GetParentFolderName(sourcePath)
    If StrComp(fs.GetFileName(cadFolder), "11-ROCK DRILL CADS", vbTextCompare) = 0 Then
        path = fs.BuildPath(fs.GetParentFolderName(cadFolder), "12-KITS")
        If fs.FolderExists(path) Then Set folder = vault.GetFolderFromPath(path)
        If Not folder Is Nothing Then
            BomKitsFolder = path
            Exit Function
        End If
    End If
    If required Then Err.Raise vbObjectError + 2605, , _
        "No PDM 12-KITS sibling of the source's 11-ROCK DRILL CADS folder: " & sourcePath
End Function

Private Function ConnectBomSolidWorks() As SldWorks.SldWorks
    Dim app As SldWorks.SldWorks
    Dim wmi As Object
    Dim processes As Object
    Dim process As Object
    Dim fs As Object
    Dim sessionId As Long
    Dim processId As Long
    Dim count As Long
    Dim version As String
    Dim genericError As String
    On Error Resume Next
    Set app = GetObject(, "SldWorks.Application")
    If Err.Number = 0 And Not app Is Nothing Then
        Set ConnectBomSolidWorks = app
        Exit Function
    End If
    genericError = Err.Description
    Err.Clear
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    sessionId = wmi.Get("Win32_Process.Handle='" & CStr(GetCurrentProcessId()) & "'").SessionId
    Set processes = wmi.ExecQuery("SELECT ProcessId, ExecutablePath FROM Win32_Process " & _
        "WHERE Name='SLDWORKS.exe' AND SessionId=" & CStr(sessionId))
    For Each process In processes
        count = count + 1
        processId = CLng(process.ProcessId)
        If Not IsNull(process.ExecutablePath) Then version = fs.GetFileVersion(CStr(process.ExecutablePath))
    Next process
    If count <> 1 Or InStr(version, ".") = 0 Then _
        Err.Raise vbObjectError + 2606, , "Expected exactly one running SOLIDWORKS instance with a known version."
    Set app = GetObject(, "SldWorks.Application." & Split(version, ".")(0))
    If app Is Nothing Then Err.Raise vbObjectError + 2606, , "SOLIDWORKS returned no application."
    If app.GetProcessID <> processId Then Err.Raise vbObjectError + 2606, , "Connected to the wrong SOLIDWORKS process."
    Set ConnectBomSolidWorks = app
    Exit Function
Failed:
    Err.Raise vbObjectError + 2606, , "Could not connect to SOLIDWORKS. " & genericError & "; " & Err.Description
End Function
