VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   6645
   ClientLeft      =   75
   ClientTop       =   315
   ClientWidth     =   12990
   Icon            =   "frmUpdate.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6645
   ScaleWidth      =   12990
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' KHAI BÁO API SLEEP
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Declare Function SendMessageW Lib "user32" ( _
                                      ByVal hwnd As Long, _
                                      ByVal msg As Long, _
                                      ByVal wParam As Long, _
                                      lParam As Any) As Long
Private Declare Function MessageBoxW Lib "user32" ( _
                                     ByVal hwnd As Long, _
                                     ByVal lpText As Long, _
                                     ByVal lpCaption As Long, _
                                     ByVal wType As Long) As Long

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, source As Any, ByVal Length As Long)
Private Declare Function GetAdaptersInfo Lib "iphlpapi" (lpAdapterInfo As Any, lpSize As Long) As Long

Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _
                                      (ByVal hwnd As Long, _
                                       ByVal lpOperation As String, _
                                       ByVal lpFile As String, _
                                       ByVal lpParameters As String, _
                                       ByVal lpDirectory As String, _
                                       ByVal nShowCmd As Long) As Long

Private Declare Function GetFileAttributes Lib "kernel32" _
                                           Alias "GetFileAttributesA" (ByVal lpFileName As String) As Long

Private Const FILE_ATTRIBUTE_DIRECTORY = &H10
Private Const INVALID_FILE_ATTRIBUTES = -1


' Các h?ng s? hi?n th? c?a s?
Private Const SW_HIDE As Long = 0          ' Ch?y ng?m hoàn toàn
Private Const SW_SHOWNORMAL As Long = 1    ' Hi?n bình thu?ng
Private Const SW_SHOW As Long = 5          ' Hi?n và activate
Private Const SW_SHOWMAXIMIZED As Long = 3    ' Phóng to
Private Const SW_SHOWMINIMIZED As Long = 2    ' Thu nh?


Private Const TH32CS_SNAPPROCESS As Long = &H2
Private Const MAX_PATH As Long = 260
Private Type PROCESSENTRY32
    dwSize As Long
    cntUsage As Long
    th32ProcessID As Long
    th32DefaultHeapID As Long
    th32ModuleID As Long
    cntThreads As Long
    th32ParentProcessID As Long
    pcPriClassBase As Long
    dwFlags As Long
    szExeFile As String * MAX_PATH
End Type

Private Declare Function CreateToolhelp32Snapshot Lib "kernel32" _
                                                  (ByVal dwFlags As Long, ByVal th32ProcessID As Long) As Long

Private Declare Function Process32First Lib "kernel32" _
                                        (ByVal hSnapshot As Long, lppe As Any) As Long

Private Declare Function Process32Next Lib "kernel32" _
                                       (ByVal hSnapshot As Long, lppe As Any) As Long

Private Declare Function CloseHandle Lib "kernel32" _
                                     (ByVal hObject As Long) As Long
Dim isconti As Boolean
Public Function GetMacAddress() As String
    Const OFFSET_LENGTH As Long = 400
    Dim lSize As Long
    Dim baBuffer() As Byte
    Dim lIdx As Long
    Dim sRetVal As String

    Call GetAdaptersInfo(ByVal 0, lSize)
    If lSize <> 0 Then
        ReDim baBuffer(0 To lSize - 1) As Byte
        Call GetAdaptersInfo(baBuffer(0), lSize)
        Call CopyMemory(lSize, baBuffer(OFFSET_LENGTH), 4)
        For lIdx = OFFSET_LENGTH + 4 To OFFSET_LENGTH + 4 + lSize - 1
            sRetVal = IIf(LenB(sRetVal) <> 0, sRetVal & ":", vbNullString) & Right$("0" & Hex$(baBuffer(lIdx)), 2)
        Next
    End If
    GetMacAddress = sRetVal
End Function
' Hàm ki?m tra process dang ch?y theo tên EXE
Public Function IsProcessRunning(ByVal processName As String) As Boolean
    Dim hSnapshot As Long
    Dim pe As PROCESSENTRY32
    Dim ret As Long
    Dim exeName As String

    processName = UCase$(Trim$(processName))
    If processName = "" Then Exit Function

    hSnapshot = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0&)
    If hSnapshot = -1 Then Exit Function

    pe.dwSize = Len(pe)

    ' Dùng AddressOf d? truy?n d?a ch? c?a pe
    ret = Process32First(hSnapshot, pe)

    Do While ret <> 0
        exeName = Left$(pe.szExeFile, InStr(pe.szExeFile, Chr$(0)) - 1)
        If UCase$(exeName) = processName Then
            IsProcessRunning = True
            CloseHandle hSnapshot
            Exit Function
        End If
        ret = Process32Next(hSnapshot, pe)
    Loop

    CloseHandle hSnapshot
    IsProcessRunning = False
End Function

Private Function ReadTxt(filePath As String) As String
    Dim fileNumber As Integer
    Dim content As String

    On Error GoTo ErrorHandler

    ' Ki?m tra file t?n t?i
    If Dir(filePath) = "" Then
        ReadTxt = "File không t?n t?i: " & filePath
        Exit Function
    End If

    ' L?y file number
    fileNumber = FreeFile

    ' M? file d? d?c
    Open filePath For Input As #fileNumber

    ' Ð?c toàn b? n?i dung
    If LOF(fileNumber) > 0 Then
        content = Input$(LOF(fileNumber), #fileNumber)
    End If

    ' Ðóng file
    Close #fileNumber

    ' Tr? v? n?i dung
    ReadTxt = content
    Exit Function

ErrorHandler:
    ReadTxt = "L?i d?c file: " & Err.Description
    On Error Resume Next
    Close #fileNumber
End Function
Public Function FolderExists(path As String) As Boolean
    Dim attr As Long
    attr = GetFileAttributes(path)

    If attr = INVALID_FILE_ATTRIBUTES Then Exit Function
    FolderExists = (attr And FILE_ATTRIBUTE_DIRECTORY) <> 0
End Function
Public Function TrimAll(ByVal text As String) As String
    If Len(text) = 0 Then Exit Function

    Dim result As String
    Dim i As Long
    Dim ch As String

    result = ""

    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)

        ' Ch? gi? l?i ký t? không ph?i whitespace
        Select Case ch
        Case " " To " "  ' Kho?ng tr?ng thông thu?ng
            ' B? qua
        Case vbCr, vbLf, vbTab, vbVerticalTab, vbFormFeed
            ' B? qua các ký t? di?u khi?n
        Case Else
            result = result & ch
        End Select
    Next i

    TrimAll = result
End Function
Public Function FindRunningExeInFolder(destFolder As String) As String
    Dim folderPath As String
    Dim f As String
    Dim exeName As String

    folderPath = destFolder
    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    ' Quét t?t c? .exe trong thu m?c
    f = Dir(folderPath & "*.exe", vbNormal)

    Do While f <> ""
        exeName = f  ' l?y tên exe
        
        ' ki?m tra xem exe này có dang ch?y hay không
        If IsProcessRunning(exeName) Then
            FindRunningExeInFolder = folderPath & exeName
            Exit Function
        End If

        f = Dir() ' file exe ti?p theo
    Loop

    FindRunningExeInFolder = "" ' không có exe nào ch?y
End Function
Public Function GetFileName(fullPath As String) As String
    GetFileName = Mid$(fullPath, InStrRev(fullPath, "\") + 1)
End Function


Private Sub Form_Load()
    Dim tes As String
    isconti = False

    Dim ismaychu As Boolean
    Dim uncPath As String
    Dim fileName As String
    Dim sourceFile As String
    Dim destFile As String
    Dim destFolder As String
    ' Ðu?ng d?n thu m?c m?ng c?n tìm (có kho?ng tr?ng nên c?n th?n)


    Dim originPath As String
    originPath = App.path
    Dim serverpath As String
    serverpath = originPath & "\serverpath.txt"
    If Not FileExists(serverpath) Then
        MsgBox "Chua thiet lap dia chi"
        Exit Sub
    Else
        ' If GetMacAddress() = "00:19:99:C3:CD:8E" Then
        ' MsgBox "Dang cap nhat cho may chu"
        ' uncPath = "D:\\Ke toan 2025 New\2 Copi vao dung 3"
        'Else
        'MsgBox "Dang cap nhat cho may khach"
        uncPath = Trim(ReadTxt(serverpath))
    End If

    'uncPath = "E:\Ke toan 2025 New\2 Copi vao dung 3"

    If Dir(uncPath, vbDirectory) = "" Then
        MsgBox "Không th? truy c?p thu m?c:" & vbCrLf & uncPath & vbCrLf & _
               "Ki?m tra k?t n?i m?ng LAN ho?c quy?n truy c?p!", vbCritical
        Exit Sub
    End If
    fileName = Dir(uncPath & "\*VietStar*", vbNormal)
    sourceFile = uncPath & "\" & fileName


    'originPath = "D:\Tao moi 23\Tao moi 25\Hoadon"
    destFolder = ReplaceText(originPath, "\Hoadon", "")
    destFile = destFolder & "\" & fileName

    'Thuc hien copy tool truoc
    'Doc version cua copy vao dung truoc
    Dim txtPath As String
    txtPath = uncPath & "\" & "Tools\version.txt"

    Dim content As String
    content = ReadTxt(txtPath)

    'Kiem tra file version xem có chua
    Dim folderPath As String
    Dim filePath As String
    folderPath = "D:\Tao moi 23\Tao moi 25\Hoadon"
    filePath = originPath & "\version.txt"
    Dim isDownload As Boolean
    Dim fileNumber As Integer
    If Not FileExists(filePath) Then
        ' T?o file version.txt
        If CreateVersionFile(filePath, content) Then
            isDownload = True
            'MsgBox "Ðã t?o file version.txt t?i:" & vbCrLf & filePath, vbInformation
        Else
            MsgBox "Không th? t?o file version.txt", vbExclamation
        End If
    Else

        'kiem tra phien ban
        Dim content2 As String
        content2 = ReadTxt(filePath)
        fileNumber = FreeFile
        If Trim(content) <> Trim(content2) Then
            isDownload = True
            On Error Resume Next
            Open filePath For Output As #fileNumber
            If Err.Number = 0 Then
                Print #fileNumber, content;
                Close #fileNumber
                'MsgBox "Ðã ghi dè file version.txt thành công!", vbInformation
            Else
                MsgBox "L?i khi ghi dè file!", vbExclamation
            End If
        End If
    End If


    'Cap nhat report
    Dim reportPath As String
    reportPath = destFolder & "\REPORTS"
    Dim rpServer As String
    rpServer = uncPath & "\REPORTS"
    Dim fn As String
    fn = Dir(rpServer & "\*.rpt")
    Dim srcFilePath As String
    Dim destFilePath As String
    Do While fn <> ""
        ' Xây d?ng du?ng d?n d?y d?
        srcFilePath = rpServer & "\" & fn
        destFilePath = reportPath & "\" & fn

        ' Ki?m tra file dích dã t?n t?i chua (FileCopy s? ghi dè t? d?ng)
        ' Sao chép file
        On Error Resume Next
        FileCopy srcFilePath, destFilePath

        ' Ki?m tra l?i n?u có

        On Error GoTo 0

        ' L?y file ti?p theo
        fn = Dir()
    Loop
    Dim p1 As String
    Dim p1c As String
    Dim p12 As String
    Dim p12c As String
    Dim p13 As String
    Dim p13c As String
    Dim p14 As String
    Dim p14c As String

    Dim closexml1 As String
    Dim closexml1c As String
    Dim closexml2 As String
    Dim closexml2c As String
    'Copy tool
    If isDownload = True Then
        closexml1 = destFolder & "\Tools\Debug\ClosedXML.pdb"
        closexml1c = uncPath & "\Tools\Debug\ClosedXML.pdb"

        If Dir(closexml1c) <> "" Then
            ' N?u file dích dã t?n t?i thì m?i xóa
            If Dir(closexml1) <> "" Then
                Kill closexml1
            End If
            ' Luôn copy
            FileCopy closexml1c, closexml1
        Else
            MsgBox closexml1c & " Khong ton tai"
        End If

        closexml2 = destFolder & "\Tools\Debug\ClosedXML.dll"
        closexml2c = uncPath & "\Tools\Debug\ClosedXML.dll"

        If Dir(closexml1c) <> "" Then
            ' N?u file dích dã t?n t?i thì m?i xóa
            If Dir(closexml2) <> "" Then
                Kill closexml2
            End If
            ' Luôn copy
            FileCopy closexml2c, closexml2
        Else
            MsgBox closexml2c & " Khong ton tai"
        End If

        p1 = destFolder & "\Tools\Debug\SaovietTax.exe"
        p1c = uncPath & "\Tools\Debug\SaovietTax.exe"

        ' L?y tên exe
        Dim exeName As String
        exeName = GetFileName(p1)

        ' Kill process tru?c
        KillProcessByName exeName

        Sleep 2000    ' d?i process t?t h?n

        If Dir(p1) <> "" Then
            Kill p1
            FileCopy p1c, p1
        Else
            MsgBox p1 & "Khong tin tai"
        End If

        p12 = destFolder & "\Tools\Debug\SaovietTax.exe.manifest"
        p12c = uncPath & "\Tools\Debug\SaovietTax.exe.manifest"
        If Dir(p12) <> "" Then
            Kill p12
            FileCopy p12c, p12
        End If

        p13 = destFolder & "\Tools\Debug\SaovietTax.pdb"
        p13c = uncPath & "\Tools\Debug\SaovietTax.pdb"
        If Dir(p13) <> "" Then
            Kill p13
            FileCopy p13c, p13
        End If

        p14 = destFolder & "\Tools\Debug\SaovietTax.exe.Config"
        p14c = uncPath & "\Tools\Debug\SaovietTax.exe.Config"
        If Dir(p14) <> "" Then
            Kill p14
            FileCopy p14c, p14
        End If
    End If
    ' MsgBox isDownload
    If isDownload = True Then

        Dim fullPath As String

        fullPath = FindRunningExeInFolder(destFolder)
        'MsgBox fullPath
        On Error GoTo ErrorHandler  ' B?t d?u x? lý l?i
        Dim getonlyName As String
        getonlyName = GetFileName(fullPath)
        ' T?t ?ng d?ng dang ch?y
        KillProcessByName getonlyName  ' T?t ?ng d?ng myapp.exe
        'MsgBox "Th?c hi?n dóng ?ng d?ng"
        Dim s As String
        s = ChrW(272) & ChrW(227) & ChrW(32) & ChrW(99) & ChrW(7853) & ChrW(112) & ChrW(32) & ChrW(110) & ChrW(104) & ChrW(7853) & ChrW(116) & ChrW(32) & ChrW(116) & ChrW(104) & ChrW(224) & ChrW(110) & ChrW(104) & ChrW(32) & ChrW(99) & ChrW(244) & ChrW(110) & ChrW(103)
        MessageBoxW Me.hwnd, StrPtr(s), StrPtr("Thông báo"), vbOKOnly


        ' === XÓA FILE CU AN TOÀN ===

        If Dir(fullPath) <> "" Then
            Kill fullPath
            ' MsgBox "Th?c hi?n xóa file cu"
            s = ChrW(84) & ChrW(104) & ChrW(7921) & ChrW(99) & ChrW(32) & ChrW(104) & ChrW(105) & ChrW(7879) & ChrW(110) & ChrW(32) & ChrW(120) & ChrW(111) & ChrW(225) & ChrW(32) & ChrW(102) & ChrW(105) & ChrW(108) & ChrW(101) & ChrW(32) & ChrW(99) & ChrW(361)
            'MessageBoxW Me.hwnd, StrPtr(s), StrPtr("Thông báo"), vbOKOnly

        End If

        ' === COPY FILE M?I ===
        FileCopy sourceFile, destFile
        'MsgBox "Th?c hi?n copy file m?i"
        s = ChrW(84) & ChrW(104) & ChrW(7921) & ChrW(99) & ChrW(32) & ChrW(104) & ChrW(105) & ChrW(7879) & ChrW(110) & ChrW(32) & ChrW(99) & ChrW(111) & ChrW(112) & ChrW(121) & ChrW(32) & ChrW(102) & ChrW(105) & ChrW(108) & ChrW(101) & ChrW(32) & ChrW(109) & ChrW(7899) & ChrW(105)
        'MessageBoxW Me.hwnd, StrPtr(s), StrPtr("Thông báo"), vbOKOnly

        Name destFile As fullPath

        ' === KH?I Ð?NG L?I ?NG D?NG ===
        Dim result As Long
        result = ShellExecute(0, "open", fullPath, vbNullString, App.path, SW_SHOW)

        ' N?u d?n dây không có l?i ? thoát hàm bình thu?ng


ErrorHandler:
        ' Báo l?i chi ti?t cho ngu?i dùng/ngu?i phát tri?n
        ' MsgBox "Ðã x?y ra l?i trong quá trình c?p nh?t file:" & vbCrLf & _
          "L?i s?: " & Err.Number & vbCrLf & _
          "Mô t?: " & Err.Description & vbCrLf & _
          "File: " & destFile, vbCritical, "L?i c?p nh?t"

    End If


    Unload Me
End Sub

 

' Ki?m tra file t?n t?i
Public Function FileExists(filePath As String) As Boolean
    On Error GoTo ErrorHandler

    If Dir(filePath) <> "" Then
        FileExists = True
    Else
        FileExists = False
    End If

    Exit Function

ErrorHandler:
    FileExists = False
End Function

' T?o thu m?c
Public Function CreateFolder(folderPath As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim fso As Object
    
    ' Dùng FileSystemObject d? t?o thu m?c (k? c? nested)
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FolderExists(folderPath) Then
        fso.CreateFolder folderPath
    End If
    
    ' Ki?m tra l?i
    CreateFolder = fso.FolderExists(folderPath)
    
    Set fso = Nothing
    Exit Function
    
ErrorHandler:
    CreateFolder = False
    Set fso = Nothing
End Function
' T?o file version.txt v?i n?i dung
Public Function CreateVersionFile(filePath As String, content As String) As Boolean
    Dim fileNumber As Integer

    On Error GoTo ErrorHandler

    ' L?y file number
    fileNumber = FreeFile

    ' T?o file m?i (Output mode s? t?o file n?u chua có)
    Open filePath For Output As #fileNumber

    ' Ghi n?i dung
    Print #fileNumber, content

    ' Ðóng file
    Close #fileNumber

    ' Ki?m tra file dã du?c t?o
    CreateVersionFile = FileExists(filePath)

    Exit Function

ErrorHandler:
    CreateVersionFile = False
    On Error Resume Next
    Close #fileNumber
End Function


' Ghi n?i dung vào file (ghi dè)
Public Function WriteToFile(filePath As String, content As String) As Boolean
    Dim fileNumber As Integer
    
    On Error GoTo ErrorHandler
    
    fileNumber = FreeFile
    Open filePath For Output As #fileNumber
    Print #fileNumber, content
    Close #fileNumber
    
    WriteToFile = True
    Exit Function
    
ErrorHandler:
    WriteToFile = False
    On Error Resume Next
    Close #fileNumber
End Function
Public Sub KillProcess(processName As String)
    Dim cmd As String
    ' taskkill /f: force kill, /im: image name
    cmd = "taskkill /f /im " & processName
    Shell cmd, vbHide
End Sub

' Hàm Replace t? vi?t cho VB6 - không c?n Service Pack
Public Function ReplaceText(ByVal SourceString As String, _
                            ByVal Find As String, _
                            ByVal ReplaceWith As String, _
                            Optional ByVal CompareMode As VbCompareMethod = vbBinaryCompare) As String
    Dim nPos As Long
    Dim sResult As String

    sResult = SourceString
    nPos = InStr(1, sResult, Find, CompareMode)

    Do While nPos > 0
        sResult = Left$(sResult, nPos - 1) & ReplaceWith & Mid$(sResult, nPos + Len(Find))
        nPos = InStr(nPos + Len(ReplaceWith), sResult, Find, CompareMode)
    Loop

    ReplaceText = sResult
End Function

Private Function KillProcessByName(ByVal exeName As String) As Boolean
    Dim objWMIService As Object
    Dim colProcesses As Object
    Dim objProcess As Object
    Dim ret As Long

    On Error GoTo ErrorHandler
    Set objWMIService = GetObject("winmgmts:\\.\root\cimv2")
    Set colProcesses = objWMIService.ExecQuery("SELECT * FROM Win32_Process WHERE Name = '" & exeName & "'")

    For Each objProcess In colProcesses
        ret = objProcess.Terminate(0)
    Next

    KillProcessByName = True
    Exit Function

ErrorHandler:
    KillProcessByName = False
End Function
 
