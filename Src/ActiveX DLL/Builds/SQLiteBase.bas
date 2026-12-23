Attribute VB_Name = "SQLiteBase"
Option Explicit
#If (VBA7 = 0) Then
Private Enum LongPtr
[_]
End Enum
#End If
#If Win64 Then
Private Const NULL_PTR As LongPtr = 0
Private Const PTR_SIZE As Long = 8
#Else
Private Const NULL_PTR As Long = 0
Private Const PTR_SIZE As Long = 4
#End If
#Const VBSQLITE_OBJ = (TWINBASIC <> 0 And VBSQLITE_DYN = 0)
#If VBA7 Then
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As LongPtr)
Private Declare PtrSafe Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Function lstrlenA Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
Private Declare PtrSafe Function HeapSize Lib "kernel32" (ByVal hHeap As LongPtr, ByVal dwFlags As Long, ByVal lpMem As LongPtr) As LongPtr
Private Declare PtrSafe Function HeapFree Lib "kernel32" (ByVal hHeap As LongPtr, ByVal dwFlags As Long, ByVal lpMem As LongPtr) As Long
Private Declare PtrSafe Function GetProcessHeap Lib "kernel32" () As LongPtr
#Else
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As Long) As Long
Private Declare Function lstrlenA Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
Private Declare Function HeapSize Lib "kernel32" (ByVal hHeap As Long, ByVal dwFlags As Long, ByVal lpMem As Long) As Long
Private Declare Function HeapFree Lib "kernel32" (ByVal hHeap As Long, ByVal dwFlags As Long, ByVal lpMem As Long) As Long
Private Declare Function GetProcessHeap Lib "kernel32" () As Long
#End If
Private Const CP_UTF8 As Long = 65001
Private Const JULIANDAY_OFFSET As Double = 2415018.5
Private Const UNIXEPOCH_OFFSET As Double = 25569#
Private Const MEM_COMMIT As Long = &H1000
Private Const MEM_RELEASE As Long = &H8000&
Private Const PAGE_EXECUTE_READWRITE As Long = &H40
Private SQLiteRefCount As Long

#If VBSQLITE_DYN Then

#If VBA7 Then
Private Declare PtrSafe Function GetModuleHandleEx Lib "kernel32" Alias "GetModuleHandleExW" (ByVal dwFlags As Long, ByVal lpModuleName As LongPtr, ByRef phModule As LongPtr) As LongPtr
Private Declare PtrSafe Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameW" (ByVal hModule As LongPtr, ByVal lpFileName As LongPtr, ByVal nSize As Long) As Long
Private Declare PtrSafe Function LoadLibraryEx Lib "kernel32" Alias "LoadLibraryExW" (ByVal lpLibFileName As LongPtr, ByVal hFile As LongPtr, ByVal dwFlags As Long) As LongPtr
Private Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal hLibModule As LongPtr) As Long
#Else
Private Declare Function GetModuleHandleEx Lib "kernel32" Alias "GetModuleHandleExW" (ByVal dwFlags As Long, ByVal lpModuleName As Long, ByRef phModule As Long) As Long
Private Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameW" (ByVal hModule As Long, ByVal lpFileName As Long, ByVal nSize As Long) As Long
Private Declare Function LoadLibraryEx Lib "kernel32" Alias "LoadLibraryExW" (ByVal lpLibFileName As Long, ByVal hFile As Long, ByVal dwFlags As Long) As Long
Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long
#End If
Private Const GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS As Long = &H4, GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT As Long = &H2
Private Const MAX_PATH As Long = 260, MAX_PATH_W As Long = 32767
Private Const LOAD_WITH_ALTERED_SEARCH_PATH As Long = &H8
Private SQLiteLibrary As LongPtr

Public Sub SQLiteModuleMarker()
End Sub

#End If

Public Sub SQLiteAddRef()
' It is recommended that applications always invoke sqlite3_initialize() directly prior to using any other functions.
' Future releases of SQLite may require this. In other words, the behavior exhibited when SQLite is compiled with SQLITE_OMIT_AUTOINIT might become the default behavior in some future release of SQLite.
If SQLiteRefCount = 0 Then
    
    #If VBSQLITE_DYN Then
    
    If SQLiteLibrary = NULL_PTR Then
        Dim hModule As LongPtr
        If GetModuleHandleEx(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS Or GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT, AddressOf SQLiteModuleMarker, hModule) <> 0 Then
            Dim PathName As String, Buffer As String, RetVal As Long
            Buffer = String$(MAX_PATH, vbNullChar)
            RetVal = GetModuleFileName(hModule, StrPtr(Buffer), MAX_PATH)
            If RetVal = MAX_PATH Then ' Path > MAX_PATH
                Buffer = String$(MAX_PATH_W, vbNullChar)
                RetVal = GetModuleFileName(hModule, StrPtr(Buffer), MAX_PATH_W)
            End If
            If RetVal > 0 Then
                Buffer = Left$(Buffer, RetVal)
                PathName = Left$(Buffer, InStrRev(Buffer, "\"))
            End If
            If Not PathName = vbNullString Then
                #If Win64 Then
                SQLiteLibrary = LoadLibraryEx(StrPtr(PathName & "sqlite3win64.dll"), NULL_PTR, LOAD_WITH_ALTERED_SEARCH_PATH)
                #Else
                SQLiteLibrary = LoadLibraryEx(StrPtr(PathName & "sqlite3win32.dll"), NULL_PTR, LOAD_WITH_ALTERED_SEARCH_PATH)
                #End If
            End If
        End If
    End If
    
    #End If
    
    stub_sqlite3_initialize
End If
SQLiteRefCount = SQLiteRefCount + 1
End Sub

Public Sub SQLiteRelease()
SQLiteRefCount = SQLiteRefCount - 1
If SQLiteRefCount = 0 Then
    stub_sqlite3_shutdown
    
    #If VBSQLITE_DYN Then
    
    If SQLiteLibrary <> NULL_PTR Then
        FreeLibrary SQLiteLibrary
        SQLiteLibrary = NULL_PTR
    End If
    
    #End If
    
End If
End Sub

#If VBA7 Then
Public Sub SQLiteOverloadBuiltinFunctions(ByVal hDB As LongPtr)
#Else
Public Sub SQLiteOverloadBuiltinFunctions(ByVal hDB As Long)
#End If
Const STR_LOWER_UTF8 As Currency = 49132859.7868@
Const STR_UPPER_UTF8 As Currency = 49132813.9381@
Const STR_LIKE_UTF8 As Currency = 170153.8156@
Const STR_NOCASE_UTF8 As Currency = 11154622955.0958@
If hDB <> NULL_PTR Then
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_LOWER_UTF8), 1, SQLITE_UTF8 Or SQLITE_DETERMINISTIC Or SQLITE_INNOCUOUS, 0, AddressOf SQLiteFunctionLowerUpper, NULL_PTR, NULL_PTR, NULL_PTR
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_LOWER_UTF8), 1, SQLITE_UTF16 Or SQLITE_DETERMINISTIC Or SQLITE_INNOCUOUS, 0, AddressOf SQLiteFunctionLowerUpper, NULL_PTR, NULL_PTR, NULL_PTR
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_UPPER_UTF8), 1, SQLITE_UTF8 Or SQLITE_DETERMINISTIC Or SQLITE_INNOCUOUS, 1, AddressOf SQLiteFunctionLowerUpper, NULL_PTR, NULL_PTR, NULL_PTR
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_UPPER_UTF8), 1, SQLITE_UTF16 Or SQLITE_DETERMINISTIC Or SQLITE_INNOCUOUS, 1, AddressOf SQLiteFunctionLowerUpper, NULL_PTR, NULL_PTR, NULL_PTR
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_LIKE_UTF8), 2, SQLITE_UTF8 Or SQLITE_DETERMINISTIC Or SQLITE_INNOCUOUS, 0, AddressOf SQLiteFunctionLike, NULL_PTR, NULL_PTR, NULL_PTR
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_LIKE_UTF8), 3, SQLITE_UTF8, 0, NULL_PTR, NULL_PTR, NULL_PTR, NULL_PTR
    stub_sqlite3_create_collation_v2 hDB, VarPtr(STR_NOCASE_UTF8), SQLITE_UTF8, 0, AddressOf SQLiteFunctionNoCaseCollating, NULL_PTR
End If
End Sub

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Function SQLiteFunctionLowerUpper CDecl(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#Else
Public Function SQLiteFunctionLowerUpper(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#End If
#Else
Public Function SQLiteFunctionLowerUpper(ByVal pCtx As Long, ByVal cArg As Long, ByVal pArgValue As Long) As Long
#End If
If cArg = 1 Then
    Dim pValue As LongPtr
    CopyMemory pValue, ByVal pArgValue, PTR_SIZE
    Dim Ptr As LongPtr
    Ptr = stub_sqlite3_value_text16(pValue)
    If Ptr <> NULL_PTR Then
        Dim Text As String, cbText As Long
        cbText = stub_sqlite3_value_bytes16(pValue)
        If cbText > 0 Then
            If stub_sqlite3_user_data(pCtx) = 0 Then
                Text = LCase$(SQLiteUTF16PtrToStr(Ptr, cbText \ 2))
            Else
                Text = UCase$(SQLiteUTF16PtrToStr(Ptr, cbText \ 2))
            End If
            stub_sqlite3_result_text16 pCtx, StrPtr(Text), -1, SQLITE_TRANSIENT
        Else
            stub_sqlite3_result_text16 pCtx, StrPtr(""), 0, SQLITE_TRANSIENT
        End If
    Else
        stub_sqlite3_result_null pCtx
    End If
End If
End Function

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Function SQLiteFunctionLike CDecl(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#Else
Public Function SQLiteFunctionLike(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#End If
#Else
Public Function SQLiteFunctionLike(ByVal pCtx As Long, ByVal cArg As Long, ByVal pArgValue As Long) As Long
#End If
If cArg = 2 Then
    Dim pValue(0 To 1) As LongPtr
    CopyMemory pValue(0), ByVal pArgValue, PTR_SIZE * 2
    If stub_sqlite3_value_bytes(pValue(0)) > SQLITE_MAX_LIKE_PATTERN_LENGTH Then
        stub_sqlite3_result_error_toobig pCtx
        Exit Function
    End If
    Dim Ptr_0 As LongPtr, Ptr_1 As LongPtr
    Ptr_0 = stub_sqlite3_value_text(pValue(0))
    Ptr_1 = stub_sqlite3_value_text(pValue(1))
    If Ptr_0 <> NULL_PTR And Ptr_1 <> NULL_PTR Then
        Dim szPattern As String, szString As String
        szPattern = SQLiteUTF8PtrToStr(Ptr_0, stub_sqlite3_value_bytes(pValue(0)))
        szString = SQLiteUTF8PtrToStr(Ptr_1, stub_sqlite3_value_bytes(pValue(1)))
        If TextCompareLike(szString, szPattern) Then
            stub_sqlite3_result_int pCtx, 1
        Else
            stub_sqlite3_result_int pCtx, 0
        End If
    Else
        stub_sqlite3_result_null pCtx
    End If
End If
End Function

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Function SQLiteFunctionNoCaseCollating CDecl(ByVal pNotUsed As LongPtr, ByVal nKey1 As Long, ByVal pKey1 As LongPtr, ByVal nKey2 As Long, ByVal pKey2 As LongPtr) As Long
#Else
Public Function SQLiteFunctionNoCaseCollating(ByVal pNotUsed As LongPtr, ByVal nKey1 As Long, ByVal pKey1 As LongPtr, ByVal nKey2 As Long, ByVal pKey2 As LongPtr) As Long
#End If
#Else
Public Function SQLiteFunctionNoCaseCollating(ByVal pNotUsed As Long, ByVal nKey1 As Long, ByVal pKey1 As Long, ByVal nKey2 As Long, ByVal pKey2 As Long) As Long
#End If
SQLiteFunctionNoCaseCollating = StrComp(SQLiteUTF8PtrToStr(pKey1, nKey1), SQLiteUTF8PtrToStr(pKey2, nKey2), vbTextCompare)
End Function

#If VBA7 Then
Public Sub SQLiteCreateFunctions(ByVal hDB As LongPtr)
#Else
Public Sub SQLiteCreateFunctions(ByVal hDB As Long)
#End If
Const STR_OADATE_UTF8 As Currency = 11155052458.0207@
Dim STR_JULIANDAYFROMOADATE_UTF8(0 To 2) As Currency, STR_JULIANDAYTOOADATE_UTF8(0 To 2) As Currency
STR_JULIANDAYFROMOADATE_UTF8(0) = 701785548400967.409@: STR_JULIANDAYFROMOADATE_UTF8(1) = 723318499234561.3945@: STR_JULIANDAYFROMOADATE_UTF8(2) = 664.8929@
STR_JULIANDAYTOOADATE_UTF8(0) = 701785548400967.409@: STR_JULIANDAYTOOADATE_UTF8(1) = 838609435078475.4809@: STR_JULIANDAYTOOADATE_UTF8(2) = 0.0101@
Dim STR_UNIXEPOCHFROMOADATE_UTF8(0 To 2) As Currency, STR_UNIXEPOCHTOOADATE_UTF8(0 To 2) As Currency
STR_UNIXEPOCHFROMOADATE_UTF8(0) = 716506911328393.1765@: STR_UNIXEPOCHFROMOADATE_UTF8(1) = 723318499234561.3928@: STR_UNIXEPOCHFROMOADATE_UTF8(2) = 664.8929@
STR_UNIXEPOCHTOOADATE_UTF8(0) = 716506911328393.1765@: STR_UNIXEPOCHTOOADATE_UTF8(1) = 838609435078475.4792@: STR_UNIXEPOCHTOOADATE_UTF8(2) = 0.0101@
If hDB <> NULL_PTR Then
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_OADATE_UTF8), -1, SQLITE_UTF8 Or SQLITE_DETERMINISTIC, 0, AddressOf SQLiteFunctionOADate, NULL_PTR, NULL_PTR, NULL_PTR
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_JULIANDAYFROMOADATE_UTF8(0)), 1, SQLITE_DETERMINISTIC, 0, AddressOf SQLiteFunctionJulianDayFromOADate, NULL_PTR, NULL_PTR, NULL_PTR
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_JULIANDAYTOOADATE_UTF8(0)), 1, SQLITE_DETERMINISTIC, 0, AddressOf SQLiteFunctionJulianDayToOADate, NULL_PTR, NULL_PTR, NULL_PTR
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_UNIXEPOCHFROMOADATE_UTF8(0)), 1, SQLITE_DETERMINISTIC, 0, AddressOf SQLiteFunctionUnixEpochFromOADate, NULL_PTR, NULL_PTR, NULL_PTR
    stub_sqlite3_create_function_v2 hDB, VarPtr(STR_UNIXEPOCHTOOADATE_UTF8(0)), 1, SQLITE_DETERMINISTIC, 0, AddressOf SQLiteFunctionUnixEpochToOADate, NULL_PTR, NULL_PTR, NULL_PTR
End If
End Sub

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Function SQLiteFunctionOADate CDecl(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#Else
Public Function SQLiteFunctionOADate(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#End If
#Else
Public Function SQLiteFunctionOADate(ByVal pCtx As Long, ByVal cArg As Long, ByVal pArgValue As Long) As Long
#End If
If cArg >= 1 Then
    Dim pValue() As LongPtr
    ReDim pValue(0 To (cArg - 1)) ' As LongPtr
    CopyMemory pValue(0), ByVal pArgValue, PTR_SIZE * cArg
    Dim OADate As Double, Dbl As Double, szString As String, Success As Boolean
    Dim IsOADate As Boolean, IsLocal As Boolean, IsUTC As Boolean
    Select Case stub_sqlite3_value_type(pValue(0))
        Case SQLITE_INTEGER, SQLITE_FLOAT
            Dbl = stub_sqlite3_value_double(pValue(0))
            If cArg >= 2 Then
                Success = True
            ElseIf OADate >= -657434# And OADate < 2958466# Then
                OADate = Dbl
                IsOADate = True
                Success = True
            End If
        Case Else
            szString = SQLiteUTF8PtrToStr(stub_sqlite3_value_text(pValue(0)), stub_sqlite3_value_bytes(pValue(0)))
            If Not szString = vbNullString Then
                If LCase$(szString) = "now" Then
                    OADate = CurrentUTC()
                    IsOADate = True
                    IsUTC = True
                    Success = True
                ElseIf IsDate(szString) Then
                    On Error Resume Next
                    OADate = CDate(szString)
                    If Err.Number = 0 Then
                        IsOADate = True
                        Success = True
                    End If
                    On Error GoTo 0
                End If
            End If
    End Select
    If Success = True Then
        Dim i As Long, DateValue As Double, Temp As Double, DayOfWeek As Integer, Pos As Long, Number As Double
        For i = 1 To (cArg - 1)
            Success = False
            szString = SQLiteUTF8PtrToStr(stub_sqlite3_value_text(pValue(i)), stub_sqlite3_value_bytes(pValue(i)))
            If Not szString = vbNullString Then
                szString = LCase$(szString)
                If IsOADate = False And i = 1 Then
                    Select Case szString
                        Case "unixepoch"
                            If Dbl >= -59010681600# And Dbl < 253402300800# Then
                                DateValue = (Dbl / 86400#) + UNIXEPOCH_OFFSET
                                If DateValue >= 0# Then
                                    OADate = DateValue
                                Else
                                    Temp = Int(DateValue)
                                    OADate = Temp + (Temp - DateValue)
                                End If
                                IsOADate = True
                                Success = True
                            End If
                        Case "julianday"
                            If Dbl >= 1757584.5 And Dbl < 5373484.5 Then
                                If Dbl >= JULIANDAY_OFFSET Then
                                    OADate = Dbl - JULIANDAY_OFFSET
                                Else
                                    DateValue = Dbl - JULIANDAY_OFFSET
                                    Temp = Int(DateValue)
                                    OADate = Temp + (Temp - DateValue)
                                End If
                                IsOADate = True
                                Success = True
                            End If
                        Case "auto"
                            If Dbl >= 0# And Dbl < 5373484.5 Then
                                If Dbl >= 1757584.5 Then
                                    If Dbl >= JULIANDAY_OFFSET Then
                                        OADate = Dbl - JULIANDAY_OFFSET
                                    Else
                                        DateValue = Dbl - JULIANDAY_OFFSET
                                        Temp = Int(DateValue)
                                        OADate = Temp + (Temp - DateValue)
                                    End If
                                    IsOADate = True
                                    Success = True
                                End If
                            Else
                                If Dbl >= -59010681600# And Dbl < 253402300800# Then
                                    DateValue = (Dbl / 86400#) + UNIXEPOCH_OFFSET
                                    If DateValue >= 0# Then
                                        OADate = DateValue
                                    Else
                                        Temp = Int(DateValue)
                                        OADate = Temp + (Temp - DateValue)
                                    End If
                                    IsOADate = True
                                    Success = True
                                End If
                            End If
                        Case Else
                            If Dbl >= -657434# And Dbl < 2958466# Then
                                OADate = Dbl
                                IsOADate = True
                            End If
                            If szString = "oadate" Then Success = True ' No-op
                    End Select
                End If
                If IsOADate = True And Success = False Then
                    Select Case szString
                        Case "ceiling"
                            ' Void
                        Case "floor"
                            ' Void
                        Case "start of month"
                            OADate = DateSerial(VBA.Year(OADate), VBA.Month(OADate), 1)
                            Success = True
                        Case "start of year"
                            OADate = DateSerial(VBA.Year(OADate), 1, 1)
                            Success = True
                        Case "start of day"
                            OADate = Fix(OADate)
                            Success = True
                        Case "weekday 0", "weekday 1", "weekday 2", "weekday 3", "weekday 4", "weekday 5", "weekday 6"
                            DayOfWeek = CInt(Right$(szString, 1))
                            Do Until VBA.Weekday(OADate) = (DayOfWeek + 1)
                                If OADate < #12/31/9999# Then OADate = DateAdd("d", 1, OADate) Else Exit Do
                            Loop
                            Success = True
                        Case "localtime"
                            If IsLocal = False Then OADate = FromUTC(OADate)
                            IsLocal = True
                            IsUTC = False
                            Success = True
                        Case "utc"
                            If IsUTC = False Then OADate = ToUTC(OADate)
                            IsLocal = False
                            IsUTC = True
                            Success = True
                        Case "subsec", "subsecond"
                            ' No-op
                            Success = True
                        Case Else
                            Pos = InStr(szString, " ")
                            If Pos > 0 Then
                                Select Case Mid$(szString, Pos + 1)
                                    Case "days", "day"
                                        On Error Resume Next
                                        Number = Val(Left$(szString, Pos - 1))
                                        If Err.Number = 0 Then
                                            OADate = DateAdd("d", Number, OADate)
                                            Success = True
                                        End If
                                        On Error GoTo 0
                                    Case "hours", "hour"
                                        On Error Resume Next
                                        Number = Val(Left$(szString, Pos - 1))
                                        If Err.Number = 0 Then
                                            OADate = DateAdd("h", Number, OADate)
                                            Success = True
                                        End If
                                        On Error GoTo 0
                                    Case "minutes", "minute"
                                        On Error Resume Next
                                        Number = Val(Left$(szString, Pos - 1))
                                        If Err.Number = 0 Then
                                            OADate = DateAdd("n", Number, OADate)
                                            Success = True
                                        End If
                                        On Error GoTo 0
                                    Case "second", "seconds"
                                        On Error Resume Next
                                        Number = Val(Left$(szString, Pos - 1))
                                        If Err.Number = 0 Then
                                            OADate = DateAdd("s", Number, OADate)
                                            Success = True
                                        End If
                                        On Error GoTo 0
                                    Case "months", "month"
                                        On Error Resume Next
                                        Number = Val(Left$(szString, Pos - 1))
                                        If Err.Number = 0 Then
                                            OADate = DateAdd("m", Number, OADate)
                                            Success = True
                                        End If
                                        On Error GoTo 0
                                    Case "years", "year"
                                        On Error Resume Next
                                        Number = Val(Left$(szString, Pos - 1))
                                        If Err.Number = 0 Then
                                            OADate = DateAdd("yyyy", Number, OADate)
                                            Success = True
                                        End If
                                        On Error GoTo 0
                                End Select
                            End If
                    End Select
                End If
            End If
            If IsOADate = False Or Success = False Then Exit For
        Next i
        If IsOADate = True And Success = True Then
            stub_sqlite3_result_double pCtx, OADate
        Else
            stub_sqlite3_result_null pCtx
        End If
    Else
        stub_sqlite3_result_null pCtx
    End If
Else
    stub_sqlite3_result_double pCtx, CurrentUTC()
End If
End Function

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Function SQLiteFunctionJulianDayFromOADate CDecl(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#Else
Public Function SQLiteFunctionJulianDayFromOADate(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#End If
#Else
Public Function SQLiteFunctionJulianDayFromOADate(ByVal pCtx As Long, ByVal cArg As Long, ByVal pArgValue As Long) As Long
#End If
If cArg = 1 Then
    Dim pValue As LongPtr
    CopyMemory pValue, ByVal pArgValue, PTR_SIZE
    Select Case stub_sqlite3_value_type(pValue)
        Case SQLITE_INTEGER, SQLITE_FLOAT
            Dim OADate As Double
            OADate = stub_sqlite3_value_double(pValue)
            If OADate >= -657434# And OADate < 2958466# Then
                If OADate >= 0# Then
                    stub_sqlite3_result_double pCtx, OADate + JULIANDAY_OFFSET
                Else
                    Dim Temp As Double
                    Temp = Fix(OADate)
                    stub_sqlite3_result_double pCtx, Temp - (OADate - Temp) + JULIANDAY_OFFSET
                End If
            Else
                stub_sqlite3_result_null pCtx
            End If
        Case Else
            stub_sqlite3_result_null pCtx
    End Select
End If
End Function

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Function SQLiteFunctionJulianDayToOADate CDecl(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#Else
Public Function SQLiteFunctionJulianDayToOADate(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#End If
#Else
Public Function SQLiteFunctionJulianDayToOADate(ByVal pCtx As Long, ByVal cArg As Long, ByVal pArgValue As Long) As Long
#End If
If cArg = 1 Then
    Dim pValue As LongPtr
    CopyMemory pValue, ByVal pArgValue, PTR_SIZE
    Select Case stub_sqlite3_value_type(pValue)
        Case SQLITE_INTEGER, SQLITE_FLOAT
            Dim JulianDay As Double
            JulianDay = stub_sqlite3_value_double(pValue)
            If JulianDay >= 1757584.5 And JulianDay < 5373484.5 Then
                If JulianDay >= JULIANDAY_OFFSET Then
                    stub_sqlite3_result_double pCtx, JulianDay - JULIANDAY_OFFSET
                Else
                    Dim DateValue As Double, Temp As Double
                    DateValue = JulianDay - JULIANDAY_OFFSET
                    Temp = Int(DateValue)
                    stub_sqlite3_result_double pCtx, Temp + (Temp - DateValue)
                End If
            Else
                stub_sqlite3_result_null pCtx
            End If
        Case Else
            stub_sqlite3_result_null pCtx
    End Select
End If
End Function

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Function SQLiteFunctionUnixEpochFromOADate CDecl(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#Else
Public Function SQLiteFunctionUnixEpochFromOADate(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#End If
#Else
Public Function SQLiteFunctionUnixEpochFromOADate(ByVal pCtx As Long, ByVal cArg As Long, ByVal pArgValue As Long) As Long
#End If
If cArg = 1 Then
    Dim pValue As LongPtr
    CopyMemory pValue, ByVal pArgValue, PTR_SIZE
    Select Case stub_sqlite3_value_type(pValue)
        Case SQLITE_INTEGER, SQLITE_FLOAT
            Dim OADate As Double
            OADate = stub_sqlite3_value_double(pValue)
            If OADate >= -657434# And OADate < 2958466# Then
                If OADate >= 0# Then
                    stub_sqlite3_result_double pCtx, (OADate - UNIXEPOCH_OFFSET) * 86400#
                Else
                    Dim Temp As Double
                    Temp = Fix(OADate)
                    stub_sqlite3_result_double pCtx, (Temp - (OADate - Temp) - UNIXEPOCH_OFFSET) * 86400#
                End If
            Else
                stub_sqlite3_result_null pCtx
            End If
        Case Else
            stub_sqlite3_result_null pCtx
    End Select
End If
End Function

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Function SQLiteFunctionUnixEpochToOADate CDecl(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#Else
Public Function SQLiteFunctionUnixEpochToOADate(ByVal pCtx As LongPtr, ByVal cArg As Long, ByVal pArgValue As LongPtr) As Long
#End If
#Else
Public Function SQLiteFunctionUnixEpochToOADate(ByVal pCtx As Long, ByVal cArg As Long, ByVal pArgValue As Long) As Long
#End If
If cArg = 1 Then
    Dim pValue As LongPtr
    CopyMemory pValue, ByVal pArgValue, PTR_SIZE
    Select Case stub_sqlite3_value_type(pValue)
        Case SQLITE_INTEGER, SQLITE_FLOAT
            Dim UnixEpoch As Double
            UnixEpoch = stub_sqlite3_value_double(pValue)
            If UnixEpoch >= -59010681600# And UnixEpoch < 253402300800# Then
                Dim DateValue As Double
                DateValue = (UnixEpoch / 86400#) + UNIXEPOCH_OFFSET
                If DateValue >= 0# Then
                    stub_sqlite3_result_double pCtx, DateValue
                Else
                    Dim Temp As Double
                    Temp = Int(DateValue)
                    stub_sqlite3_result_double pCtx, Temp + (Temp - DateValue)
                End If
            Else
                stub_sqlite3_result_null pCtx
            End If
        Case Else
            stub_sqlite3_result_null pCtx
    End Select
End If
End Function

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Function SQLiteProgressHandlerCallback CDecl(ByVal pArg As ISQLiteProgressHandler) As Long
#Else
Public Function SQLiteProgressHandlerCallback(ByVal pArg As ISQLiteProgressHandler) As Long
#End If
#Else
Public Function SQLiteProgressHandlerCallback(ByVal pArg As ISQLiteProgressHandler) As Long
#End If
Dim Cancel As Boolean
pArg.Callback Cancel
If Cancel = False Then SQLiteProgressHandlerCallback = 0 Else SQLiteProgressHandlerCallback = 1
End Function

#If VBA7 Then
Public Function SQLiteBlobToByteArray(ByVal Ptr As LongPtr, ByVal Size As Long) As Variant
#Else
Public Function SQLiteBlobToByteArray(ByVal Ptr As Long, ByVal Size As Long) As Variant
#End If
Dim B() As Byte
If Ptr <> NULL_PTR And Size > 0 Then
    ReDim B(0 To (Size - 1)) As Byte
    CopyMemory B(0), ByVal Ptr, Size
Else
    B() = vbNullString
End If
SQLiteBlobToByteArray = B()
End Function

#If VBA7 Then
Public Function SQLiteUTF8PtrToStr(ByVal Ptr As LongPtr, Optional ByVal Size As Long = -1) As String
#Else
Public Function SQLiteUTF8PtrToStr(ByVal Ptr As Long, Optional ByVal Size As Long = -1) As String
#End If
If Ptr <> NULL_PTR Then
    If Size = -1 Then Size = lstrlenA(Ptr)
    If Size > 0 Then
        Dim Length As Long
        Length = MultiByteToWideChar(CP_UTF8, 0, Ptr, Size, NULL_PTR, 0)
        If Length > 0 Then
            SQLiteUTF8PtrToStr = Space$(Length)
            MultiByteToWideChar CP_UTF8, 0, Ptr, Size, StrPtr(SQLiteUTF8PtrToStr), Length
        End If
    End If
End If
End Function

#If VBA7 Then
Public Function SQLiteUTF16PtrToStr(ByVal Ptr As LongPtr, Optional ByVal Size As Long = -1) As String
#Else
Public Function SQLiteUTF16PtrToStr(ByVal Ptr As Long, Optional ByVal Size As Long = -1) As String
#End If
If Ptr <> NULL_PTR Then
    If Size = -1 Then Size = lstrlen(Ptr)
    If Size > 0 Then
        SQLiteUTF16PtrToStr = Space$(Size)
        CopyMemory ByVal StrPtr(SQLiteUTF16PtrToStr), ByVal Ptr, Size * 2
    End If
End If
End Function

#If VBA7 Then
Public Function SQLiteCArrayTypePtr() As LongPtr
#Else
Public Function SQLiteCArrayTypePtr() As Long
#End If
Static STR_CARRAY_UTF8 As Currency
STR_CARRAY_UTF8 = 13345943888.7267@
SQLiteCArrayTypePtr = VarPtr(STR_CARRAY_UTF8)
End Function

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Sub SQLiteCArrayDestroy CDecl(ByVal lpMem As LongPtr)
#Else
Public Sub SQLiteCArrayDestroy(ByVal lpMem As LongPtr)
#End If
#Else
Public Sub SQLiteCArrayDestroy(ByVal lpMem As Long)
#End If
If lpMem <> NULL_PTR Then HeapFree GetProcessHeap(), 0, lpMem
End Sub

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Sub SQLiteCArrayDestroyText CDecl(ByVal lpMem As LongPtr)
#Else
Public Sub SQLiteCArrayDestroyText(ByVal lpMem As LongPtr)
#End If
#Else
Public Sub SQLiteCArrayDestroyText(ByVal lpMem As Long)
#End If
If lpMem <> NULL_PTR Then
    Dim hHeap As LongPtr
    hHeap = GetProcessHeap()
    Dim nData As LongPtr, i As LongPtr, Ptr As LongPtr
    nData = HeapSize(hHeap, 0, lpMem) \ PTR_SIZE
    For i = 0 To (nData - 1)
        CopyMemory Ptr, ByVal UnsignedAdd(lpMem, i * PTR_SIZE), PTR_SIZE
        If Ptr <> NULL_PTR Then HeapFree hHeap, 0, Ptr
    Next i
    HeapFree hHeap, 0, lpMem
End If
End Sub

#If VBA7 Then
#If VBSQLITE_OBJ Then
Public Sub SQLiteCArrayDestroyBlob CDecl(ByVal lpMem As LongPtr)
#Else
Public Sub SQLiteCArrayDestroyBlob(ByVal lpMem As LongPtr)
#End If
#Else
Public Sub SQLiteCArrayDestroyBlob(ByVal lpMem As Long)
#End If
If lpMem <> NULL_PTR Then
    Dim hHeap As LongPtr
    hHeap = GetProcessHeap()
    Dim nData As LongPtr, i As LongPtr, Ptr As LongPtr
    nData = HeapSize(hHeap, 0, lpMem) \ (2 * PTR_SIZE)
    For i = 0 To (nData - 1)
        CopyMemory Ptr, ByVal UnsignedAdd(lpMem, i * (2 * PTR_SIZE)), PTR_SIZE
        If Ptr <> NULL_PTR Then HeapFree hHeap, 0, Ptr
    Next i
    HeapFree hHeap, 0, lpMem
End If
End Sub
