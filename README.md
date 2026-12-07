Option Compare Database
Option Explicit

Public Sub ExportByDepartment()

    '===== 設定項目 =====
    Const TABLE_NAME As String = "図書一覧"
    Const GROUP_FIELD As String = "保管課室"
    Const QUERY_NAME As String = "qry_Temp_ExportDepartment"
    '====================

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim fld As DAO.Field
    Dim qdf As DAO.QueryDef

    Dim saveFolder As String
    Dim selectFields As String
    Dim department As String
    Dim fileName As String
    Dim filePath As String
    Dim sql As String
    Dim condition As String

    Dim exportCount As Long
    Dim queryCreated As Boolean
    Dim errorMessage As String

    On Error GoTo ErrHandler

    '保存先フォルダを選択
    With Application.FileDialog(4)
        .Title = "Excelの保存先を選択してください"

        If .Show <> -1 Then Exit Sub

        saveFolder = .SelectedItems(1)
    End With

    If Right(saveFolder, 1) <> "\" Then
        saveFolder = saveFolder & "\"
    End If

    Set db = CurrentDb

    '出力対象列を取得
    For Each fld In db.TableDefs(TABLE_NAME).Fields

        Select Case fld.Name

            Case "色タグ", "コンプライアンス資産ID"
                '出力対象外

            Case Else

                If selectFields <> "" Then
                    selectFields = selectFields & ", "
                End If

                selectFields = selectFields & _
                               "[" & fld.Name & "]"

        End Select

    Next fld

    '保管課室の一覧を重複なしで取得
    sql = "SELECT DISTINCT " & _
          "Nz([" & GROUP_FIELD & "], '') AS 課室名 " & _
          "FROM [" & TABLE_NAME & "];"

    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)

    'エクスポート用の一時クエリを作成
    Set qdf = db.CreateQueryDef(QUERY_NAME, _
        "SELECT " & selectFields & _
        " FROM [" & TABLE_NAME & "] WHERE 1=0;")

    queryCreated = True

    '保管課室ごとにエクスポート
    Do Until rs.EOF

        department = CStr(rs!課室名)

        If department = "" Then

            fileName = "保管課室未設定"

            condition = "([" & GROUP_FIELD & _
                        "] IS NULL OR [" & _
                        GROUP_FIELD & "] = '')"

        Else

            fileName = department

            condition = "[" & GROUP_FIELD & "] = '" & _
                        Replace(department, "'", "''") & "'"

        End If

        'ファイル名に使用できない文字を置換
        fileName = CleanFileName(fileName)

        '同名ファイルが存在する場合は連番を付与
        filePath = GetUniqueExcelPath(saveFolder, fileName)

        '抽出クエリを更新
        sql = "SELECT " & selectFields & _
              " FROM [" & TABLE_NAME & "]" & _
              " WHERE " & condition & ";"

        qdf.SQL = sql

        'Excelにエクスポート
        DoCmd.TransferSpreadsheet _
            acExport, _
            acSpreadsheetTypeExcel12Xml, _
            QUERY_NAME, _
            filePath, _
            True

        exportCount = exportCount + 1

        '進捗をイミディエイトウィンドウに表示
        Debug.Print exportCount & "件目：" & filePath

        rs.MoveNext

    Loop

    GoTo CleanUp

ErrHandler:

    errorMessage = Err.Number & " : " & Err.Description

CleanUp:

    On Error Resume Next

    If Not rs Is Nothing Then rs.Close

    Set rs = Nothing
    Set qdf = Nothing

    '一時クエリを削除
    If queryCreated Then
        db.QueryDefs.Delete QUERY_NAME
    End If

    Set db = Nothing

    If errorMessage = "" Then

        MsgBox exportCount & _
               "個のExcelファイルを出力しました。", _
               vbInformation

    Else

        MsgBox "エラーが発生しました。" & vbCrLf & _
               errorMessage & vbCrLf & _
               "出力済みファイル数：" & exportCount, _
               vbExclamation

    End If

End Sub


'ファイル名に使用できない文字を置換
Private Function CleanFileName( _
    ByVal s As String) As String

    Dim chars As Variant
    Dim c As Variant

    chars = Array("\", "/", ":", "*", "?", _
                  """", "<", ">", "|")

    For Each c In chars
        s = Replace(s, c, "_")
    Next c

    s = Trim(s)

    Do While Right(s, 1) = "."
        s = Left(s, Len(s) - 1)
    Loop

    If s = "" Then s = "保管課室未設定"

    CleanFileName = s

End Function


'既存ファイルを上書きしないための処理
Private Function GetUniqueExcelPath( _
    ByVal folder As String, _
    ByVal name As String) As String

    Dim path As String
    Dim n As Long
    Dim fso As Object

    Set fso = CreateObject("Scripting.FileSystemObject")

    path = folder & name & ".xlsx"

    n = 1

    Do While fso.FileExists(path)

        path = folder & name & "_" & n & ".xlsx"

        n = n + 1

    Loop

    GetUniqueExcelPath = path

End Function
