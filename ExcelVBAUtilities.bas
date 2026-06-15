Attribute VB_Name = "ExcelVBAUtilities"
Sub ToggleZeroRows()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim hideFlag As Boolean

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    ' 現在の状態判定（1行目で判断）
    hideFlag = Not ws.Rows(2).Hidden

    For i = 2 To lastRow   '1行目はヘッダ想定
        If ws.Cells(i, "A").Value = 1 Then
            ws.Rows(i).Hidden = hideFlag
        End If
    Next i

End Sub

Sub ConvertToTime()
    Dim cell As Range
    For Each cell In Selection
        If IsNumeric(cell.Value) Then
            Dim num As Long
            num = CLng(cell.Value)
            Dim hour As Long
            Dim minute As Long
            hour = num \ 100
            minute = num Mod 100
            cell.Value = TimeSerial(hour, minute, 0)
            cell.NumberFormat = "h:mm"
        End If
    Next cell
End Sub

Sub CopyTopCell()

    Dim rng As Range
    Dim cell As Range
    Dim minRow As Long, minCol As Long
    Dim topCell As Range
    Dim r As Range
    Dim baseValue As Variant
    Dim rowOffset As Integer

    ' 現在の選択範囲を取得
    Set rng = Selection

    ' 初期値として、選択範囲の最初のセルを設定
    minRow = rng.Cells(1).Row
    minCol = rng.Cells(1).Column
    Set topCell = rng.Cells(1)

    ' 選択範囲内で、最も上（行番号が小さい）、かつ左端のセルを検索
    For Each cell In rng.Cells
        If cell.Row < minRow Or (cell.Row = minRow And cell.Column < minCol) Then
            minRow = cell.Row
            minCol = cell.Column
            Set topCell = cell
        End If
    Next cell

    ' 最上行のセルの値を取得
    baseValue = topCell.Value

    ' 選択範囲内の各行に対して処理
    For Each r In rng.Rows
        rowOffset = r.Row - minRow ' 最上行との差分を取得
        r.Value = baseValue + rowOffset ' 値を+1ずつ増やして設定
    Next r
End Sub



Sub champHis()

    newBookName = "champHis.xlsx"
    newBookPath = "C:\Users\aaa109286\Desktop\" & newBookName
    Set newbook = Workbooks.Add ' ブックを作成
    newbook.SaveAs newBookPath

    '初期表示フォルダを変更、csvファイルがダウンロードフォルダにあることが想定されるため
    ChDir "C:\Users\aaa109286\Downloads"

    Dim fileName As String
    fileName = Application.GetOpenFilename("CSVファイル, *.csv")

    'https://n91sa05.hatenablog.com/entry/2019/04/06/145716
    With ActiveSheet.QueryTables.Add(Connection:="TEXT;" & fileName, Destination:=Range("$A$1"))
        .Name = "NEW"
        .FieldNames = True     'フィールド名を列名に設定
        .RowNumbers = False
        .FillAdjacentFormulas = False
        .PreserveFormatting = True
        .RefreshOnFileOpen = False
        .RefreshStyle = xlInsertDeleteCells
        .SavePassword = False
        .SaveData = True
        .AdjustColumnWidth = True      '列幅の自動調整
        .RefreshPeriod = 0
        .TextFilePromptOnRefresh = False
        .TextFilePlatform = 65001   '文字コード
        .TextFileStartRow = 1
        .TextFileParseType = xlDelimited   '区切り文字の方式
        .TextFileTextQualifier = xlTextQualifierDoubleQuote
        .TextFileConsecutiveDelimiter = False
        .TextFileTabDelimiter = True       'タブ区切り
        .TextFileSemicolonDelimiter = False    'セミコロン区切り
        .TextFileCommaDelimiter = True     'カンマ区切り
        .TextFileSpaceDelimiter = False    'スペース区切り
        .TextFileColumnDataTypes = Array(2, 1, 2, 1, 1, 1, 1, 1, 1, 2, 2, 1, 1, 1, 1, 1, 2, 2, 1, 1, 1, _
        1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 5, 5, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1 _
        , 1, 1, 1, 1, 1, 1, 1, 1, 5, 5, 5, 5, 1, 1, 1, 1, 1, 1)
        .TextFileTrailingMinusNumbers = True
        .Refresh BackgroundQuery:=False
        .Delete
    End With


'   読み込んだデータをテーブル形式に変更
    endrow = Cells(1, 1).End(xlDown).Row
    ActiveSheet.ListObjects.Add(xlSrcRange, Range("$A$2:$CA$" & endrow), , xlYes).Name = "テーブル1"
    ActiveSheet.ListObjects("テーブル1").TableStyle = "TableStyleLight8"

End Sub



Sub centerAcrossSelection()
    With Selection
        .HorizontalAlignment = xlcenterAcrossSelection
        .VerticalAlignment = xlCenter
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = True
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
End Sub

Sub tree()
    'CSVファイルを読み込む
    'xlesに出力
    'CSVファイルを読み込む


End Sub

Sub SSdata2Graph() 'csvからデータを入力
    Application.ScreenUpdating = False
    Dim Data_File As String
    Dim i As Long
    Dim j As Long
    Dim k As Long '1サンプル毎に何列あるか取得
    Dim m As Long
    Dim End_Row As Long
    Dim newbook As Workbook
    Dim newBookName As String
    Dim newBookPath As String
    Dim maxval(100) As Double
    Dim minval(100) As Double

    'ChDir ThisWorkbook.Path
    With Application.FileDialog(msoFileDialogFolderPicker)
        If .Show = True Then
            pass = .SelectedItems(1)
        End If
    End With

    With CreateObject("WScript.Shell")
        .CurrentDirectory = pass & "\"
    End With


    Data_File = Dir("*.csv") '同じフォルダ内のcsvをすべて順番に開く


    newBookName = "引張圧縮試験データ集計.xlsx"
    newBookPath = pass & "\" & newBookName
    Set newbook = Workbooks.Add ' ブックを作成
    newbook.SaveAs newBookPath


    m = 0 '複数csvファイルがある場合分け
    Workbooks(newBookName).Sheets("Sheet1").Cells(1, 1) = "No."

    Do While Data_File <> ""
        Workbooks(newBookName).Sheets("Sheet1").Cells(1, m + 2) = Replace(Data_File, ".csv", "")  'sheet1に最大値を記入

        Workbooks.Open Data_File
        Workbooks(newBookName).Worksheets.Add after:=Workbooks(newBookName).Worksheets(Workbooks(newBookName).Worksheets.Count)
        Workbooks(newBookName).ActiveSheet.Name = Replace(Data_File, ".csv", "") 'ワークシート名をcsvファイル名に変更

        k = 2
        Do While Workbooks(Data_File).Worksheets(1).Cells(1, k) <> ""  '系列名「x-x」のある行を探して１サンプルの列数を確認
        MsgBox Len(Workbooks(Data_File).Worksheets(1).Cells(1, k))
            k = k + 1
        Loop

        k = k - 1

        i = 0
        Do While Workbooks(Data_File).Worksheets(1).Cells(1, k * i + 1) <> ""
            End_Row = Workbooks(Data_File).Worksheets(1).Cells(4, k * i + 1).End(xlDown).Row

            For j = 1 To End_Row
                Workbooks(newBookName).ActiveSheet.Cells(j, 3 * i + 1) = _
                Workbooks(Data_File).Worksheets(1).Cells(j, k * i + 1)

                Workbooks(newBookName).ActiveSheet.Cells(j, 3 * i + 2) = _
                Workbooks(Data_File).Worksheets(1).Cells(j, k * i + 2)

                Workbooks(newBookName).ActiveSheet.Cells(j, 3 * i + 3) = _
                Workbooks(Data_File).Worksheets(1).Cells(j, k * i + 3)
            Next j

            maxval(i) = Application.WorksheetFunction.Max(Range(Workbooks(newBookName).ActiveSheet.Cells(2, 3 * i + 3), Workbooks(newBookName).ActiveSheet.Cells(End_Row, 3 * i + 3)))
            minval(i) = Application.WorksheetFunction.Min(Range(Workbooks(newBookName).ActiveSheet.Cells(2, 3 * i + 3), Workbooks(newBookName).ActiveSheet.Cells(End_Row, 3 * i + 3)))
            Workbooks(newBookName).Sheets("Sheet1").Cells(i + 2, 1) = i + 1
            Workbooks(newBookName).Sheets("Sheet1").Cells(i + 2, m + 2) = maxval(i)
            i = i + 1
        Loop

        Workbooks(Data_File).Close savechanges:=False
        Data_File = Dir()

        m = m + 1
    Loop



    'Application.ScreenUpdating = True
'End Sub

'Sub Graph()  '書き出したデータからグラフを作成
'   Application.ScreenUpdating = False

    'Dim i As Long
    'Dim j As Long


    For j = 2 To Workbooks(newBookName).Worksheets.Count

        Workbooks(newBookName).Sheets(j).Select

        Sheets(j).ChartObjects.Add(200, 20, 480, 400).Select  ' 位置 (200,20) に 240x200 のサイズのグラフ追加
        Selection.Name = "datagraph"  ' グラフに名前をつける

        ActiveChart.ChartType = xlXYScatterLinesNoMarkers   ' 散布図のデータポイントなし

       i = 1
        Do While Cells(4, 3 * i - 2) <> 0
            ActiveChart.SeriesCollection.NewSeries

'            ActiveChart.FullSeriesCollection(i).Name = Cells(1, 3 * i - 2)
            celladdress = Cells(1, 3 * i - 2).Address
             ActiveChart.FullSeriesCollection(i).Name = "='" & Workbooks(newBookName).Sheets(j).Name & "'!" & celladdress

            ActiveChart.FullSeriesCollection(i).XValues = _
            Range(Cells(4, 3 * i), Cells(4, 3 * i).End(xlDown))

            ActiveChart.FullSeriesCollection(i).Values = _
            Range(Cells(4, 3 * i - 1), Cells(4, 3 * i - 1).End(xlDown))
            i = i + 1
        Loop



        ActiveChart.HasTitle = True
'        ActiveChart.ChartTitle.Characters.Text = "SS曲線"   ' グラフタイトル
        ActiveChart.Axes(xlCategory, xlPrimary).HasTitle = True
        ActiveChart.Axes(xlCategory, xlPrimary).AxisTitle.Characters.Text = "変位 mm"    ' x 軸タイトル
        ActiveChart.Axes(xlValue, xlPrimary).HasTitle = True
        ActiveChart.Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = "荷重 N"       ' y 軸タイトル
        ActiveChart.Axes(xlCategory, xlPrimary).MinimumScale = 0      ' x 軸の最小値

    '    ActiveChart.SeriesCollection(1).Border.Weight = xlMedium   ' sin(x) のグラフの太さ
    '    ActiveChart.SeriesCollection(2).Border.Weight = xlMedium   ' cos(x) のグラフの太さ(グラフ1本なら不要)

        ActiveChart.HasLegend = True  ' 凡例に関する設定
        ActiveChart.Legend.Position = xlTop

        ActiveChart.Deselect

    Next j


    Application.ScreenUpdating = True
End Sub

Sub 指定したフォルダ内のサブフォルダ名全部取得()
    'アクティブシートから処理対象のフォルダパスを取得し
    'そのフォルダ内のサブフォルダ名を全てアクティブシートに取得
    '【変数】
    Dim ws As Worksheet '処理対象シート
    Dim pt As String    '処理対象パス
    Dim t_row As Long   'フォルダ名書出行

    '■変数セット
    Set ws = ActiveSheet '変数ws=アクティブシートをセット
        With Application.FileDialog(msoFileDialogFolderPicker)
        If .Show = True Then
            'MsgBox .SelectedItems(1)
            pt = .SelectedItems(1)
        End If
    End With

    t_row = 2            'フォルダ名を書き出す初めのセルの行番号をセット

    '■指定したフォルダ内のサブフォルダ名をセルに書き出し
    Call フォルダ名一覧取得(pt, ws, t_row)
End Sub

Sub フォルダ名一覧取得(pt As String, ws As Worksheet, t_row As Long)
    Dim fso As Object   'FileSystemObject
    Dim fd As String    'フォルダ名
    Dim s_fd As Object  'サブフォルダ

    fd = Dir(pt & "\", vbDirectory)  '変数fdに1個目のフォルダ名を格納、第二引数vbDirectoryでフォルダのみ


    Cells(1, 1) = pt
    Do While fd <> ""                'fdが空になるまでDo While内の処理を続ける
        If GetAttr(pt & "\" & fd) And vbDirectory Then '標準ファイルを取得しないために必要
            If fd <> "." And fd <> ".." Then 'ナゾの「.」と「..」を取得しないために必要
                ws.Cells(t_row, 1) = fd      'Cells(t_row, 1)にフォルダ名を書き出し
                t_row = t_row + 1            'フォルダ名を書き出すセルの行番号+1（一つ下の行番号）
            End If
        End If
        fd = Dir() '変数fdに次のフォルダ名を格納（対象データが無い場合は空欄になる）
    Loop

    Set fso = CreateObject("Scripting.FileSystemObject")   'FileSystemObjectのインスタンス化

'   For Each s_fd In FSO.GetFolder(pt).SubFolders          '変数s_fdに対象フォルダ内のサブフォルダを順に取得
'       Call フォルダ名一覧取得(s_fd.Path, ws, t_row)       '再帰処理
'   Next s_fd

    Set fso = Nothing 'FSOを空っぽにする

End Sub


Sub フォルダ作成()
    Dim i As Long


    Set ws = ActiveSheet '変数ws=アクティブシートをセット
        With Application.FileDialog(msoFileDialogFolderPicker)
        If .Show = True Then
            'MsgBox .SelectedItems(1)
            pt = .SelectedItems(1)
        End If
    End With

    For i = 2 To Cells(Rows.Count, 1).End(xlUp).Row
        MkDir pt & "\" & Cells(i, 1)
    Next i
End Sub


Sub entireRowSelect()
    temp = ActiveCell.Address
    ActiveCell.EntireRow.Select
    Range(temp).Activate

End Sub

Sub getFileName2()
    Application.ScreenUpdating = False
    Dim pass As String
    Dim nameFile As String
    Dim i As Integer
    Dim extension As String
    Dim temp As String
    Dim subFolder As Object
    Dim folder As Object
    Dim fso As Object
    Dim file As Object


    With Application.FileDialog(msoFileDialogFolderPicker)
        If .Show = True Then
      '      'MsgBox .SelectedItems(1)
            pass = .SelectedItems(1)
        End If
    End With


    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(pass)

    Cells(2, 1) = "現ファイル名"
    Cells(2, 2) = "変更ファイル名"
    Cells(2, 3) = "拡張子"
    Cells(2, 4) = "サブフォルダ名"

    i = 3

    ' Function to list files in a folder and its subfolders
    Call ListFiles(folder, i, "")

    Cells(1, 1) = pass
    Range("B:B").ColumnWidth = Range("A:A").ColumnWidth
    Application.ScreenUpdating = True
End Sub

Sub ListFiles(ByVal folder As Object, ByRef i As Integer, ByVal subFolderPath As String)
    Dim file As Object
    Dim subFolder As Object
    Dim extension As String
    Dim temp As String

    For Each file In folder.Files
        extension = Right(file.Name, Len(file.Name) - InStrRev(file.Name, ".") + 1)
        temp = Left(file.Name, InStrRev(file.Name, ".") - 1)
        Cells(i, 1) = temp
        Cells(i, 3) = extension
        Cells(i, 4) = subFolderPath
        i = i + 1
    Next file

    For Each subFolder In folder.SubFolders
        Call ListFiles(subFolder, i, subFolderPath & "\" & subFolder.Name)
    Next subFolder
End Sub


Sub getFileName()
Application.ScreenUpdating = False
    Dim pass As String
    Dim nameFile As String
    Dim i As Integer
    Dim extension As String
    Dim temp As String



    With Application.FileDialog(msoFileDialogFolderPicker)
        If .Show = True Then
      '      'MsgBox .SelectedItems(1)
            pass = .SelectedItems(1)
        End If
    End With



    With CreateObject("WScript.Shell")
        .CurrentDirectory = pass & "\"
    End With

    Cells(2, 1) = "現ファイル名"
    Cells(2, 2) = "変更ファイル名"
    Cells(2, 3) = "拡張子"



    nameFile = Dir("*")
    i = 3

    Do While nameFile <> ""
        extension = Right(nameFile, Len(nameFile) - InStrRev(nameFile, ".") + 1)
        temp = Left(nameFile, InStrRev(nameFile, ".") - 1)
        Cells(i, 1) = temp
        Cells(i, 3) = extension '３行目から下にファイル名を記載
        nameFile = Dir()
        i = i + 1
    Loop

    'Columns("A:A").AutoFit
    Range("B:B").ColumnWidth = Range("A:A").ColumnWidth
    Cells(1, 1) = pass

    'MsgBox ("必要なものだけB列に変更するファイル名を記載　※拡張子不要")
Application.ScreenUpdating = True

End Sub
Sub rename()
'getFileNameの実行後、変更するファイル名を2列名に記入してから実行
    Dim i As Integer
    i = 3
    Dim extension As String


    Do While Cells(i, 1) <> 0
        If Cells(i, 2) <> "" Then
            extension = Cells(i, 3)
            Name Cells(1, 1) & "\" & Cells(i, 1) & Cells(i, 3) As Cells(1, 1) & "\" & Cells(i, 2) & extension
        End If
        i = i + 1
    Loop

    MsgBox ("作業完了")

End Sub

Sub rename2()
    ' getFileNameの実行後、変更するファイル名を2列目に記入してから実行
    Dim i As Integer
    Dim extension As String
    Dim folderPath As String
    Dim subFolderPath As String

    folderPath = Cells(1, 1)
    i = 3

    Do While Cells(i, 1) <> ""
        If Cells(i, 2) <> "" Then
            extension = Cells(i, 3)
            subFolderPath = Cells(i, 4)
            Name folderPath & subFolderPath & "\" & Cells(i, 1) & extension As folderPath & subFolderPath & "\" & Cells(i, 2) & extension
        End If
        i = i + 1
    Loop

    MsgBox ("作業完了")
End Sub
Sub renameAndCopy()
    ' getFileNameの実行後、変更するファイル名を2列目に記入してから実行
    Dim i As Integer
    Dim extension As String
    Dim folderPath As String
    Dim subFolderPath As String
    Dim newFolderPath As String
    Dim fso As Object

    folderPath = Cells(1, 1)
    newFolderPath = folderPath & "\work"

    ' Create FileSystemObject
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Create new folder if it doesn't exist
    If Not fso.FolderExists(newFolderPath) Then
        fso.CreateFolder (newFolderPath)
    End If

    i = 3

    On Error GoTo ErrorHandler

    Do While Cells(i, 1) <> ""
        If Cells(i, 2) <> "" Then
            extension = Cells(i, 3)
            subFolderPath = Cells(i, 4)
            ' Rename the file
            If fso.FileExists(folderPath & subFolderPath & "\" & Cells(i, 1) & extension) Then
                Name folderPath & subFolderPath & "\" & Cells(i, 1) & extension As folderPath & subFolderPath & "\" & Cells(i, 2) & extension
                ' Copy the renamed file to the new folder
                fso.CopyFile folderPath & subFolderPath & "\" & Cells(i, 2) & extension, newFolderPath & "\" & Cells(i, 2) & extension
            Else

            End If
        End If
        i = i + 1
    Loop

    MsgBox ("作業完了")
    Exit Sub

ErrorHandler:
    MsgBox "エラーが発生しました: " & Err.Description
    Application.ScreenUpdating = True
End Sub




Sub autoSum_RSS()
    r = ActiveCell.Row
    c = ActiveCell.Column

    Dim i As Integer
    i = 0


    If Cells(r - 1, c) <> "" Then
        ActiveCell.Formula = "=sum(" & Replace(Cells(Cells(r, c).End(xlUp).Row, c).Address, "$", "") & ":" & Replace(Cells(r - 1, c).Address, "$", "") & ")"
        Cells(r, c + 1).Formula = "=sqrt(sum(" & Replace(Cells(Cells(r, c).End(xlUp).Row, c + 1).Address, "$", "") & ":" & Replace(Cells(r - 1, c + 1).Address, "$", "") & "))"

        counter = r - Cells(r, c).End(xlUp).Row - 1
        For i = 0 To counter
            Cells(Cells(r, c).End(xlUp).Row + i, c + 1) = "=" & Replace(Cells(Cells(r, c).End(xlUp).Row + i, c).Address, "$", "") & "^2"
        Next

        Range(Cells(r - 1, c), Cells(Cells(r, c).End(xlUp).Row, c)).Select

    Else
        ActiveCell.Formula = "=sum(" & Replace(Cells(Cells(Cells(r, c).End(xlUp).Row, c).End(xlUp).Row, c).Address, "$", "") & ":" & Replace(Cells(r - 1, c).Address, "$", "") & ")"
        Cells(r, c + 1).Formula = "=sqrt(sum(" & Replace(Cells(Cells(Cells(r, c).End(xlUp).Row, c).End(xlUp).Row, c + 1).Address, "$", "") & ":" & Replace(Cells(r - 1, c + 1).Address, "$", "") & "))"

        counter = r - Cells(Cells(r, c).End(xlUp).Row, c).End(xlUp).Row - 1
        For i = 0 To counter
            Cells(Cells(Cells(r, c).End(xlUp).Row, c).End(xlUp).Row + i, c + 1) = "=" & Replace(Cells(Cells(Cells(r, c).End(xlUp).Row, c).End(xlUp).Row + i, c).Address, "$", "") & "^2"
        Next

        Range(Cells(r - 1, c), Cells(Cells(Cells(r, c).End(xlUp).Row, c).End(xlUp).Row, c)).Select

    End If

End Sub

Sub autoProduct()
   r = ActiveCell.Row
   c = ActiveCell.Column


    ActiveCell.Formula = "=product(" & Replace(Cells(Cells(Cells(r, c).End(xlUp).Row, c).End(xlUp).Row, c).Address, "$", "") & ":" & Replace(Cells(r - 1, c).Address, "$", "") & ")" '
End Sub


'右の列行全体をアクティブセルにする
Sub col_select_right()
    Cells(ActiveCell.Row, ActiveCell.Column + 1).Activate
    temp = ActiveCell.Address
    ActiveCell.EntireColumn.Select
    Range(temp).Activate
End Sub
'左の列行全体をアクティブセルにする
Sub col_select_left()
    If ActiveCell.Column <> 1 Then
        Cells(ActiveCell.Row, ActiveCell.Column - 1).Activate
        temp = ActiveCell.Address
        ActiveCell.EntireColumn.Select
        Range(temp).Activate
    End If
End Sub
'下の行全体をアクティブセルにする
Sub row_select_down()
    If ActiveCell.Row <> 1048576 Then
    Cells(ActiveCell.Row + 1, ActiveCell.Column).Activate
    temp = ActiveCell.Address
    ActiveCell.EntireRow.Select
    Range(temp).Activate
    End If

End Sub
'上の行全体をアクティブセルにする
Sub row_select_up()
    If ActiveCell.Row <> 1 Then
    Cells(ActiveCell.Row - 1, ActiveCell.Column).Activate
    temp = ActiveCell.Address
    ActiveCell.EntireRow.Select
    Range(temp).Activate
    End If

End Sub
'アドレスコピー
Sub copy_Address()
Dim buf As String, buf2 As String, CB As New DataObject
    buf = ActiveCell.Address
    With CB
        .SetText buf        ''変数のデータをDataObjectに格納する
        .PutInClipboard
    End With
End Sub
'カウントアップ
Sub nextWeek()
    If TypeName(ActiveCell.Value) = "Date" Or TypeName(ActiveCell.Value) = "Double" Then
        'MsgBox TypeName(ActiveCell.Value)

        x = ActiveCell.Value
        ActiveCell.Value = x + 7

        'ActiveCell.Columns.AutoFit
    Else
    End If
End Sub
Sub lastWeek()
    If TypeName(ActiveCell.Value) = "Date" Or TypeName(ActiveCell.Value) = "Double" Then
        'MsgBox TypeName(ActiveCell.Value)

        x = ActiveCell.Value
        ActiveCell.Value = x - 7

        'ActiveCell.Columns.AutoFit
    Else
    End If
End Sub


'カウントアップ
Sub CountUp()
    If TypeName(ActiveCell.Value) = "Date" Or TypeName(ActiveCell.Value) = "Double" Then
        'MsgBox TypeName(ActiveCell.Value)

        x = ActiveCell.Value
        ActiveCell.Value = x + 1

        'ActiveCell.Columns.AutoFit
    Else
    End If
End Sub
'カウントダウン
Sub CountDown()
    If TypeName(ActiveCell.Value) = "Date" Or TypeName(ActiveCell.Value) = "Double" Then
        x = ActiveCell.Value
        ActiveCell.Value = x - 1

       'ActiveCell.Columns.AutoFit

    Else
    End If
End Sub
'フォントサイズアップ
Sub fontSizeUp()
    x = ActiveCell.Font.Size
    ActiveCell.Font.Size = x + 1
End Sub
'フォントサイズダウン
Sub fontSizeDown()
    x = ActiveCell.Font.Size
    ActiveCell.Font.Size = x - 1
End Sub

Sub copy_bitmap()
    Selection.CopyPicture Appearance:=xlScreen, Format:=xlBitmap
End Sub
'インデックスシートを追加
Sub makeIndex()

    'シート「index」があったら、削除
    On Error Resume Next
    Application.DisplayAlerts = False

    Worksheets("index").Delete
    Application.DisplayAlerts = True

    'シートを一番左に追加し、名前を「index」に変更
    Worksheets.Add Before:=Worksheets(1)
    ActiveSheet.Name = "index"


    '左から2番目のシートから目次を作成
    Dim i
    For i = 2 To Worksheets.Count

            Worksheets("index").Range("a1").Value = "index"

            Worksheets("index").Hyperlinks.Add Anchor:=Range("a" & i), _
            Address:="", _
            SubAddress:=Worksheets(i).Name & "!A1", _
            TextToDisplay:=Worksheets(i).Name

            'Worksheets(i).Hyperlinks.Add Anchor:=Worksheets(i).Range("s1"), Address:="", SubAddress:= _
        '"index!A1", TextToDisplay:="indexに戻る"

    Next

    Worksheets("index").Select

End Sub
'行全体を削除
Sub EntireRow_Delete()
    Selection.EntireRow.Delete
End Sub
'列全体を削除
Sub Entirecol_Delete()
    Selection.EntireColumn.Delete
End Sub
'ズームイン
Sub zoom_in()
    Dim z
    z = ActiveWindow.Zoom
    z = z + 5
    ActiveWindow.Zoom = z
End Sub
'ズームアウト
Sub zoom_out()
    Dim z
    z = ActiveWindow.Zoom
    z = z - 5
    ActiveWindow.Zoom = z
End Sub
'ズーム100％
Sub ZoomCurrent100()
    Application.CommandBars.ExecuteMso "ZoomCurrent100"
End Sub
'選択領域をズーム
Sub ZoomToSelection()
    Application.CommandBars.ExecuteMso "ZoomToSelection"
End Sub

Sub comment_image2()

  Dim arBuf As Variant
  Dim CB As Variant
  Dim sh As Worksheet
  Dim pic As Object
  Dim objCht As Object
  Dim Fname As String
  Dim formatDate As String
  Dim pic2
  Dim PicType
  Dim IMG As Object
  Dim str As String

Set sh = Worksheets.Add '空のシート
arBuf = Application.ClipboardFormats
If Not IsArray(arBuf) Then MsgBox "クリップボードに何もありません。": Exit Sub

For Each CB In arBuf
    If CB = xlClipboardFormatBitmap Then    'クリップボードのデータがビットマップか？
        ActiveSheet.Paste
        Exit For
    End If
Next


Set pic = ActiveSheet.Pictures(1)
If pic Is Nothing Then Exit Sub

Set objCht = ActiveSheet.ChartObjects.Add(pic.Left, pic.Top, pic.Width, pic.Height).Chart
objCht.Parent.Select
objCht.Paste

'   今日の日付、現在時刻で保存

  formatDate = Format$(Now(), "yymmdd_hhmmss")
  Fname = Application.GetSaveAsFilename("\\000lib01.canon.net\aaa109286\screenshot\" + formatDate, "画像ファイル(*.jpg), *.jpg", , "画像の保存")


'Fname = Application.GetSaveAsFilename("C:\Users\atsushi\Desktop\temp.jpg", "画像ファイル(*.jpg), *.jpg", , "画像の保存")
If VarType(Fname) = vbBoolean Then Exit Sub

pic.Copy
objCht.Paste
objCht.Export Fname, "jpg"
pic.Delete

'sh.ChartObjects(1).Delete
Application.DisplayAlerts = False
ActiveSheet.Delete  'シート削除
Application.DisplayAlerts = True

ActiveCell.ClearComments

'PicType = "画像ファイル,*.jpg;*.bmp;*.png;*.gif," & _
            "jpgファイル,*.jpg,bmpファイル,*.bmp,pngファイル," & _
            "*.png,gifファイル,*.gif"
'pic2 = Application.GetOpenFilename(PicType, , "挿入する画像を選択", , False)


Set IMG = LoadPicture(Fname)

With ActiveCell.AddComment
    .Shape.Fill.UserPicture Fname
    .Shape.Height = Application.CentimetersToPoints(IMG.Height) / 1000
    .Shape.Width = Application.CentimetersToPoints(IMG.Width) / 1000

    str = cellSelected()

    .Shape.Top = Range(str).Top
    .Shape.Left = Range(str).Left
    .Visible = True
End With

End Sub
Function cellSelected() As String

On Error GoTo ErrHandl
  Dim rng As Range
  Set rng = Application.InputBox(Prompt:="セルを選択してください。", Type:=8)
  cellSelected = rng.Address(False, False)
  'MsgBox rng.Address(False, False)
Exit Function
ErrHandl:
  Err.Clear
End Function
'シート追加
Sub sheetadd()
    Sheets.Add after:=ActiveSheet
End Sub
Sub comment_image1()
    Dim IMG As Object
    Dim TTL, PicType


    If TypeName(ActiveCell.Comment) = "Comment" Then Exit Sub
'ActiveCell.ClearComments

PicType = "画像ファイル,*.jpg;*.bmp;*.png;*.gif," & _
            "jpgファイル,*.jpg,bmpファイル,*.bmp,pngファイル," & _
            "*.png,gifファイル,*.gif"
Fname = Application.GetOpenFilename(PicType, , _
                                "挿入する画像を選択", , False)


Set IMG = LoadPicture
With ActiveCell.AddComment(Fname)
    .Shape.TextFrame.Characters.Font.Size = 2
    .Shape.Fill.UserPicture Fname
    .Shape.Height = Application.CentimetersToPoints(IMG.Height) / 1000
   .Shape.Width = Application.CentimetersToPoints(IMG.Width) / 1000
    .Visible = True
End With

End Sub

'小数点以下桁数を増やす
Sub decimals_increase()
    Application.CommandBars.ExecuteMso "DecimalsIncrease"
End Sub
'小数点以下桁数を減らす
Sub decimals_decrease()
    Application.CommandBars.ExecuteMso "DecimalsDecrease"
End Sub

Sub PctureCrop()
    On Error Resume Next
    Application.CommandBars.ExecuteMso "PictureCrop"
End Sub
'テキストボックス追加
Sub textbox()
   Application.CommandBars.ExecuteMso "TextBoxInsertHorizontal"
    Selection.ShapeRange.TextFrame2.AutoSize = msoAutoSizeShapeToFitText
End Sub
'グループ化
Sub group()
    On Error Resume Next
    Selection.ShapeRange.group.Select
End Sub
'グループ化解除
Sub ungroup()
    On Error Resume Next
    Selection.ShapeRange.ungroup.Select
End Sub

Sub paste_value()
    On Error Resume Next
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
End Sub

'オブジェクト選択モード
Sub range_select()
    On Error Resume Next
   With Application.CommandBars.FindControl(ID:=182)
        If .State = msoButtonUp Then .Execute
    End With
        Application.CommandBars.ExecuteMso "SelectionPane"
End Sub
Sub ShrinkToFit()
    Selection.ShrinkToFit = True
End Sub
Sub ShrinkNotToFit()
    Selection.ShrinkToFit = False
End Sub
'中央揃え
Sub AlignmentCenter()
With Selection
        .HorizontalAlignment = xlCenter
    End With
End Sub
'左揃え
Sub AlignmentLeft()
With Selection
        .HorizontalAlignment = xlLeft
    End With
End Sub
'右揃え
Sub AlignmentRight()
With Selection
        .HorizontalAlignment = xlRight
    End With
End Sub
'フォーマット貼付け
Sub paste_format()
    Selection.PasteSpecial Paste:=xlPasteFormats, Operation:=xlNone, _
        SkipBlanks:=False, Transpose:=False
End Sub
'コメント表示
Sub comment_visible()
    Dim i As Long

    For i = 1 To Selection.Count
        If TypeName(Selection(i).Comment) = "Comment" Then
            Selection(i).Comment.Visible = True
        Else

        End If

    Next i
End Sub
'コメント非表示
Sub comment_invisible()
    Dim i As Long

    For i = 1 To Selection.Count
        If TypeName(Selection(i).Comment) = "Comment" Then
            Selection(i).Comment.Visible = False
        Else

        End If

    Next i
End Sub
'コメント削除
Sub comment_delete()
    On Error Resume Next

    ActiveCell.ClearComments
End Sub
Sub scale10()
    Selection.ShapeRange.ScaleHeight 1, msoTrue, msoScaleFromTopLeft
End Sub
Sub scale05()
    Selection.ShapeRange.ScaleHeight 0.5, msoFalse, msoScaleFromTopLeft
End Sub
Sub scale20()
    Selection.ShapeRange.ScaleHeight 2, msoFalse, msoScaleFromTopLeft
End Sub

'-----------------------------------------------------------------------------------------------

Sub ColumnWidthAdd()
    Dim inc As Long
    inc = 2
    ActiveCell.ColumnWidth = ActiveCell.ColumnWidth + inc


    ActiveCell.AddComment
    ActiveCell.Comment.Visible = True
    ActiveCell.Comment.Text Text:="2"
    ActiveCell.ClearComments

End Sub
Sub ColumnWidthSub()
    Dim inc As Long
    inc = 2
    If ActiveCell.ColumnWidth > inc Then
        ActiveCell.ColumnWidth = ActiveCell.ColumnWidth - inc
    Else
        ActiveCell.ColumnWidth = 0
    End If
End Sub
Sub Rowheightadd()
    Dim inc As Long
    inc = 5
    ActiveCell.RowHeight = ActiveCell.RowHeight + inc
End Sub
Sub Rowheightsub()
    Dim inc As Long
    inc = 5
    If ActiveCell.RowHeight > inc Then
        ActiveCell.RowHeight = ActiveCell.RowHeight - inc
    Else
        ActiveCell.RowHeight = 0
    End If
End Sub


Sub AlignLeft()
   Selection.ShapeRange.Align msoAlignLefts, msoFalse
End Sub
Sub AlignCenter()
    Selection.ShapeRange.Align msoAlignCenters, msoFalse
End Sub
Sub AlignRight()
    Selection.ShapeRange.Align msoAlignRights, msoFalse
End Sub
Sub AlignTop()
    Selection.ShapeRange.Align msoAlignTops, msoFalse
End Sub

Sub AlignBottom()
    Selection.ShapeRange.Align msoAlignBottoms, msoFalse
End Sub
'最前面に移動
Sub SendToTop()
    Selection.ShapeRange.ZOrder msoSendToTop
End Sub
'最背面に移動
Sub SendToBack()
    Selection.ShapeRange.ZOrder msoSendToBack
End Sub
'背面に移動
Sub SendBackward()
    Selection.ShapeRange.ZOrder msoSendBackward
End Sub
'前面に移動
Sub SendForward()
    Selection.ShapeRange.ZOrder msoBringForward
End Sub
'黒文字
Sub font_black()
    Selection.Font.ThemeColor = xlThemeColorLight1
        With Selection.Interior
        .Pattern = xlNone
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
End Sub

'赤文字
Sub font_red()
   With Selection.Font
        .Color = -16776961
        .TintAndShade = 0
    End With
End Sub
'background yellow
Sub yellowout()
If Selection.Interior.ColorIndex = -4142 Then
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 65535
        .TintAndShade = 0
    End With
Else
        With Selection.Interior
            .Pattern = xlNone
            .TintAndShade = 0
        End With
End If

End Sub
'background gray
Sub GrayOut()
    If Selection.Interior.ColorIndex = -4142 Then

        With Selection.Interior
            .Pattern = xlSolid
            .PatternColorIndex = xlAutomatic
            .Color = 8421504
            .TintAndShade = 0
            .PatternTintAndShade = 0
        End With
    Else
        With Selection.Interior
            .Pattern = xlNone
            .TintAndShade = 0
            .PatternTintAndShade = 0
        End With
    End If

End Sub
'ブルー背景
Sub BlueOut()
    If Selection.Interior.ColorIndex = -4142 Then

        With Selection.Interior
            .Pattern = xlSolid
            .PatternColorIndex = xlAutomatic
            .ThemeColor = xlThemeColorAccent1
            .TintAndShade = 0.799981688894314
            .PatternTintAndShade = 0
        End With

    Else
        With Selection.Interior
            .Pattern = xlNone
            .TintAndShade = 0
            .PatternTintAndShade = 0
        End With
    End If

End Sub
'オレンジ背景
Sub OrangeOut()
If Selection.Interior.ColorIndex = -4142 Then


        With Selection.Interior
            .Pattern = xlSolid
            .PatternColorIndex = xlAutomatic
            .ThemeColor = xlThemeColorAccent2
            .TintAndShade = 0.799981688894314
            .PatternTintAndShade = 0
        End With
    Else
        With Selection.Interior
            .Pattern = xlNone
            .TintAndShade = 0
            .PatternTintAndShade = 0
        End With
    End If

End Sub
'背景文字色初期設定に
Sub NonOut()
    With Selection.Interior
        .Pattern = xlNone
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
End Sub
'単位追加
Sub unit()
    Dim unit As String
    unit = InputBox("単位を入力")
    Selection.NumberFormatLocal = "0.0 " & Chr(34) & unit & Chr(34)
End Sub
'単位追加→不要
Sub unit_mm()
    Selection.NumberFormatLocal = "0.0"" mm"""
End Sub
'単位追加→不要
Sub unit_mm_pm()
    unit = Selection.NumberFormatLocal
    unit_kai = " ±" + unit
    Selection.NumberFormatLocal = unit_kai
End Sub
Sub shrink() 'Pictureを選択して実行
    Dim ret
    Dim z

    On Error GoTo errExit
    If TypeName(Selection) = "Picture" Then
        ret = fGetPicScale(Selection)
        If IsArray(ret) Then
'           MsgBox "x:= " & ret(0) & vbLf & "y:= " & ret(1)
        End If
    End If
    z = ret(0) - 0.1
    Selection.ShapeRange.ScaleHeight z, msoTrue, msoScaleFromTopLeft
errExit:
End Sub
Sub enlarge() 'Pictureを選択して実行
    Dim ret
    Dim z
    On Error GoTo errExit

    If TypeName(Selection) = "Picture" Then
        ret = fGetPicScale(Selection)
        If IsArray(ret) Then
'           MsgBox "x:= " & ret(0) & vbLf & "y:= " & ret(1)
        End If
    End If
    z = ret(0) + 0.1
    Selection.ShapeRange.ScaleHeight z, msoTrue, msoScaleFromTopLeft

errExit:
End Sub

Function fGetPicScale(ByRef pic As Picture)
    Dim xy(0 To 1)   As Single
    Dim crop(0 To 3) As Single
    Dim W As Single
    Dim H As Single
    Dim LC As Long

    On Error GoTo errExit
    With pic.ShapeRange
        With .PictureFormat
            crop(0) = .CropTop
            crop(1) = .CropLeft
            crop(2) = .CropRight
            crop(3) = .CropBottom
            .CropTop = 0#
            .CropLeft = 0#
            .CropRight = 0#
            .CropBottom = 0#
        End With
        W = .Width
        H = .Height
        LC = .LockAspectRatio
        .LockAspectRatio = msoFalse
        .ScaleWidth 1, msoTrue
        .ScaleHeight 1, msoTrue
        xy(0) = W / .Width
        xy(1) = H / .Height
        .Width = W
        .Height = H
        .LockAspectRatio = LC
        With .PictureFormat
            .CropTop = crop(0)
            .CropLeft = crop(1)
            .CropRight = crop(2)
            .CropBottom = crop(3)
        End With
    End With
    fGetPicScale = xy
errExit:
End Function
