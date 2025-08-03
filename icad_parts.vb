Imports System
Imports System.Runtime.InteropServices
Imports System.IO
Imports System.Diagnostics
Imports System.Linq
Imports System.Tuple
Imports System.Windows.Forms
Imports System.Collections.Generic
Imports System.Drawing

' 設定管理クラス
Public Class ApplicationSettings
    ' 定数定義
    Public Const TOOL_PATH As String = "C:\ICADSX\bin\buhin_table_b.exe"
    Public Const SETPDB_PATH As String = "C:\ICADSX\USER\ETC\applink\setpdb.ini"
    Public Const SETTINGS_PATH As String = "C:\ICADSX\USER\ETC\SetPartSummary.ini"
    Public Const WORK_PATH As String = "C:\TEMP"
    
    ' 設定プロパティ
    Public Property Columns As String = ""
    Public Property Headers As String = ""
    Public Property SumColumns As String = ""
    Public Property SumHeaders As String = ""
    Public Property SumObject As String = ""
    Public Property SumTarget As String = ""
    
    ' ファイルパス生成メソッド
    Public Shared Function GetListPath() As String
        Return WORK_PATH & "\model_list.txt"
    End Function
    
    Public Shared Function GetOutputPath() As String
        Return WORK_PATH & "\result.csv"
    End Function
    
    Public Shared Function GetFolderListPath(folderName As String) As String
        Return WORK_PATH & "\model_list_" & folderName & ".txt"
    End Function
    
    Public Shared Function GetFolderOutputPath(folderName As String) As String
        Return WORK_PATH & "\result_" & folderName & ".csv"
    End Function
End Class

' 設定ファイル読み込みクラス
Public Class SettingsLoader
    Public Shared Function LoadSettings(settings As ApplicationSettings) As Boolean
        Try
            If Not File.Exists(ApplicationSettings.SETTINGS_PATH) Then
                ErrorHandler.ShowError("設定ファイルが見つかりません: " & ApplicationSettings.SETTINGS_PATH)
                Return False
            End If
            
            Dim lines As String() = File.ReadAllLines(ApplicationSettings.SETTINGS_PATH, System.Text.Encoding.Default)
            
            For Each line As String In lines
                line = line.Trim()
                ParseSettingLine(line, settings)
            Next
            
            If String.IsNullOrEmpty(settings.Columns) OrElse String.IsNullOrEmpty(settings.Headers) Then
                ErrorHandler.ShowError("設定ファイルの形式が正しくありません。")
                Return False
            End If
            
            Return True
        Catch ex As Exception
            ErrorHandler.ShowError("設定ファイルの読み込みに失敗しました: " & ex.Message)
            Return False
        End Try
    End Function
    
    Private Shared Sub ParseSettingLine(line As String, settings As ApplicationSettings)
        If line.StartsWith("each_column=") Then
            settings.Columns = ExtractValue(line, "each_column=")
        ElseIf line.StartsWith("each_header=") Then
            settings.Headers = ExtractValue(line, "each_header=")
        ElseIf line.StartsWith("sum_column=") Then
            settings.SumColumns = ExtractValue(line, "sum_column=")
        ElseIf line.StartsWith("sum_header=") Then
            settings.SumHeaders = ExtractValue(line, "sum_header=")
        ElseIf line.StartsWith("sum_object=") Then
            settings.SumObject = ExtractValue(line, "sum_object=")
        ElseIf line.StartsWith("sum_target=") Then
            settings.SumTarget = ExtractValue(line, "sum_target=")
        End If
    End Sub
    
    Private Shared Function ExtractValue(line As String, prefix As String) As String
        Dim value As String = line.Substring(prefix.Length)
        ' コメント部分を除去
        Dim commentIndex As Integer = value.IndexOf("#")
        If commentIndex >= 0 Then
            value = value.Substring(0, commentIndex).Trim()
        End If
        Return value.Trim()
    End Function
End Class

' エラーハンドリングクラス
Public Class ErrorHandler
    Public Shared Sub ShowError(msg As String, Optional ex As Exception = Nothing)
        Dim detail As String = msg
        If Not ex Is Nothing Then
            detail &= vbCrLf & "[例外] " & ex.GetType().ToString() & vbCrLf & ex.Message & vbCrLf & ex.StackTrace
        End If
        MsgBox(detail)
    End Sub
End Class

' プロセス実行クラス
Public Class ProcessExecutor
    Public Shared Function RunProcess(fileName As String, arguments As String, workingDir As String) As Tuple(Of Integer, String, String)
        Dim proc As New Process()
        proc.StartInfo.FileName = fileName
        proc.StartInfo.Arguments = arguments
        proc.StartInfo.WorkingDirectory = workingDir
        proc.StartInfo.UseShellExecute = False
        proc.StartInfo.RedirectStandardOutput = True
        proc.StartInfo.RedirectStandardError = True
        Try
            proc.Start()
        Catch ex As Exception
            Return New Tuple(Of Integer, String, String)(-1, "", ex.Message)
        End Try
        Dim stdOut As String = proc.StandardOutput.ReadToEnd()
        Dim stdErr As String = proc.StandardError.ReadToEnd()
        proc.WaitForExit()
        Return New Tuple(Of Integer, String, String)(proc.ExitCode, stdOut, stdErr)
    End Function
End Class

' ファイル処理クラス
Public Class FileProcessor
    Public Shared Function PreProcess(settings As ApplicationSettings) As Boolean
        ' ディレクトリ作成
        If Not Directory.Exists(ApplicationSettings.WORK_PATH) Then
            Directory.CreateDirectory(ApplicationSettings.WORK_PATH)
        End If
        
        ' ファイル存在チェック
        If Not File.Exists(ApplicationSettings.TOOL_PATH) Then
            ErrorHandler.ShowError("実行ファイルが見つかりません: " & ApplicationSettings.TOOL_PATH)
            Return False
        End If
        If Not File.Exists(ApplicationSettings.SETPDB_PATH) Then
            ErrorHandler.ShowError("設定ファイルが見つかりません: " & ApplicationSettings.SETPDB_PATH)
            Return False
        End If
        Return True
    End Function
    
    Public Shared Function GetPath(ByRef folderGroups As Dictionary(Of String, List(Of String))) As Boolean
        Try
            ' ファイル選択ダイアログを作成
            Dim openFileDialog As New OpenFileDialog()
            
            ' ダイアログの設定
            openFileDialog.Title = "iCAD図面ファイルを選択してください（複数選択可）"
            openFileDialog.Filter = "iCADファイル (*.icd)|*.icd|すべてのファイル (*.*)|*.*"
            openFileDialog.FilterIndex = 1
            openFileDialog.RestoreDirectory = True
            openFileDialog.Multiselect = True
            
            ' ダイアログを表示
            If openFileDialog.ShowDialog() = DialogResult.OK Then
                ' 選択されたファイルのパスを取得
                Dim selectedFiles() As String = openFileDialog.FileNames
                
                ' フォルダごとのグループを初期化
                folderGroups = New Dictionary(Of String, List(Of String))()
                
                ' 各ファイルの存在確認とフォルダごとのグループ化
                For Each fullPath As String In selectedFiles
                    ' ファイルの存在確認
                    If Not File.Exists(fullPath) Then
                        MsgBox("選択されたファイルが存在しません: " & fullPath)
                        Return False
                    End If
                    
                    ' フォルダパスを取得
                    Dim folderPath As String = Path.GetDirectoryName(fullPath)
                    
                    ' フォルダグループに追加
                    If Not folderGroups.ContainsKey(folderPath) Then
                        folderGroups(folderPath) = New List(Of String)()
                    End If
                    folderGroups(folderPath).Add(fullPath)
                Next
                
                ' ファイルが選択されていない場合
                If folderGroups.Count = 0 Then
                    MsgBox("ファイルが選択されませんでした。")
                    Return False
                End If
                
                Return True
            Else
                ' ユーザーがキャンセルした場合
                MsgBox("ファイルが選択されませんでした。")
                Return False
            End If
            
        Catch ex As Exception
            MsgBox("ファイル選択時にエラーが発生しました: " & ex.Message)
            Return False
        End Try
    End Function
    
    Public Shared Sub CreateModelListFile(folderPath As String, filesInFolder As List(Of String), listPath As String)
        Using sw As New StreamWriter(listPath, False, System.Text.Encoding.Default)
            ' 1行目：フォルダパス
            sw.WriteLine(folderPath)
            ' 2行目以降：ファイル名（拡張子込み）
            For Each fullPath As String In filesInFolder
                Dim fileName As String = Path.GetFileName(fullPath)
                sw.WriteLine(fileName)
            Next
        End Using
    End Sub
    
    Public Shared Function ExecuteBuhinTable(folderName As String, listPath As String, folderOutputPath As String) As Boolean
        ' 実行前のファイル存在確認
        If Not File.Exists(ApplicationSettings.TOOL_PATH) Then
            ErrorHandler.ShowError("実行ファイルが見つかりません: " & ApplicationSettings.TOOL_PATH)
            Return False
        End If
        If Not File.Exists(listPath) Then
            ErrorHandler.ShowError("リストファイルが見つかりません: " & listPath)
            Return False
        End If
        If Not File.Exists(ApplicationSettings.SETPDB_PATH) Then
            ErrorHandler.ShowError("設定ファイルが見つかりません: " & ApplicationSettings.SETPDB_PATH)
            Return False
        End If

        ' buhin_table_b実行
        Dim cmd As String = "/c " & ApplicationSettings.TOOL_PATH & " " & listPath & " " & ApplicationSettings.SETPDB_PATH & " " & folderOutputPath
        Dim result = ProcessExecutor.RunProcess("C:\Windows\System32\cmd.exe", cmd, "C:\ICADSX\bin")
        Dim exitCode As Integer = result.Item1
        Dim stdOut As String = result.Item2
        Dim stdErr As String = result.Item3
        
        ' 詳細なエラー情報を表示
        If exitCode <> 0 Then
            Dim errorDetail As String = "フォルダ「" & folderName & "」のbuhin_table_bの実行に失敗しました。" & vbCrLf & _
                                      "終了コード: " & exitCode & vbCrLf & _
                                      "標準出力: " & stdOut & vbCrLf & _
                                      "エラー出力: " & stdErr
            ErrorHandler.ShowError(errorDetail, New Exception(stdErr))
            Return False
        End If
        
        Return True
    End Function
End Class

' CSV処理クラス
Public Class CsvProcessor
    Public Shared Sub CreateFilteredCSV(ByVal inputPath As String, ByVal columns As String, ByVal headers As String)
        Try
            ' 保存先をユーザーが指定
            Dim saveFileDialog As New SaveFileDialog()
            saveFileDialog.Title = "フィルタリング済みCSVファイルの保存先を指定してください"
            saveFileDialog.Filter = "CSVファイル (*.csv)|*.csv|すべてのファイル (*.*)|*.*"
            saveFileDialog.FilterIndex = 1
            saveFileDialog.FileName = "result.filtered.csv"
            saveFileDialog.RestoreDirectory = True
            
            If saveFileDialog.ShowDialog() <> DialogResult.OK Then
                Return
            End If
            
            Dim outputPath As String = saveFileDialog.FileName
            Dim columnIndices As New List(Of Integer)()
            Dim headerNames As New List(Of String)()
            
            ' 設定ファイルの列番号をカンマ区切りで取得
            Dim columnNumbers() As String = columns.Split(","c)
            For Each colNum As String In columnNumbers
                Dim index As Integer
                If Integer.TryParse(colNum.Trim(), index) Then
                    columnIndices.Add(index - 1) ' 0ベースのインデックスに変換
                End If
            Next
            
            ' 設定ファイルのヘッダー名をカンマ区切りで取得
            Dim headerArray() As String = headers.Split(","c)
            For Each header As String In headerArray
                headerNames.Add(header.Trim())
            Next
            
            ' 入力ファイルを読み込み
            Dim lines() As String = File.ReadAllLines(inputPath, System.Text.Encoding.Default)
            
            ' 出力ファイルを作成
            Using sw As New StreamWriter(outputPath, False, System.Text.Encoding.Default)
                ' ヘッダー行を書き込み
                sw.WriteLine(String.Join(",", headerNames))
                
                ' データ行を処理
                For Each line As String In lines
                    Dim values() As String = line.Split(","c)
                    Dim filteredValues As New List(Of String)()
                    
                    ' 指定された列のみを抽出
                    For Each colIndex As Integer In columnIndices
                        If colIndex >= 0 AndAlso colIndex < values.Length Then
                            filteredValues.Add(values(colIndex))
                        End If
                    Next
                    
                    ' 抽出されたデータを書き込み
                    If filteredValues.Count > 0 Then
                        sw.WriteLine(String.Join(",", filteredValues))
                    End If
                Next
            End Using
            
            ' MsgBox("処理が完了しました。設定された列のみを抽出したCSVファイルは " & outputPath & " に保存されました。")
        Catch ex As Exception
            ErrorHandler.ShowError("CSVファイルのフィルタリングに失敗しました: " & ex.Message)
        End Try
    End Sub
    
    Public Shared Sub CreateSummedCSV(ByVal inputPath As String, ByVal sumColumns As String, ByVal sumHeaders As String, ByVal sumObject As String, ByVal sumTarget As String)
        Try
            ' 保存先をユーザーが指定
            Dim saveFileDialog As New SaveFileDialog()
            saveFileDialog.Title = "CSVファイルの保存先を指定してください"
            saveFileDialog.Filter = "CSVファイル (*.csv)|*.csv|すべてのファイル (*.*)|*.*"
            saveFileDialog.FilterIndex = 1
            saveFileDialog.FileName = "result.summed.csv"
            saveFileDialog.RestoreDirectory = True
            
            If saveFileDialog.ShowDialog() <> DialogResult.OK Then
                Return
            End If
            
            Dim outputPath As String = saveFileDialog.FileName
            Dim columnIndices As New List(Of Integer)()
            Dim headerNames As New List(Of String)()
            Dim objectIndex As Integer = -1
            Dim targetIndex As Integer = -1
            
            ' 設定ファイルの列番号をカンマ区切りで取得
            Dim columnNumbers() As String = sumColumns.Split(","c)
            For Each colNum As String In columnNumbers
                Dim index As Integer
                If Integer.TryParse(colNum.Trim(), index) Then
                    columnIndices.Add(index - 1) ' 0ベースのインデックスに変換
                End If
            Next
            
            ' 設定ファイルのヘッダー名をカンマ区切りで取得
            Dim headerArray() As String = sumHeaders.Split(","c)
            For Each header As String In headerArray
                headerNames.Add(header.Trim())
            Next
            
            ' 集計対象と集計値の列番号を取得
            If Integer.TryParse(sumObject.Trim(), objectIndex) Then
                objectIndex = objectIndex - 1 ' 0ベースのインデックスに変換
            End If
            If Integer.TryParse(sumTarget.Trim(), targetIndex) Then
                targetIndex = targetIndex - 1 ' 0ベースのインデックスに変換
            End If
            
            ' 入力ファイルを読み込み
            Dim lines() As String = File.ReadAllLines(inputPath, System.Text.Encoding.Default)
            
            ' 集計用の辞書を作成（部品名をキーとして、各列のデータを保存）
            Dim sumDict As New Dictionary(Of String, Dictionary(Of Integer, String))()
            Dim quantityDict As New Dictionary(Of String, Double)()
            
            ' データ行を処理して集計
            For Each line As String In lines
                Dim values() As String = line.Split(","c)
                
                ' NG行を除外（2列目が"OK"の行のみ処理）
                If values.Length > 1 AndAlso (values(1).Trim() = "OK" OrElse values(1).Trim() = "OK、") Then
                    If objectIndex >= 0 AndAlso objectIndex < values.Length AndAlso targetIndex >= 0 AndAlso targetIndex < values.Length Then
                        Dim objectValue As String = values(objectIndex).Trim()
                        Dim targetValue As String = values(targetIndex).Trim()
                        
                        ' 数値に変換して集計
                        Dim numericValue As Double
                        If Double.TryParse(targetValue, numericValue) Then
                            ' 数量の集計
                            If quantityDict.ContainsKey(objectValue) Then
                                quantityDict(objectValue) += numericValue
                            Else
                                quantityDict.Add(objectValue, numericValue)
                            End If
                            
                            ' 各列のデータを保存（最初のデータを使用）
                            If Not sumDict.ContainsKey(objectValue) Then
                                Dim columnData As New Dictionary(Of Integer, String)()
                                For Each colIndex As Integer In columnIndices
                                    If colIndex >= 0 AndAlso colIndex < values.Length Then
                                        columnData.Add(colIndex, values(colIndex))
                                    End If
                                Next
                                sumDict.Add(objectValue, columnData)
                            End If
                        End If
                    End If
                End If
            Next
            
            ' 出力ファイルを作成
            Using sw As New StreamWriter(outputPath, False, System.Text.Encoding.Default)
                ' ヘッダー行を書き込み
                sw.WriteLine(sumHeaders)
                
                ' 集計結果を書き込み
                For Each kvp As KeyValuePair(Of String, Double) In quantityDict
                    Dim outputValues As New List(Of String)()
                    
                    ' 設定された列のデータを順番に追加
                    For Each colIndex As Integer In columnIndices
                        If colIndex = targetIndex Then
                            ' 数量の列の場合は集計値を使用
                            outputValues.Add(kvp.Value.ToString())
                        ElseIf sumDict.ContainsKey(kvp.Key) AndAlso sumDict(kvp.Key).ContainsKey(colIndex) Then
                            outputValues.Add(sumDict(kvp.Key)(colIndex))
                        Else
                            outputValues.Add("")
                        End If
                    Next
                    
                    sw.WriteLine(String.Join(",", outputValues))
                Next
            End Using
            
            ' MsgBox("処理が完了しました。部品集計結果は " & outputPath & " に保存されました。")
        Catch ex As Exception
            ErrorHandler.ShowError("部品集計処理に失敗しました: " & ex.Message)
        End Try
    End Sub
End Class

' メインアプリケーションクラス
Public Class IcadPartsProcessor
    Private settings As ApplicationSettings
    
    Public Sub New()
        settings = New ApplicationSettings()
    End Sub
    
    Public Sub Process()
        Try
            ' Windows Formsの初期化
            Application.EnableVisualStyles()
            Application.SetCompatibleTextRenderingDefault(False)
            
            ' 設定ファイルの読み込み
            If Not SettingsLoader.LoadSettings(settings) Then
                Exit Sub
            End If

            ' 前処理
            If Not FileProcessor.PreProcess(settings) Then
                Exit Sub
            End If

            ' ファイル選択
            Dim folderGroups As Dictionary(Of String, List(Of String)) = Nothing
            If Not FileProcessor.GetPath(folderGroups) Then
                Exit Sub
            End If

            ' ファイル確認フォームを表示
            Dim confirmForm As New FileConfirmForm(folderGroups)
            If confirmForm.ShowDialog() <> DialogResult.OK Then
                Exit Sub
            End If
            ' 編集されたフォルダグループを取得
            folderGroups = confirmForm.GetFolderGroups()
            ' 部品集計の設定を取得
            Dim sumByPart As Boolean = confirmForm.SumByPart

            ' フォルダごとの処理
            Dim allResults As List(Of String) = New List(Of String)()
            
            For Each folderGroup In folderGroups
                Dim folderPath As String = folderGroup.Key
                Dim filesInFolder As List(Of String) = folderGroup.Value
                
                ' フォルダごとのmodel_list.txtパスを生成
                Dim folderName As String = Path.GetFileName(folderPath)
                Dim listPath As String = ApplicationSettings.GetFolderListPath(folderName)
                
                ' model_list.txtの作成
                FileProcessor.CreateModelListFile(folderPath, filesInFolder, listPath)
                
                ' フォルダごとの出力ファイルパスを生成
                Dim folderOutputPath As String = ApplicationSettings.GetFolderOutputPath(folderName)
                
                ' buhin_table_b実行
                If Not FileProcessor.ExecuteBuhinTable(folderName, listPath, folderOutputPath) Then
                    Continue For
                End If

                ' フォルダごとのresult.csvの存在確認と読み込み
                If File.Exists(folderOutputPath) Then
                    Try
                        Dim csvLines As String() = File.ReadAllLines(folderOutputPath, System.Text.Encoding.Default)
                        ' ヘッダー行（1行目と2行目）を除いて結果を統合
                        If csvLines.Length > 2 Then
                            For i As Integer = 2 To csvLines.Length - 1
                                allResults.Add(csvLines(i))
                            Next
                        End If
                    Catch ex As Exception
                        ErrorHandler.ShowError("フォルダ「" & folderName & "」のCSVファイル読み込みに失敗しました: " & ex.Message)
                    End Try
                Else
                    ErrorHandler.ShowError("フォルダ「" & folderName & "」の部品表出力に失敗しました。result.csvが作成されていません。")
                End If
            Next

            ' 統合された結果を最終的なresult.csvに保存
            If allResults.Count > 0 Then
                Try
                    Dim outputPath As String = ApplicationSettings.GetOutputPath()
                    Using sw As New StreamWriter(outputPath, False, System.Text.Encoding.Default)
                        ' 統合された結果を書き込み（ヘッダーなし）
                        For Each line As String In allResults
                            sw.WriteLine(line)
                        Next
                    End Using
                    ' MsgBox("処理が完了しました。統合された結果は " & outputPath & " に保存されました。")
                    
                    ' 部品集計が選択されている場合は集計処理を実行、そうでなければフィルタリング処理を実行
                    If sumByPart Then
                        CsvProcessor.CreateSummedCSV(outputPath, settings.SumColumns, settings.SumHeaders, settings.SumObject, settings.SumTarget)
                    Else
                        ' 設定ファイルで指定された列のみを抽出してヘッダー付きCSVを作成
                        CsvProcessor.CreateFilteredCSV(outputPath, settings.Columns, settings.Headers)
                    End If
                    
                Catch ex As Exception
                    ErrorHandler.ShowError("統合結果の保存に失敗しました: " & ex.Message)
                End Try
            Else
                ErrorHandler.ShowError("処理が完了しましたが、有効な結果がありませんでした。")
            End If

        Catch ex As Exception
            ErrorHandler.ShowError("エラーが発生しました", ex)
        End Try
    End Sub
End Class

' メインモジュール
Module Program
    Sub Main()
        Dim processor As New IcadPartsProcessor()
        processor.Process()
    End Sub
End Module

'==========
'　ファイル確認フォームクラス
'　選択されたファイルを確認・編集するためのGUI
'==========

Public Class FileConfirmForm
    Inherits Form
    
    Private folderGroups As Dictionary(Of String, List(Of String))
    Private treeView As TreeView
    Private btnOK As Button
    Private btnCancel As Button
    Private btnRemove As Button
    Private btnAdd As Button
    Private lblStatus As Label
    Private chkSumByPart As CheckBox
    
    Public Sub New(ByVal groups As Dictionary(Of String, List(Of String)))
        folderGroups = New Dictionary(Of String, List(Of String))(groups)
        InitializeComponents()
        LoadFolderGroups()
        UpdateStatus()
    End Sub
    
    Private Sub InitializeComponents()
        ' フォームの設定
        Me.Text = "選択されたファイルの確認・編集"
        Me.Size = New Size(700, 500)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        
        ' TreeViewの設定
        treeView = New TreeView()
        treeView.Location = New Point(10, 10)
        treeView.Size = New Size(560, 350)
        treeView.CheckBoxes = True
        AddHandler treeView.AfterCheck, AddressOf TreeView_AfterCheck
        AddHandler treeView.AfterSelect, AddressOf TreeView_AfterSelect
        Me.Controls.Add(treeView)
        
        ' ボタンの設定
        btnAdd = New Button()
        btnAdd.Text = "ファイル追加"
        btnAdd.Location = New Point(580, 10)
        btnAdd.Size = New Size(100, 30)
        AddHandler btnAdd.Click, AddressOf BtnAdd_Click
        Me.Controls.Add(btnAdd)
        
        btnRemove = New Button()
        btnRemove.Text = "選択項目を削除"
        btnRemove.Location = New Point(580, 50)
        btnRemove.Size = New Size(100, 30)
        AddHandler btnRemove.Click, AddressOf BtnRemove_Click
        Me.Controls.Add(btnRemove)
        
        ' チェックボックスの設定
        chkSumByPart = New CheckBox()
        chkSumByPart.Text = "部品で集計する"
        chkSumByPart.Location = New Point(10, 400)
        chkSumByPart.Size = New Size(150, 30)
        chkSumByPart.Checked = False
        Me.Controls.Add(chkSumByPart)
        
        ' ステータスラベル
        lblStatus = New Label()
        lblStatus.Location = New Point(10, 370)
        lblStatus.Size = New Size(560, 20)
        lblStatus.Text = ""
        Me.Controls.Add(lblStatus)
        
        btnOK = New Button()
        btnOK.Text = "OK"
        btnOK.Location = New Point(580, 420)
        btnOK.Size = New Size(100, 30)
        btnOK.DialogResult = DialogResult.OK
        Me.Controls.Add(btnOK)
        
        btnCancel = New Button()
        btnCancel.Text = "キャンセル"
        btnCancel.Location = New Point(470, 420)
        btnCancel.Size = New Size(100, 30)
        btnCancel.DialogResult = DialogResult.Cancel
        Me.Controls.Add(btnCancel)
    End Sub
    
    Private Sub LoadFolderGroups()
        treeView.Nodes.Clear()
        
        For Each folderGroup In folderGroups
            Dim folderPath As String = folderGroup.Key
            Dim folderName As String = Path.GetFileName(folderPath)
            Dim filesInFolder As List(Of String) = folderGroup.Value
            
            ' フォルダノードを作成
            Dim folderNode As TreeNode = New TreeNode(folderName & " (" & filesInFolder.Count & "個)")
            folderNode.Tag = folderPath
            folderNode.Checked = True
            
            ' ファイルノードを追加
            For Each filePath As String In filesInFolder
                Dim fileName As String = Path.GetFileName(filePath)
                Dim fileNode As TreeNode = New TreeNode(fileName)
                fileNode.Tag = filePath
                fileNode.Checked = True
                folderNode.Nodes.Add(fileNode)
            Next
            
            treeView.Nodes.Add(folderNode)
        Next
        
        treeView.ExpandAll()
    End Sub
    
    Private Sub TreeView_AfterCheck(sender As Object, e As TreeViewEventArgs)
        ' 親ノードのチェック状態に応じて子ノードを更新
        If e.Node.Parent Is Nothing Then
            ' フォルダノードの場合
            For Each childNode As TreeNode In e.Node.Nodes
                childNode.Checked = e.Node.Checked
            Next
        Else
            ' ファイルノードの場合
            Dim parentNode As TreeNode = e.Node.Parent
            Dim allChecked As Boolean = True
            Dim anyChecked As Boolean = False
            
            For Each childNode As TreeNode In parentNode.Nodes
                If childNode.Checked Then
                    anyChecked = True
                Else
                    allChecked = False
                End If
            Next
            
            parentNode.Checked = anyChecked
        End If
        
        UpdateStatus()
    End Sub
    
    Private Sub TreeView_AfterSelect(sender As Object, e As TreeViewEventArgs)
        UpdateStatus()
    End Sub
    
    Private Sub BtnAdd_Click(sender As Object, e As EventArgs)
        ' ファイル追加ダイアログを表示
        Dim openFileDialog As New OpenFileDialog()
        openFileDialog.Title = "追加するiCAD図面ファイルを選択してください"
        openFileDialog.Filter = "iCADファイル (*.icd)|*.icd|すべてのファイル (*.*)|*.*"
        openFileDialog.FilterIndex = 1
        openFileDialog.RestoreDirectory = True
        openFileDialog.Multiselect = True
        
        If openFileDialog.ShowDialog() = DialogResult.OK Then
            ' 選択されたファイルを追加
            For Each filePath As String In openFileDialog.FileNames
                If File.Exists(filePath) Then
                    Dim folderPath As String = Path.GetDirectoryName(filePath)
                    
                    ' フォルダグループに追加
                    If Not folderGroups.ContainsKey(folderPath) Then
                        folderGroups(folderPath) = New List(Of String)()
                    End If
                    
                    ' 重複チェック
                    If Not folderGroups(folderPath).Contains(filePath) Then
                        folderGroups(folderPath).Add(filePath)
                    End If
                End If
            Next
            
            LoadFolderGroups()
            UpdateStatus()
        End If
    End Sub
    
    Private Sub BtnRemove_Click(sender As Object, e As EventArgs)
        ' 選択された項目を削除
        Dim selectedNode As TreeNode = treeView.SelectedNode
        If selectedNode Is Nothing Then
            MsgBox("削除する項目を選択してください。")
            Return
        End If
        
        If selectedNode.Parent Is Nothing Then
            ' フォルダノードが選択された場合
            Dim folderPath As String = selectedNode.Tag.ToString()
            If folderGroups.ContainsKey(folderPath) Then
                folderGroups.Remove(folderPath)
                MsgBox("フォルダ「" & selectedNode.Text & "」を削除しました。")
            End If
        Else
            ' ファイルノードが選択された場合
            Dim filePath As String = selectedNode.Tag.ToString()
            Dim folderPath As String = selectedNode.Parent.Tag.ToString()
            
            If folderGroups.ContainsKey(folderPath) Then
                If folderGroups(folderPath).Contains(filePath) Then
                    folderGroups(folderPath).Remove(filePath)
                    MsgBox("ファイル「" & selectedNode.Text & "」を削除しました。")
                    
                    ' フォルダ内のファイルがなくなった場合はフォルダも削除
                    If folderGroups(folderPath).Count = 0 Then
                        folderGroups.Remove(folderPath)
                    End If
                End If
            End If
        End If
        
        LoadFolderGroups()
        UpdateStatus()
        
        If folderGroups.Count = 0 Then
            MsgBox("すべてのファイルが削除されました。")
        End If
    End Sub
    
    Private Sub UpdateStatus()
        ' ステータス情報を更新
        Dim totalFolders As Integer = folderGroups.Count
        Dim totalFiles As Integer = 0
        Dim checkedFiles As Integer = 0
        
        For Each folderGroup In folderGroups
            totalFiles += folderGroup.Value.Count
        Next
        
        ' チェックされたファイル数をカウント
        For Each folderNode As TreeNode In treeView.Nodes
            For Each fileNode As TreeNode In folderNode.Nodes
                If fileNode.Checked Then
                    checkedFiles += 1
                End If
            Next
        Next
        
        lblStatus.Text = String.Format("フォルダ: {0}個, ファイル: {1}個 (選択: {2}個)", totalFolders, totalFiles, checkedFiles)
    End Sub
    
    Public Function GetFolderGroups() As Dictionary(Of String, List(Of String))
        Return folderGroups
    End Function
    
    Public ReadOnly Property SumByPart As Boolean
        Get
            Return chkSumByPart.Checked
        End Get
    End Property
End Class 