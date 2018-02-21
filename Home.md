'-------------------------------------------------------------------------------
' Excelファイルを別ウィンドウで開く右クリックメニューを追加するスクリプト
' 
' ExcelReadOnly.vbs
' 
' Copyright (c) 2017 MATsuRIX
' 
' This software is released under the MIT License.
' http://opensource.org/licenses/mit-license.php
'-------------------------------------------------------------------------------
' 動作確認 : Windows 7 + Excel 2010
'-------------------------------------------------------------------------------
' 以下参考サイト

' 株式会社医療情報総合研究所 - Excelのブックを別ウィンドウで開く3つの方法
' http://blog.jmiri.net/?p=995'

' RelaxTools - エクスプローラから直接Excelファイルを読み取り専用で開く
' http://qiita.com/RelaxTools/items/84c9f362465a40275fe3'
'-------------------------------------------------------------------------------
Option Explicit

On Error Resume Next

If WScript.Arguments.Count = 0 Then

    '自分自身を管理者権限で実行
    With CreateObject("Shell.Application")
        .ShellExecute WScript.FullName, """" & WScript.ScriptFullName & """ dummy", "", "runas"
    End With

    WScript.Quit

End If


Dim excelPath
excelPath = "C:\Program Files (x86)\Microsoft Office\Office14"

If MsgBox("エクスプローラに右クリックメニュー（Excelを別ウィンドウで開く）を追加しますか？", vbYesNo + vbQuestion, "Excel別窓メニュー追加") = vbNo Then 
    WScript.Quit 
End IF

Dim prompt
prompt = "Excelのインストールパスを入力してください" & vbCrLf & _
     "表示されているパスはExcel2010のデフォルトインストールパスになります。" & vbCrLf & _
     "Excelのバージョンが異なる、またはインストールフォルダを変更した場合はパスを入力してください。" & vbCrLf & _
     "  Excel2007・・・12" & vbCrLf & _
     "  Excel2010・・・14" & vbCrLf & _
     "  Excel2013・・・15" & vbCrLf & _
     "  Excel2016・・・16"

excelPath = InputBoxEx(prompt, "Excelのインストールパス", excelPath)

excelPath = """" & excelPath & "\EXCEL.EXE"""

Call AddMenu(false, "Excel(別窓)")

If MsgBox("続けて読み取り専用で開くメニューを追加しますか？", vbYesNo + vbQuestion, "Excel別窓メニュー追加") = vbYes Then 
	Call AddMenu(true, "Excel(別窓読み取り専用)")
End IF

    
    'Dim menuText
    'menuText = "Excel(別窓)"
    
    'menuText = InputBoxEx("右クリックメニュー名を入力してください。", "右クリックメニュー", menuText)


    'Dim regKey
    'regKey = "HKCR\Excel.Sheet.12\shell\" & menuText & "\command\"

    '別窓設定をメニュー追加する
    '.RegWrite regKey, excelPath & " ""%1""", "REG_SZ"



Sub AddMenu(isReadonly, menuText)

	With WScript.CreateObject("WScript.Shell")

		menuText = InputBoxEx("右クリックメニュー名を入力してください。", "右クリックメニュー", menuText)

		Dim regKey
		regKey = "HKCR\Excel.Sheet.12\shell\" & menuText & "\command\"

		Dim regValue
		If isReadonly = true Then
			regValue = excelPath & " -r " & """%1"""
		Else
			regValue = excelPath & " """%1"""
		End If

		    '別窓設定をメニュー追加する
		.RegWrite regKey, regValue, "REG_SZ"

		If Err.Number = 0 Then
	    	MsgBox "正常に右クリックメニューを追加しました。", vbInformation + vbOkOnly, "Excel別窓メニュー追加"
		Else
			MsgBox "エラーが発生しました。", vbCritical + vbOkOnly, "Excel別窓メニュー追加"
		    WScript.Quit
		End IF
	End With

End Sub

Function InputBoxEx(prompt, title, default)
    Dim ret
    ret = InputBox(prompt, title, default)

    ' キャンセルされたら終了
    If Len(ret) = 0 Then
        WScript.Quit
    End If
    
    InputBoxEx = ret
End Function
