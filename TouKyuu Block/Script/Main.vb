Imports System.Console
Imports System.Text.Encoding
Imports System.Windows.Forms
Imports System.Windows.Forms.DialogResult
Imports System.Windows.Forms.MessageBox
Imports System.Windows.Forms.MessageBoxButtons

Public Module Main
    ''' <summary>
    ''' Main.
    ''' </summary>
    <STAThread>
    Public Sub Main()
        OutputEncoding = UTF8
        If Not My.Settings.Chk_Key Then
            Do
                If IsValidLicenceKey(InputBox("シリアルを入力", "ライセンスキー")) Then
                    UpdVldLic()
                    Exit Do
                End If
                If Show("ライセンスが間違っています！", "エラー", RetryCancel, MessageBoxIcon.Error) <> Retry Then
                    ErrSty("終了するには、任意のキーを押してください...")
                    WaitKey()
                    Return
                End If
            Loop
        End If
        FstRunApp()
    End Sub
End Module
