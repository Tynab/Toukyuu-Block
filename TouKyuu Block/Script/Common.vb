Imports System.Console
Imports System.ConsoleColor
Imports System.Globalization
Imports System.IO
Imports System.IO.Directory
Imports System.Runtime.CompilerServices
Imports System.Threading.Thread
Imports System.Windows.Forms
Imports System.Windows.Forms.MessageBox
Imports System.Windows.Forms.MessageBoxButtons
Imports System.Windows.Forms.MessageBoxDefaultButton
Imports System.Windows.Forms.MessageBoxIcon

Friend Module Common
#Region "Helper"
    ''' <summary>
    ''' Update valid license.
    ''' </summary>
    Friend Sub UpdVldLic()
        My.Settings.Chk_Key = True
        My.Settings.Save()
    End Sub

    ''' <summary>
    ''' Fade in form.
    ''' </summary>
    <Extension()>
    Friend Sub FIFrm(frm As Form)
        While frm.Opacity < 1
            frm.Opacity += 0.05
            frm.Update()
            Sleep(10)
        End While
    End Sub

    ''' <summary>
    ''' Fade out form.
    ''' </summary>
    <Extension()>
    Friend Sub FOFrm(frm As Form)
        While frm.Opacity > 0
            frm.Opacity -= 0.05
            frm.Update()
            Sleep(10)
        End While
    End Sub
#End Region

#Region "Master"
    ''' <summary>
    ''' First run: check for an update, then calculate until the user stops.
    ''' </summary>
    Friend Sub FstRunApp()
        HdrSty("アップデートの確認...")
        CheckForUpdate()
        Do
            RunApp()
        Loop While AskContinue()
    End Sub

    ''' <summary>
    ''' One calculation.
    ''' </summary>
    Private Sub RunApp()
        Intro()
        Dim n = InpCount(vbTab & "面積の数量: ")
        Dim areas(n - 1) As Area
        For k = 0 To n - 1
            areas(k) = New Area
        Next
        Dim sHx = ""
        If n > 1 Then
            ' Input w and h of each area. Empty or 0 goes back one step.
            Dim i = 0
            Dim askH = False
            Do While i < n
                Logger(areas, i)
                If Not askH Then
                    Dim w As Decimal
                    If InpLen("w = ", w) Then
                        areas(i).W = w
                        askH = True
                    ElseIf i > 0 Then
                        ' back to h of the previous area
                        areas(i) = New Area
                        i -= 1
                        areas(i).H = 0D
                        askH = True
                    End If
                Else
                    Dim h As Decimal
                    If InpLen(vbTab & "h = ", h) Then
                        areas(i).H = h
                        askH = False
                        i += 1
                    Else
                        ' back to w of this area
                        areas(i) = New Area
                        askH = False
                    End If
                End If
            Loop
            sHx = History(areas, n - 1) & vbCrLf
        End If
        ' Input W and H of the whole. Empty or 0 starts again from W.
        Dim sigArea = New Area
        Do
            Intro()
            HxSty(sHx & "Σ) ")
            Dim w As Decimal
            If Not InpLen("W = ", w) Then
                Continue Do
            End If
            Intro()
            HxSty(sHx & $"Σ) W = {FmtNum(w)}")
            Dim h As Decimal
            If InpLen(vbTab & "H = ", h) Then
                sigArea.W = w
                sigArea.H = h
                Exit Do
            End If
        Loop
        ' Process
        If n = 1 Then
            areas(0) = New Area With {
                .W = sigArea.W,
                .H = sigArea.H
            }
        End If
        Dim sigP = sigArea.PArea()
        Dim sigS = 0D
        For Each item In areas
            sigS += item.SArea()
        Next
        Dim box = BoxCount(sigP, sigS)
        ' Output
        Dim values = {
            FmtNum(sigArea.W),
            FmtNum(sigArea.H),
            FmtNum(sigP),
            FmtNum(sigS),
            box.ToString(CultureInfo.InvariantCulture),
            (box * BLOCKS_PER_BOX).ToString(CultureInfo.InvariantCulture)
        }
        Dim width = values.Max(Function(v) v.Length)
        Intro()
        HxSty(vbTab & "Ｗ (mm)" & vbTab & vbTab & ": " & values(0).PadLeft(width) & vbCrLf)
        HxSty(vbTab & "Ｈ (mm)" & vbTab & vbTab & ": " & values(1).PadLeft(width) & vbCrLf)
        RsltSty(vbTab & "Ｐ (m)" & vbTab & vbTab & ": " & values(2).PadLeft(width) & vbCrLf)
        RsltSty(vbTab & "Ｓ (m²)" & vbTab & vbTab & ": " & values(3).PadLeft(width) & vbCrLf)
        RsltSty(vbTab & "ブロック (箱)" & vbTab & ": " & values(4).PadLeft(width) & vbCrLf)
        RsltSty(vbTab & "ブロック (個)" & vbTab & ": " & values(5).PadLeft(width) & vbCrLf)
    End Sub
#End Region

#Region "Main"
    ''' <summary>
    ''' Create directory advanced.
    ''' </summary>
    ''' <param name="path">Folder path.</param>
    Friend Sub CrtDirAdv(path As String)
        If Not Exists(path) Then
            CreateDirectory(path)
        End If
    End Sub

    ''' <summary>
    ''' Delete file advanced.
    ''' </summary>
    ''' <param name="path">File path.</param>
    Friend Sub DelFileAdv(path As String)
        If File.Exists(path) Then
            File.Delete(path)
        End If
    End Sub

    ''' <summary>
    ''' History of the areas entered so far, up to and including the current one.
    ''' The current one shows only its number (and w once entered), ready for the next prompt.
    ''' </summary>
    ''' <param name="areas">Areas.</param>
    ''' <param name="current">Index of the current area.</param>
    ''' <returns>History text.</returns>
    Private Function History(areas As Area(), current As Integer) As String
        Dim sHx = ""
        For j = 0 To Math.Min(current, areas.Length - 1)
            sHx &= $"{j + 1}) "
            If areas(j).W > 0D Then
                sHx &= $"w = {FmtNum(areas(j).W)}"
            Else
                Exit For
            End If
            If areas(j).H > 0D Then
                sHx &= vbTab & $"h = {FmtNum(areas(j).H)}" & vbCrLf
            Else
                Exit For
            End If
        Next
        Return sHx
    End Function

    ''' <summary>
    ''' Redraw the screen with the history.
    ''' </summary>
    ''' <param name="areas">Areas.</param>
    ''' <param name="current">Index of the current area.</param>
    Private Sub Logger(areas As Area(), current As Integer)
        Intro()
        HxSty(History(areas, current))
    End Sub
#End Region

#Region "Timer"
    ''' <summary>
    ''' Start timer advanced.
    ''' </summary>
    <Extension()>
    Friend Sub StrtAdv(tmr As Timer)
        If Not tmr.Enabled Then
            tmr.Start()
        End If
    End Sub

    ''' <summary>
    ''' Stop timer advanced.
    ''' </summary>
    <Extension()>
    Friend Sub StopAdv(tmr As Timer)
        If tmr.Enabled Then
            tmr.Stop()
        End If
    End Sub
#End Region

#Region "Actor"
    ''' <summary>
    ''' Header style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub HdrSty(caption As String)
        ForegroundColor = DarkYellow
        Write(caption)
    End Sub

    ''' <summary>
    ''' Intro style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub IntroSty(caption As String)
        ForegroundColor = Blue
        Write(caption)
    End Sub

    ''' <summary>
    ''' Credit style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub CreditSty(caption As String)
        ForegroundColor = DarkGray
        Write(caption)
    End Sub

    ''' <summary>
    ''' Title style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub TitSty(caption As String)
        ForegroundColor = Green
        Write(caption)
    End Sub

    ''' <summary>
    ''' Input style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub InpSty(caption As String)
        ForegroundColor = Cyan
        Write(caption)
    End Sub

    ''' <summary>
    ''' History style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub HxSty(caption As String)
        ForegroundColor = Gray
        Write(caption)
    End Sub

    ''' <summary>
    ''' Result style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub RsltSty(caption As String)
        ForegroundColor = DarkCyan
        Write(caption)
    End Sub

    ''' <summary>
    ''' Error style.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Friend Sub ErrSty(caption As String)
        ForegroundColor = Red
        Write(caption)
    End Sub

    ''' <summary>
    ''' Prefix input.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    Private Sub PrefInp(caption As String)
        InpSty(caption)
        ForegroundColor = White
    End Sub

    ''' <summary>
    ''' Intro, with the input rule for lengths.
    ''' </summary>
    Private Sub Intro()
        Clear()
        IntroSty(My.Resources.gr_name & vbCrLf)
        IntroSty(My.Resources.cc_text & vbCrLf)
        TitSty(vbCrLf & My.Resources.app_true_name & vbCrLf)
        CreditSty("※ 30 未満の数値はモジュール (×910 mm)、30 以上は mm。mm で指定する場合は「25mm」のように入力。" & vbCrLf)
        CreditSty("※ 空欄または 0 で一つ前に戻ります。" & vbCrLf & vbCrLf)
    End Sub

    ''' <summary>
    ''' Ask whether to calculate again.
    ''' </summary>
    ''' <returns>True to continue.</returns>
    Private Function AskContinue() As Boolean
        CreditSty(vbCrLf & "続行するには、任意のキーを押してください...")
        WaitKey()
        Return Show("続けたいですか？", "質問", YesNo, Question, Button2) = DialogResult.Yes
    End Function

    ''' <summary>
    ''' Wait for a key, also when the input is redirected.
    ''' </summary>
    Friend Sub WaitKey()
        Try
            ReadKey(True)
        Catch ex As InvalidOperationException
            ' input redirected: nothing to wait for
        End Try
    End Sub

    ''' <summary>
    ''' Read a line; end the app when the input is closed.
    ''' </summary>
    ''' <returns>Line typed.</returns>
    Private Function ReadInput() As String
        Dim line = ReadLine()
        If line Is Nothing Then
            Environment.Exit(0)
        End If
        Return line
    End Function

    ''' <summary>
    ''' Input the number of areas: asks again until it is a whole number from 1 to 999.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    ''' <returns>Number of areas.</returns>
    Private Function InpCount(caption As String) As Integer
        Do
            PrefInp(caption)
            Dim n As Integer
            If ParseCount(ReadInput(), n) Then
                Return n
            End If
            ErrSty($"1～{MAX_AREA_COUNT} の整数を入力してください。" & vbCrLf)
        Loop
    End Function

    ''' <summary>
    ''' Input a length in mm (values below 30 are modules of 910 mm).
    ''' Asks again on text that is not a number.
    ''' </summary>
    ''' <param name="caption">Caption.</param>
    ''' <param name="mm">Length in mm.</param>
    ''' <returns>False when the user leaves it empty or types 0 (go back).</returns>
    Private Function InpLen(caption As String, ByRef mm As Decimal) As Boolean
        Do
            PrefInp(caption)
            Select Case ParseLength(ReadInput(), mm)
                Case LengthInput.Valid
                    Return True
                Case LengthInput.Back
                    Return False
                Case Else
                    ErrSty(vbCrLf & "数値を入力してください（例: 1500、1,500、2.5、25mm）。" & vbCrLf)
            End Select
        Loop
    End Function
#End Region
End Module
