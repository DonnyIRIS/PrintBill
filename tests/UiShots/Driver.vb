Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.IO
Imports System.Linq
Imports System.Net
Imports System.Net.Sockets
Imports System.Runtime.InteropServices
Imports System.Security.Cryptography
Imports System.Threading
Imports System.Windows.Automation
Imports PrintBill

''' <summary>
''' What the Windows checks use to put the real, running PrintBill through its paces the way a person and
''' a printer would: a stand-in printer that takes whatever is sent to it, something that answers the
''' billing prompt on screen, and a long run of jobs through the parts that receive and send them on.
''' </summary>
Public Module Driver

    Private Function Sha(bytes As Byte()) As String
        Using hash As SHA256 = SHA256.Create()
            Return BitConverter.ToString(hash.ComputeHash(bytes)).Replace("-", "").Substring(0, 16)
        End Using
    End Function

    ' ------------------------------------------------------------ looking at a running program

    <DllImport("user32.dll")>
    Private Function GetGuiResources(process As IntPtr, flags As UInteger) As UInteger
    End Function

    ''' <summary>
    ''' What a running program is holding on to, to see whether it grows with use:
    ''' procstats &lt;db, unused&gt; &lt;output file&gt; &lt;process id&gt;
    ''' </summary>
    Public Sub ProcStats(outPath As String, processId As Integer)
        Try
            Using p As Process = Process.GetProcessById(processId)
                p.Refresh()
                File.WriteAllText(outPath, "STATS handles=" & p.HandleCount.ToString() & " threads=" & p.Threads.Count.ToString() &
                                  " privateMB=" & (p.PrivateMemorySize64 \ (1024 * 1024)).ToString() &
                                  " gdi=" & GetGuiResources(p.Handle, 0UI).ToString() & " user=" & GetGuiResources(p.Handle, 1UI).ToString())
            End Using
        Catch ex As Exception
            File.WriteAllText(outPath, "FAILED " & ex.GetType().Name & ": " & ex.Message)
        End Try
    End Sub

    ''' <summary>
    ''' What PrintBill asks Windows every few seconds for as long as it runs (the print queues, the job that is
    ''' printing, who has the port), asked thousands of times in a row to see whether anything is left behind
    ''' each time. On a PC that is never switched off, a handle lost per look would add up to thousands a day.
    ''' leakcheck &lt;db, unused&gt; &lt;output file&gt; &lt;printer name&gt; &lt;rounds&gt;
    ''' </summary>
    Public Sub LeakCheck(outPath As String, queueName As String, rounds As Integer)
        Try
            Dim me_ As Process = Process.GetCurrentProcess()
            Dim found As Integer = 0
            Dim oneRound As Action(Of Integer) =
                Sub(i As Integer)
                    Dim queue As QueueState = Spooler.GetQueue(queueName)
                    If queue.Exists Then found += 1
                    Spooler.ProbeJob(queueName)
                    Spooler.GetDetails(queueName)
                    Spooler.PortTargetOf(queue.Port)
                    PortOwner.Find(9101)
                    If i Mod 25 = 0 Then Spooler.ListPrinters(queueName, True)
                End Sub
            For i As Integer = 1 To 50
                oneRound(i)
            Next
            GC.Collect()
            GC.WaitForPendingFinalizers()
            GC.Collect()
            me_.Refresh()
            Dim handlesBefore As Integer = me_.HandleCount
            Dim memoryBefore As Long = me_.PrivateMemorySize64
            Dim clock As Stopwatch = Stopwatch.StartNew()
            For i As Integer = 1 To rounds
                oneRound(i)
            Next
            clock.Stop()
            GC.Collect()
            GC.WaitForPendingFinalizers()
            GC.Collect()
            me_.Refresh()
            File.WriteAllText(outPath, "LEAK rounds=" & rounds.ToString() & " found=" & found.ToString() & " handles=" & (me_.HandleCount - handlesBefore).ToString() &
                              " (" & handlesBefore.ToString() & " to " & me_.HandleCount.ToString() & ") memoryKB=" & ((me_.PrivateMemorySize64 - memoryBefore) \ 1024).ToString() &
                              " seconds=" & CInt(clock.Elapsed.TotalSeconds).ToString())
        Catch ex As Exception
            File.WriteAllText(outPath, "FAILED " & ex.GetType().Name & ": " & ex.Message)
        End Try
    End Sub

    ''' <summary>
    ''' A picture of one window as it is on screen right now (only that window, not what else is on the screen):
    ''' screen &lt;db, unused&gt; &lt;png file&gt; &lt;window title&gt;
    ''' </summary>
    Public Sub Screen(outPath As String, title As String)
        Try
            Dim window As AutomationElement = AutomationElement.RootElement.FindFirst(TreeScope.Children, New PropertyCondition(AutomationElement.NameProperty, title))
            If window Is Nothing Then
                Directory.CreateDirectory(Path.GetDirectoryName(outPath))
                File.WriteAllText(outPath & ".txt", "No picture: no window named """ & title & """ is on screen.")
                Return
            End If
            Dim where As System.Windows.Rect = window.Current.BoundingRectangle
            Dim screenArea As Rectangle = System.Windows.Forms.SystemInformation.VirtualScreen
            Dim bounds As Rectangle = Rectangle.Intersect(screenArea, New Rectangle(CInt(where.X) - 6, CInt(where.Y) - 6, CInt(where.Width) + 12, CInt(where.Height) + 12))
            If bounds.Width <= 0 OrElse bounds.Height <= 0 Then Return
            Using picture As New Bitmap(bounds.Width, bounds.Height)
                Using g As Graphics = Graphics.FromImage(picture)
                    g.CopyFromScreen(bounds.Location, Point.Empty, bounds.Size)
                End Using
                Directory.CreateDirectory(Path.GetDirectoryName(outPath))
                picture.Save(outPath, Imaging.ImageFormat.Png)
            End Using
        Catch ex As Exception
            Try
                File.WriteAllText(outPath & ".txt", "No picture: " & ex.GetType().Name & ": " & ex.Message)
            Catch
            End Try
        End Try
    End Sub

    ' ------------------------------------------------------------ stand-in printer

    ''' <summary>
    ''' A printer that takes anything: listens on this PC, writes each job it is sent to its own file, and
    ''' adds a line "JOB number bytes fingerprint" to the output file. Runs until the stop file appears.
    ''' fakeprinter &lt;db, unused&gt; &lt;output file&gt; &lt;port&gt; &lt;folder for the jobs&gt; &lt;stop file&gt;
    ''' </summary>
    Public Sub FakePrinter(outPath As String, port As Integer, folder As String, stopFile As String)
        Directory.CreateDirectory(folder)
        Dim listener As New TcpListener(IPAddress.Loopback, port)
        listener.Start()
        File.AppendAllText(outPath, "LISTENING " & port.ToString() & Environment.NewLine)
        Dim count As Integer = 0
        Do While Not File.Exists(stopFile)
            If Not listener.Pending() Then
                Thread.Sleep(50)
                Continue Do
            End If
            Using client As TcpClient = listener.AcceptTcpClient()
                client.ReceiveTimeout = 60000
                Using buffer As New MemoryStream()
                    Try
                        Dim chunk(65535) As Byte
                        Dim stream As NetworkStream = client.GetStream()
                        Do
                            Dim n As Integer = stream.Read(chunk, 0, chunk.Length)
                            If n <= 0 Then Exit Do
                            buffer.Write(chunk, 0, n)
                        Loop
                    Catch ex As Exception
                        File.AppendAllText(outPath, "BROKEN after " & buffer.Length.ToString() & " bytes: " & ex.Message & Environment.NewLine)
                        Continue Do
                    End Try
                    count += 1
                    Dim bytes As Byte() = buffer.ToArray()
                    File.WriteAllBytes(Path.Combine(folder, "job-" & count.ToString("0000") & ".bin"), bytes)
                    File.AppendAllText(outPath, "JOB " & count.ToString() & " " & bytes.Length.ToString() & " " & Sha(bytes) & Environment.NewLine)
                End Using
            End Using
        Loop
        listener.Stop()
        File.AppendAllText(outPath, "STOPPED after " & count.ToString() & " jobs" & Environment.NewLine)
    End Sub

    ' ------------------------------------------------------------ answering the prompt

    Private Const PromptTitle As String = "PrintBill - billing number needed"

    <DllImport("user32.dll", CharSet:=CharSet.Unicode)>
    Private Function GetWindowText(window As IntPtr, text As System.Text.StringBuilder, max As Integer) As Integer
    End Function

    ''' <summary>The caption of a window on screen, as Windows keeps it (asking this never waits on the window's program).</summary>
    Private Function CaptionOf(window As IntPtr) As String
        Dim text As New System.Text.StringBuilder(256)
        GetWindowText(window, text, text.Capacity)
        Return text.ToString()
    End Function

    ''' <summary>
    ''' The billing prompt that is on screen. It is looked for among all windows on screen by its caption, whatever
    ''' window it belongs to (a prompt that comes up while a message is showing belongs to that message's window).
    ''' </summary>
    Private Function FindPrompt(timeoutMs As Integer) As AutomationElement
        Dim clock As Stopwatch = Stopwatch.StartNew()
        Do
            Dim handle As IntPtr = IntPtr.Zero
            EnumWindows(Function(window As IntPtr, lParam As IntPtr) As Boolean
                            If IsWindowVisible(window) AndAlso CaptionOf(window) = PromptTitle Then
                                handle = window
                                Return False
                            End If
                            Return True
                        End Function, IntPtr.Zero)
            If handle <> IntPtr.Zero Then
                Try
                    Return AutomationElement.FromHandle(handle)
                Catch
                    ' Gone again in this instant: look once more.
                End Try
            End If
            Thread.Sleep(200)
        Loop While clock.ElapsedMilliseconds < timeoutMs
        Return Nothing
    End Function

    <DllImport("user32.dll")>
    Private Function SetCursorPos(x As Integer, y As Integer) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Sub mouse_event(flags As UInteger, dx As UInteger, dy As UInteger, data As UInteger, extra As UIntPtr)
    End Sub

    ''' <summary>Clicks the middle of something on screen with the mouse, as a person does.</summary>
    Private Sub ClickWithMouse(target As AutomationElement)
        Dim where As System.Windows.Rect = target.Current.BoundingRectangle
        SetCursorPos(CInt(where.X + where.Width / 2), CInt(where.Y + where.Height / 2))
        Thread.Sleep(150)
        mouse_event(2UI, 0UI, 0UI, 0UI, UIntPtr.Zero)
        Thread.Sleep(60)
        mouse_event(4UI, 0UI, 0UI, 0UI, UIntPtr.Zero)
    End Sub

    Private Function ById(window As AutomationElement, id As String) As AutomationElement
        Dim found As AutomationElement = window.FindFirst(TreeScope.Descendants, New PropertyCondition(AutomationElement.AutomationIdProperty, id))
        If found IsNot Nothing Then Return found
        ' Versions up to 1.7.35 gave their controls no names; their two buttons are found by what they say.
        Dim caption As String = If(id = "cancel", "Cancel print", If(id = "print", "Print", Nothing))
        If caption Is Nothing Then Return Nothing
        Return window.FindFirst(TreeScope.Descendants, New AndCondition(New PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button),
                                                                         New PropertyCondition(AutomationElement.NameProperty, caption)))
    End Function

    <DllImport("user32.dll", CharSet:=CharSet.Unicode, EntryPoint:="SendMessageW")>
    Private Function SendMessage(window As IntPtr, message As UInteger, wParam As IntPtr, lParam As String) As IntPtr
    End Function

    <DllImport("user32.dll")>
    Private Function PostMessage(window As IntPtr, message As UInteger, wParam As IntPtr, lParam As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll", CharSet:=CharSet.Unicode, EntryPoint:="SendMessageW")>
    Private Function SendMessageGetText(window As IntPtr, message As UInteger, wParam As IntPtr, text As System.Text.StringBuilder) As IntPtr
    End Function

    Private Const WmSetText As UInteger = &HC
    Private Const WmGetText As UInteger = &HD
    Private Const WmCommand As UInteger = &H111
    Private Const OwnerOfWindow As UInteger = 4
    Private Const AnswerYes As Integer = 6
    Private Const AnswerNo As Integer = 7

    Private Delegate Function EachWindow(window As IntPtr, lParam As IntPtr) As Boolean

    <DllImport("user32.dll")>
    Private Function EnumWindows(callback As EachWindow, lParam As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Function GetWindowThreadProcessId(window As IntPtr, ByRef processId As Integer) As Integer
    End Function

    <DllImport("user32.dll", CharSet:=CharSet.Unicode)>
    Private Function GetClassName(window As IntPtr, name As System.Text.StringBuilder, max As Integer) As Integer
    End Function

    <DllImport("user32.dll")>
    Private Function IsWindowVisible(window As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Function IsWindow(window As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll")>
    Private Function GetDlgItem(dialog As IntPtr, id As Integer) As IntPtr
    End Function

    <DllImport("user32.dll")>
    Private Function GetWindow(window As IntPtr, relation As UInteger) As IntPtr
    End Function

    ''' <summary>The windows a program has on screen (top level, visible).</summary>
    Private Function TopWindowsOf(processId As Integer) As List(Of IntPtr)
        Dim found As New List(Of IntPtr)()
        EnumWindows(Function(window As IntPtr, lParam As IntPtr) As Boolean
                        Dim owner As Integer = 0
                        GetWindowThreadProcessId(window, owner)
                        If owner = processId AndAlso IsWindowVisible(window) Then found.Add(window)
                        Return True
                    End Function, IntPtr.Zero)
        Return found
    End Function

    Private Function ClassOf(window As IntPtr) As String
        Dim name As New System.Text.StringBuilder(128)
        GetClassName(window, name, name.Capacity)
        Return name.ToString()
    End Function

    ''' <summary>The message boxes (questions, notices) a program has on screen.</summary>
    Private Function QuestionBoxes(processId As Integer) As List(Of IntPtr)
        Return TopWindowsOf(processId).Where(Function(w) ClassOf(w) = "#32770").ToList()
    End Function
    Private Const BmClick As UInteger = &HF5

    Private Function WindowOf(element As AutomationElement) As IntPtr
        Try
            Return New IntPtr(element.Current.NativeWindowHandle)
        Catch
            Return IntPtr.Zero
        End Try
    End Function

    ''' <summary>What a box in another program holds (asked of the box itself; its caption alone would not say).</summary>
    Private Function TextOf(window As IntPtr) As String
        Dim text As New System.Text.StringBuilder(512)
        SendMessageGetText(window, WmGetText, New IntPtr(text.Capacity), text)
        Return text.ToString()
    End Function

    ''' <summary>Presses a button without waiting for what it opens (a button that opens a question would otherwise never return).</summary>
    Private Sub Press(button As AutomationElement)
        Dim pressed As Boolean = False
        Dim presser As New Thread(Sub()
                                      Try
                                          DirectCast(button.GetCurrentPattern(InvokePattern.Pattern), InvokePattern).Invoke()
                                          pressed = True
                                      Catch
                                      End Try
                                  End Sub)
        presser.IsBackground = True
        presser.Start()
        If presser.Join(1500) AndAlso Not pressed Then
            ' Windows would not press it that way: click it as the mouse would.
            Dim window As IntPtr = WindowOf(button)
            If window <> IntPtr.Zero Then PostMessage(window, BmClick, IntPtr.Zero, IntPtr.Zero)
        End If
    End Sub

    ''' <summary>Types into a box, and makes sure the text is there afterwards.</summary>
    Private Sub TypeInto(box As AutomationElement, text As String)
        Dim window As IntPtr = WindowOf(box)
        Try
            Dim pattern As Object = Nothing
            If box.TryGetCurrentPattern(ValuePattern.Pattern, pattern) Then DirectCast(pattern, ValuePattern).SetValue(text)
        Catch
        End Try
        If window <> IntPtr.Zero AndAlso TextOf(window) <> text Then SendMessage(window, WmSetText, IntPtr.Zero, text)
        If window <> IntPtr.Zero AndAlso TextOf(window) <> text Then Throw New InvalidOperationException("the box would not take the text (it shows """ & TextOf(window) & """)")
    End Sub

    ''' <summary>Chooses an option button.</summary>
    Private Sub Choose(choice As AutomationElement)
        Try
            Dim selectable As Object = Nothing
            If choice.TryGetCurrentPattern(SelectionItemPattern.Pattern, selectable) Then
                DirectCast(selectable, SelectionItemPattern).Select()
                If DirectCast(selectable, SelectionItemPattern).Current.IsSelected Then Return
            End If
        Catch
        End Try
        Dim window As IntPtr = WindowOf(choice)
        If window = IntPtr.Zero Then Throw New InvalidOperationException("the option could not be chosen")
        PostMessage(window, BmClick, IntPtr.Zero, IntPtr.Zero)
        Thread.Sleep(300)
    End Sub

    <DllImport("user32.dll")>
    Private Function EnumChildWindows(parent As IntPtr, callback As EachWindow, lParam As IntPtr) As Boolean
    End Function

    <DllImport("user32.dll", EntryPoint:="SendMessageW")>
    Private Function SendMessagePlain(window As IntPtr, message As UInteger, wParam As IntPtr, lParam As IntPtr) As IntPtr
    End Function

    <DllImport("user32.dll")>
    Private Function IsWindowEnabled(window As IntPtr) As Boolean
    End Function

    ''' <summary>The billing prompt that is on screen, as a plain window (no accessibility involved); zero when none came.</summary>
    Private Function FindPromptWindow(timeoutMs As Integer) As IntPtr
        Dim clock As Stopwatch = Stopwatch.StartNew()
        Do
            Dim handle As IntPtr = IntPtr.Zero
            EnumWindows(Function(window As IntPtr, lParam As IntPtr) As Boolean
                            If IsWindowVisible(window) AndAlso CaptionOf(window) = PromptTitle Then
                                handle = window
                                Return False
                            End If
                            Return True
                        End Function, IntPtr.Zero)
            If handle <> IntPtr.Zero Then Return handle
            Thread.Sleep(200)
        Loop While clock.ElapsedMilliseconds < timeoutMs
        Return IntPtr.Zero
    End Function

    ''' <summary>
    ''' Fills in the billing prompt of the running PrintBill and presses Print, with plain Windows messages only:
    ''' nothing here goes through UI Automation or any other accessibility route. Used where what PrintBill itself
    ''' keeps hold of is measured, because Windows keeps a window that was looked at through accessibility alive
    ''' for a while on behalf of whoever looked (a screen reader, or the other way of answering used by the checks).
    ''' answerplain &lt;db, unused&gt; &lt;output file&gt; &lt;billing number&gt; &lt;bw|color&gt; &lt;seconds to wait for the prompt&gt;
    ''' Writes "DONE print | prompt closed", or "FAILED reason".
    ''' </summary>
    Public Sub AnswerPlain(outPath As String, billing As String, kind As String, waitSeconds As Integer)
        Try
            Dim prompt As IntPtr = FindPromptWindow(waitSeconds * 1000)
            If prompt = IntPtr.Zero Then
                File.WriteAllText(outPath, "FAILED no billing prompt appeared within " & waitSeconds.ToString() & " seconds")
                Return
            End If
            Dim wanted As String = If(kind = "color", "&Color", "Black && &White")
            Dim box As IntPtr = IntPtr.Zero
            Dim choice As IntPtr = IntPtr.Zero
            Dim print As IntPtr = IntPtr.Zero
            ' The window exists a moment before everything in it does.
            Dim ready As Stopwatch = Stopwatch.StartNew()
            Do
                Dim parts As New List(Of IntPtr)()
                EnumChildWindows(prompt, Function(window As IntPtr, lParam As IntPtr) As Boolean
                                             parts.Add(window)
                                             Return True
                                         End Function, IntPtr.Zero)
                ' The billing number box is a combo box; the part of it that is typed into is a plain Windows edit box
                ' (the box for the pages is one of Windows Forms' own).
                box = parts.FirstOrDefault(Function(w) ClassOf(w) = "Edit")
                choice = parts.FirstOrDefault(Function(w) TextOf(w).StartsWith(wanted, StringComparison.Ordinal))
                print = parts.FirstOrDefault(Function(w) TextOf(w) = "Print")
                If box <> IntPtr.Zero AndAlso choice <> IntPtr.Zero AndAlso print <> IntPtr.Zero AndAlso IsWindowEnabled(print) Then Exit Do
                Thread.Sleep(150)
            Loop While ready.ElapsedMilliseconds < 15000
            If box = IntPtr.Zero OrElse choice = IntPtr.Zero OrElse print = IntPtr.Zero Then
                File.WriteAllText(outPath, "FAILED the prompt's parts were not found (box " & (box <> IntPtr.Zero).ToString() & ", choice " & (choice <> IntPtr.Zero).ToString() & ", Print " & (print <> IntPtr.Zero).ToString() & ")")
                Return
            End If
            SendMessage(box, WmSetText, IntPtr.Zero, billing)
            SendMessagePlain(choice, BmClick, IntPtr.Zero, IntPtr.Zero)
            SendMessagePlain(print, BmClick, IntPtr.Zero, IntPtr.Zero)
            Dim closing As Stopwatch = Stopwatch.StartNew()
            Do While IsWindow(prompt) AndAlso closing.ElapsedMilliseconds < 60000
                Thread.Sleep(100)
            Loop
            File.WriteAllText(outPath, "DONE print | " & If(IsWindow(prompt), "prompt still open", "prompt closed"))
        Catch ex As Exception
            File.WriteAllText(outPath, "FAILED " & ex.GetType().Name & ": " & ex.Message)
        End Try
    End Sub

    ''' <summary>
    ''' Does what a person does at the billing prompt of the running PrintBill.
    ''' answer &lt;db, unused&gt; &lt;output file&gt; &lt;billing number&gt; &lt;bw|color|none&gt; &lt;print|cancel|tryagain|look&gt; &lt;seconds to wait for the prompt&gt;
    ''' Writes "DONE ..." with what the prompt said, or "FAILED reason".
    ''' </summary>
    Public Sub Answer(outPath As String, billing As String, kind As String, action As String, waitSeconds As Integer)
        ' "cancel-mouse", "cancelno-esc", "cancel-x": the same, but pressed with the mouse, the Esc key or the X in the corner.
        Dim how As String = ""
        If action.Contains("-") Then
            how = action.Substring(action.IndexOf("-"c) + 1)
            action = action.Substring(0, action.IndexOf("-"c))
        End If
        Try
            Dim window As AutomationElement = FindPrompt(waitSeconds * 1000)
            If window Is Nothing Then
                File.WriteAllText(outPath, "FAILED no billing prompt appeared within " & waitSeconds.ToString() & " seconds")
                Return
            End If
            Dim statusText As Func(Of String) = Function()
                                                    Try
                                                        Dim status As AutomationElement = ById(window, "status")
                                                        Return If(status Is Nothing, "", status.Current.Name)
                                                    Catch
                                                        Return ""
                                                    End Try
                                                End Function
            If action = "look" Then
                File.WriteAllText(outPath, "DONE look | status: " & statusText())
                Return
            End If
            ' The window exists a moment before its buttons can be used.
            Dim ready As Stopwatch = Stopwatch.StartNew()
            Do
                Try
                    Dim probe As AutomationElement = ById(window, "print")
                    If probe IsNot Nothing AndAlso probe.Current.IsEnabled Then Exit Do
                Catch
                End Try
                Thread.Sleep(200)
            Loop While ready.ElapsedMilliseconds < 8000

            If action = "print" Then
                Dim box As AutomationElement = ById(window, "billing")
                If box Is Nothing Then Throw New InvalidOperationException("the billing number box was not found")
                ' "-" leaves the box empty.
                TypeInto(box, If(billing = "-", "", billing))
                If kind <> "none" Then
                    Dim choice As AutomationElement = ById(window, If(kind = "color", "color", "blackwhite"))
                    If choice Is Nothing Then Throw New InvalidOperationException("the " & kind & " choice was not found")
                    Choose(choice)
                End If
            End If

            Dim buttonId As String = If(action.StartsWith("cancel"), "cancel", "print")
            Dim button As AutomationElement = ById(window, buttonId)
            If button Is Nothing Then Throw New InvalidOperationException("the " & buttonId & " button was not found")
            ' What the prompt said before the button was pressed: only something new counts as its answer.
            Dim saidBefore As String = statusText()
            ' The prompt's window and program, noted while it is certainly there.
            Dim promptHandle As IntPtr = WindowOf(window)
            Dim processId As Integer = window.Current.ProcessId
            Select Case how
                Case "mouse"
                    ' The button is clicked with the mouse.
                    ClickWithMouse(button)
                Case "esc"
                    ' The Esc key, typed into the billing number box.
                    Dim typedInto As IntPtr = WindowOf(ById(window, "billing"))
                    PostMessage(typedInto, &H100UI, New IntPtr(&H1B), New IntPtr(&H10001))
                    PostMessage(typedInto, &H101UI, New IntPtr(&H1B), New IntPtr(&HC0010001))
                Case "x"
                    ' The X in the corner of the prompt.
                    PostMessage(promptHandle, &H112UI, New IntPtr(&HF060), IntPtr.Zero)
                Case Else
                    Press(button)
            End Select

            If action = "cancel" OrElse action = "cancelno" Then
                ' "Cancel this print?" - answered Yes (cancel) or No (cancelno).
                ' The question is a Windows message box that belongs to the prompt; it is found and answered through Windows itself.
                Dim clock As Stopwatch = Stopwatch.StartNew()
                Dim box As IntPtr = IntPtr.Zero
                Do
                    box = QuestionBoxes(processId).FirstOrDefault(Function(w) GetWindow(w, OwnerOfWindow) = promptHandle)
                    If box <> IntPtr.Zero Then Exit Do
                    If Not IsWindow(promptHandle) Then
                        ' The prompt has gone, and no question was ever on screen.
                        File.WriteAllText(outPath, "DONE " & action & " | prompt closed without asking")
                        Return
                    End If
                    Thread.Sleep(200)
                Loop While clock.ElapsedMilliseconds < 15000
                If box = IntPtr.Zero Then
                    Throw New InvalidOperationException("the question ""Cancel this print?"" did not appear; that program has on screen: " &
                        String.Join("; ", TopWindowsOf(processId).Select(Function(w) ClassOf(w) & " """ & TextOf(w) & """")))
                End If
                Dim answerId As Integer = If(action = "cancel", AnswerYes, AnswerNo)
                PostMessage(box, WmCommand, New IntPtr(answerId), GetDlgItem(box, answerId))
                If action = "cancelno" Then
                    ' The question has to go and the prompt has to be there still.
                    Thread.Sleep(1500)
                    Dim questionOpen As Boolean = QuestionBoxes(processId).Any(Function(w) GetWindow(w, OwnerOfWindow) = promptHandle)
                    File.WriteAllText(outPath, "DONE cancelno | " & If(Not IsWindow(promptHandle), "prompt closed", If(questionOpen, "question still open", "prompt still open")))
                    Return
                End If
            End If

            ' Give the prompt a moment, then say what it shows (it is gone when the job went through).
            Dim waited As Stopwatch = Stopwatch.StartNew()
            Dim gone As Boolean = False
            Dim said As String = ""
            Do
                Thread.Sleep(250)
                If Not IsWindow(promptHandle) Then
                    gone = True
                    Exit Do
                End If
                Dim now As String = statusText()
                If now.Length > 0 Then said = now
                ' A problem is shown on the prompt and it stays open.
                If said.Length > 0 AndAlso said <> saidBefore AndAlso Not said.StartsWith("Sending", StringComparison.OrdinalIgnoreCase) Then Exit Do
            Loop While waited.ElapsedMilliseconds < 60000
            File.WriteAllText(outPath, "DONE " & action & " | " & If(gone, "prompt closed", "prompt still open") & " | status: " & said)
        Catch ex As Exception
            File.WriteAllText(outPath, "FAILED " & ex.GetType().Name & ": " & ex.Message)
        End Try
    End Sub

    ' ------------------------------------------------------------ long run

    ''' <summary>
    ''' A long run through the parts of PrintBill that take a job from Windows, hold it, send it to the printer
    ''' and log it, on this machine's real .NET: many jobs of many sizes, some broken off half-way, some empty.
    ''' Every job has to be accounted for, and the program must not be holding on to more at the end than at
    ''' the start. soak &lt;db, unused&gt; &lt;output file&gt; &lt;number of jobs&gt;
    ''' </summary>
    Public Sub Soak(outPath As String, jobs As Integer)
        Dim lines As New List(Of String)()
        Dim root As String = Path.Combine(Path.GetTempPath(), "printbill-soak-" & Guid.NewGuid().ToString("N").Substring(0, 10))
        Try
            Directory.CreateDirectory(root)
            Dim queue As New HoldQueue(Path.Combine(root, "hold"))
            Dim printed As New Dictionary(Of String, Integer)()
            Dim printerGate As New Object()
            Dim printer As New TcpListener(IPAddress.Loopback, 0)
            printer.Start()
            Dim printerPort As Integer = DirectCast(printer.LocalEndpoint, IPEndPoint).Port
            Dim stopping As Boolean = False
            Dim printerThread As New Thread(
                Sub()
                    Do While Not stopping
                        Try
                            If Not printer.Pending() Then
                                Thread.Sleep(5)
                                Continue Do
                            End If
                            Using client As TcpClient = printer.AcceptTcpClient()
                                Using buffer As New MemoryStream()
                                    Dim chunk(65535) As Byte
                                    Dim stream As NetworkStream = client.GetStream()
                                    Do
                                        Dim n As Integer = stream.Read(chunk, 0, chunk.Length)
                                        If n <= 0 Then Exit Do
                                        buffer.Write(chunk, 0, n)
                                    Loop
                                    Dim key As String = buffer.Length.ToString() & ":" & Sha(buffer.ToArray())
                                    SyncLock printerGate
                                        Dim seen As Integer = 0
                                        printed.TryGetValue(key, seen)
                                        printed(key) = seen + 1
                                    End SyncLock
                                End Using
                            End Using
                        Catch
                        End Try
                    Loop
                End Sub)
            printerThread.IsBackground = True
            printerThread.Start()

            Dim arrivals As New Concurrent.BlockingCollection(Of HeldJob)()
            Dim dropped As Integer = 0
            Dim droppedGate As New AutoResetEvent(False)
            Dim unexpected As Integer = 0
            ' The next held job of exactly this size; anything else that turns up is counted and cleared away.
            Dim takeJob As Func(Of Long, Integer, HeldJob) =
                Function(size As Long, timeoutMs As Integer) As HeldJob
                    Dim waited As Stopwatch = Stopwatch.StartNew()
                    Do
                        Dim job As HeldJob = Nothing
                        If Not arrivals.TryTake(job, Math.Max(1, timeoutMs - CInt(waited.ElapsedMilliseconds))) Then Return Nothing
                        If job.Bytes = size Then Return job
                        unexpected += 1
                        queue.Remove(job)
                    Loop While waited.ElapsedMilliseconds < timeoutMs
                    Return Nothing
                End Function
            Using store As New Store(Path.Combine(root, "soak.db"))
                Using listener As New PortListener(0, queue)
                    listener.IdleTimeoutMs = 1500
                    AddHandler listener.JobReceived, Sub(job As HeldJob) arrivals.Add(job)
                    AddHandler listener.ReceiveFailed, Sub(message As String)
                                                           Interlocked.Increment(dropped)
                                                           droppedGate.Set()
                                                       End Sub
                    listener.Start()
                    Dim port As Integer = listener.ActualPort
                    Dim random As New Random(4711)
                    Dim me_ As Process = Process.GetCurrentProcess()
                    Dim good As Integer = 0, wrong As Integer = 0, brokenOff As Integer = 0, empty As Integer = 0, halfHeld As Integer = 0
                    Dim handlesStart As Integer = 0, threadsStart As Integer = 0
                    Dim memoryStart As Long = 0
                    Dim clock As Stopwatch = Stopwatch.StartNew()
                    Dim problems As New List(Of String)()
                    For i As Integer = 1 To jobs
                        If i = 31 Then
                            ' Measured after a warm-up, so one-off start-up costs are not counted as growth.
                            GC.Collect()
                            GC.WaitForPendingFinalizers()
                            GC.Collect()
                            me_.Refresh()
                            handlesStart = me_.HandleCount
                            threadsStart = me_.Threads.Count
                            memoryStart = me_.PrivateMemorySize64
                        End If
                        If i Mod 17 = 0 Then
                            ' Somebody connects and says nothing.
                            Using c As New TcpClient()
                                c.Connect(IPAddress.Loopback, port)
                            End Using
                            empty += 1
                            Continue For
                        End If
                        Dim size As Integer = If(i Mod 60 = 0, 6 * 1024 * 1024, If(i Mod 7 = 0, random.Next(200000, 1500000), random.Next(60, 70000)))
                        Dim data(size - 1) As Byte
                        random.NextBytes(data)
                        If i Mod 11 = 0 Then
                            ' A job that breaks off half-way (the connection is reset, as when Windows gives up on it):
                            ' it must be dropped and reported, never held as if it were whole.
                            Dim before As Integer = dropped
                            Dim half As Integer = Math.Max(1, size \ 2)
                            ' Closed without saying goodbye, so the other end sees the connection reset. (Closing a
                            ' TcpClient or its stream says goodbye first, which looks like the end of a whole job.)
                            Using s As New Socket(AddressFamily.InterNetwork, SocketType.Stream, ProtocolType.Tcp)
                                s.Connect(IPAddress.Loopback, port)
                                s.Send(data, 0, half, SocketFlags.None)
                                Thread.Sleep(150)
                                s.LingerState = New LingerOption(True, 0)
                                s.Close()
                            End Using
                            brokenOff += 1
                            If droppedGate.WaitOne(8000) AndAlso dropped = before + 1 Then Continue For
                            ' Not reported: was it held as a job instead?
                            Dim kept As HeldJob = takeJob(half, 3000)
                            If kept IsNot Nothing Then
                                halfHeld += 1
                                queue.Remove(kept)
                            Else
                                problems.Add("job " & i.ToString() & ": a broken-off job was neither reported nor held")
                            End If
                            Continue For
                        End If

                        Using c As New TcpClient()
                            c.Connect(IPAddress.Loopback, port)
                            c.GetStream().Write(data, 0, data.Length)
                        End Using
                        Dim job As HeldJob = takeJob(size, 60000)
                        If job Is Nothing Then
                            wrong += 1
                            problems.Add("job " & i.ToString() & " (" & size.ToString() & " bytes) never arrived")
                            Continue For
                        End If
                        Dim key As String = size.ToString() & ":" & Sha(data)
                        If Not File.ReadAllBytes(job.DataPath).SequenceEqual(data) Then
                            wrong += 1
                            problems.Add("job " & i.ToString() & " was held with other bytes than were sent")
                            Continue For
                        End If
                        Forwarder.SendToIp("127.0.0.1", printerPort, job.DataPath, Nothing)
                        Dim reached As Boolean = False
                        For attempt As Integer = 1 To 200
                            SyncLock printerGate
                                reached = printed.ContainsKey(key)
                            End SyncLock
                            If reached Then Exit For
                            Thread.Sleep(10)
                        Next
                        If Not reached Then
                            wrong += 1
                            problems.Add("job " & i.ToString() & " did not reach the printer unchanged")
                            Continue For
                        End If
                        queue.Remove(job)
                        store.AddJob(New JobRecord() With {.PrintedAt = DateTime.Now, .UserName = "soak", .Computer = "SOAK", .Printer = "stand-in", .Document = "Job " & i.ToString(),
                                                           .BillingNumber = (1000 + i Mod 9).ToString(), .Pages = 1 + i Mod 40, .IsColor = i Mod 2 = 0, .PricePerPage = 0.1D,
                                                           .Total = Pricing.Total(1 + i Mod 40, 0.1D)})
                        good += 1
                    Next
                    clock.Stop()
                    GC.Collect()
                    GC.WaitForPendingFinalizers()
                    GC.Collect()
                    me_.Refresh()
                    Dim leftOver As Integer = Directory.GetFiles(queue.Folder).Length
                    Dim logged As Integer = store.GetJobs(Nothing, Nothing, "").Count
                    Dim printedTotal As Integer
                    SyncLock printerGate
                        printedTotal = printed.Values.Sum()
                    End SyncLock
                    lines.Add("SOAK jobs=" & jobs.ToString() & " good=" & good.ToString() & " wrong=" & wrong.ToString() & " brokenoff=" & brokenOff.ToString() &
                              " reported=" & dropped.ToString() & " heldhalf=" & halfHeld.ToString() & " unexpected=" & unexpected.ToString() & " empty=" & empty.ToString() & " printed=" & printedTotal.ToString() & " logged=" & logged.ToString() &
                              " leftinhold=" & leftOver.ToString() & " seconds=" & CInt(clock.Elapsed.TotalSeconds).ToString())
                    lines.Add("GROWTH handles=" & (me_.HandleCount - handlesStart).ToString() & " (" & handlesStart.ToString() & " to " & me_.HandleCount.ToString() & ")" &
                              " threads=" & (me_.Threads.Count - threadsStart).ToString() & " (" & threadsStart.ToString() & " to " & me_.Threads.Count.ToString() & ")" &
                              " memoryMB=" & ((me_.PrivateMemorySize64 - memoryStart) \ (1024 * 1024)).ToString() &
                              " (" & (memoryStart \ (1024 * 1024)).ToString() & " to " & (me_.PrivateMemorySize64 \ (1024 * 1024)).ToString() & ")")
                    For Each problem In problems.Take(10)
                        lines.Add("PROBLEM " & problem)
                    Next
                End Using
            End Using
            stopping = True
            printer.Stop()
        Catch ex As Exception
            lines.Add("FAILED " & ex.GetType().Name & ": " & ex.Message)
        Finally
            Try
                Directory.Delete(root, True)
            Catch
            End Try
        End Try
        File.WriteAllLines(outPath, lines)
    End Sub
End Module
