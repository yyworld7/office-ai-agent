' ShareRibbon\Controls\Services\VbaAutoRepairService.vb
' VBA 自动修复服务：VBA 运行失败后自动收集运行日志与错误，交给共享 AI 请求层（AiGateway）
' 修复代码，再重跑；每批默认修复 5 次，整批失败后弹窗询问用户是否继续下一批，
' 直到代码正常运行或用户选择停止。只做编排：单次执行回调由调用方提供（宿主 COM 细节
' 不进本文件），AI 请求统一走 AiGateway，不在宿主 Executor 内另建模型客户端。

Imports System.Diagnostics
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Windows.Forms
Imports Newtonsoft.Json.Linq

''' <summary>
''' 单次 VBA 执行的结构化结果：供自动修复循环读取，不直接面向用户。
''' </summary>
Public Class VbaExecutionAttempt
    ''' <summary>本次执行的代码（修复循环中每轮可能不同）。</summary>
    Public Property Code As String = ""

    ''' <summary>代码已执行且未抛异常。注意「找不到可执行过程」算失败（带 WarningMessage），修复循环会当错误处理。</summary>
    Public Property Success As Boolean = False

    ''' <summary>用户在预览/安全确认中拒绝执行，或被安全门拦截：循环应立即停止，不再修复。</summary>
    Public Property Cancelled As Boolean = False

    ''' <summary>执行失败的错误信息（COM 异常消息等），成功时为空。</summary>
    Public Property ErrorMessage As String = ""

    ''' <summary>执行了但有警告（例如找不到可执行过程）；修复循环把警告当可修复错误。</summary>
    Public Property WarningMessage As String = ""

    ''' <summary>环境问题（取不到 VBA 工程，通常是信任中心未放行）：改代码修不好，修复循环直接停止。</summary>
    Public Property VbProjectUnavailable As Boolean = False

    ''' <summary>本次执行耗时（毫秒），进运行日志。</summary>
    Public Property DurationMs As Long = 0
End Class

''' <summary>
''' 自动修复循环的整体结果：终态、最终代码、尝试/修复次数与完整运行日志。
''' </summary>
Public Class VbaAutoRepairResult
    Public Property Success As Boolean = False
    Public Property Cancelled As Boolean = False
    Public Property FinalCode As String = ""
    Public Property Attempts As Integer = 0
    Public Property Repairs As Integer = 0
    Public Property LastErrorMessage As String = ""
    Public Property Transcript As String = ""
End Class

''' <summary>
''' VBA 自动修复循环。
''' 节奏：执行失败 → 收集错误与日志 → LLM 修复 → 重跑；每批默认 5 次修复，
''' 超过 5 次仍失败则弹窗让用户选择「继续再修 5 次」或「停止」，用户可反复选择继续。
''' 同一 Office 进程同一时刻只允许一个修复循环，避免两轮循环互踩同一个 VBA 工程。
''' </summary>
Public NotInheritable Class VbaAutoRepairService

    ''' <summary>每批自动修复次数（超过后询问用户是否再来一批）。</summary>
    Public Const RepairBatchSize As Integer = 5

    Private Shared _repairInProgress As Boolean = False

    Private Sub New()
    End Sub

    Public Shared ReadOnly Property RepairInProgress As Boolean
        Get
            Return _repairInProgress
        End Get
    End Property

    ''' <summary>占用修复通道；False 表示已有修复循环在跑。</summary>
    Private Shared Function TryBeginRepair() As Boolean
        If _repairInProgress Then Return False
        _repairInProgress = True
        Return True
    End Function

    Private Shared Sub EndRepair()
        _repairInProgress = False
    End Sub

    ''' <summary>
    ''' 执行并自动修复。executeOnce 必须由调用方保证在宿主 UI 线程上执行 COM；
    ''' 本函数的 Await 续体也回到调用方线程（WinForms SynchronizationContext），
    ''' 因此循环内的弹窗与状态栏更新都在 UI 线程上。
    ''' </summary>
    Public Shared Async Function ExecuteWithAutoRepairAsync(
            initialCode As String,
            executeOnce As Func(Of String, VbaExecutionAttempt),
            appTypeName As String) As Task(Of VbaAutoRepairResult)

        Dim result As New VbaAutoRepairResult()
        result.FinalCode = If(initialCode, "")

        If executeOnce Is Nothing Then
            result.LastErrorMessage = "未提供 VBA 执行回调"
            Return result
        End If

        Dim currentCode As String = If(initialCode, "")
        Dim transcript As New StringBuilder()
        Dim errorHistory As New List(Of String)()

        ' 进程内同时只允许一个修复循环；抢不到的这一次只执行一次，走旧的单发路径。
        If Not TryBeginRepair() Then
            Dim attempt = executeOnce(currentCode)
            result.Attempts = 1
            result.Cancelled = attempt.Cancelled
            result.Success = attempt.Success AndAlso String.IsNullOrEmpty(attempt.WarningMessage)
            result.LastErrorMessage = If(Not String.IsNullOrEmpty(attempt.ErrorMessage),
                                          attempt.ErrorMessage,
                                          If(Not String.IsNullOrEmpty(attempt.WarningMessage),
                                             attempt.WarningMessage,
                                             "另一个 VBA 自动修复正在进行，本次只执行了一次"))
            transcript.AppendLine("[提示] 已有另一个 VBA 自动修复在进行，本次未启用自动修复，只执行了一次。")
            result.Transcript = transcript.ToString()
            Return result
        End If

        Try
            While True
                Dim attempt = executeOnce(currentCode)
                result.Attempts += 1
                result.FinalCode = currentCode

                If attempt.Cancelled Then
                    result.Cancelled = True
                    result.Success = False
                    result.LastErrorMessage = "用户取消了执行"
                    transcript.AppendLine($"[第 {result.Attempts} 次执行] 用户在预览或确认中取消，自动修复结束。")
                    Return result
                End If

                If attempt.VbProjectUnavailable Then
                    ' 环境问题（信任中心/工程不可用），修复代码无济于事，直接停止
                    result.Success = False
                    result.LastErrorMessage = attempt.ErrorMessage
                    transcript.AppendLine($"[第 {result.Attempts} 次执行] {attempt.ErrorMessage}（环境问题，自动修复结束）")
                    Return result
                End If

                If attempt.Success AndAlso String.IsNullOrEmpty(attempt.WarningMessage) Then
                    result.Success = True
                    result.LastErrorMessage = ""
                    transcript.AppendLine($"[第 {result.Attempts} 次执行] 成功（耗时 {attempt.DurationMs}ms）。")
                    Return result
                End If

                Dim lastError As String = If(Not String.IsNullOrEmpty(attempt.ErrorMessage),
                                             attempt.ErrorMessage,
                                             If(Not String.IsNullOrEmpty(attempt.WarningMessage),
                                                attempt.WarningMessage, "未知错误"))
                result.LastErrorMessage = lastError
                errorHistory.Add(TruncateOneLine(lastError, 600))
                transcript.AppendLine($"—— 第 {result.Attempts} 次运行失败（耗时 {attempt.DurationMs}ms）——")
                transcript.AppendLine(lastError)

                ' 本批修复次数已用完：弹窗让用户选择是否继续下一批
                If (result.Repairs Mod RepairBatchSize) = 0 AndAlso result.Repairs > 0 Then
                    GlobalStatusStrip.ShowWarning($"VBA 自动修复已连续 {RepairBatchSize} 次失败，仍未正常运行")
                    If Not ConfirmContinueWithUser(lastError) Then
                        transcript.AppendLine("[结果] 用户选择停止自动修复。")
                        Return result
                    End If
                End If

                ' 调用共享 AI 请求层修复代码
                result.Repairs += 1
                GlobalStatusStrip.ShowInfo($"正在收集运行日志并调用 AI 修复 VBA 代码（第 {result.Repairs} 次）…")
                transcript.AppendLine($"[第 {result.Repairs} 次修复] 已把代码与运行错误交给 AI 修复。")

                Dim fixedCode = Await RepairCodeAsync(currentCode, errorHistory, appTypeName)
                If String.IsNullOrEmpty(fixedCode) Then
                    transcript.AppendLine("[结果] AI 修复请求失败，自动修复结束。")
                    Return result
                End If

                currentCode = fixedCode
                result.FinalCode = currentCode
                transcript.AppendLine($"[第 {result.Repairs} 次修复] 已生成修复后的代码，准备重新运行。")
            End While
        Finally
            EndRepair()
        End Try

        ' 不可达：While True 内所有路径都已 Return；补一个返回让 BC42105 安静。
        Return result
    End Function

    ''' <summary>超过一批次后的用户确认：继续再修 RepairBatchSize 次，或停止。</summary>
    Private Shared Function ConfirmContinueWithUser(lastError As String) As Boolean
        Dim message = $"VBA 自动修复已连续 {RepairBatchSize} 次失败，代码仍未正常运行。" & vbCrLf & vbCrLf &
                      $"最后一次错误：{TruncateOneLine(lastError, 300)}" & vbCrLf & vbCrLf &
                      $"是否继续再自动修复 {RepairBatchSize} 次？" & vbCrLf &
                      "选择「是」继续；选择「否」停止自动修复并保留当前结果。"
        Dim choice = MessageBox.Show(message,
                                     "VBA 自动修复",
                                     MessageBoxButtons.YesNo,
                                     MessageBoxIcon.Question,
                                     MessageBoxDefaultButton.Button1)
        Return choice = DialogResult.Yes
    End Function

    ''' <summary>把当前代码与全部历史错误交给模型，返回修复后的 VBA 代码；失败返回 Nothing。</summary>
    Private Shared Async Function RepairCodeAsync(
            currentCode As String,
            errorHistory As List(Of String),
            appTypeName As String) As Task(Of String)

        Try
            Dim apiUrl = ConfigSettings.ApiUrl
            Dim apiKey = ConfigSettings.ApiKey
            Dim modelName = ConfigSettings.ModelName

            If String.IsNullOrWhiteSpace(apiUrl) OrElse String.IsNullOrWhiteSpace(apiKey) OrElse
               String.IsNullOrWhiteSpace(modelName) Then
                GlobalStatusStrip.ShowWarning("AI 服务未配置，无法自动修复 VBA 代码")
                Debug.WriteLine("[VbaAutoRepair] AI 服务未配置，跳过修复")
                Return Nothing
            End If

            Dim messages As New JArray()
            messages.Add(New JObject From {
                {"role", "system"},
                {"content", BuildRepairSystemPrompt(appTypeName)}
            })
            messages.Add(New JObject From {
                {"role", "user"},
                {"content", BuildRepairUserPrompt(currentCode, errorHistory)}
            })

            Dim response = Await AiGateway.SendChatAsync(New AiRequestOptions With {
                .ApiUrl = apiUrl,
                .ApiKey = apiKey,
                .ModelName = modelName,
                .Platform = ConfigSettings.platform,
                .ReasoningMode = ConfigSettings.ReasoningMode,
                .Messages = messages,
                .Temperature = 0.2R,
                .MaxTokens = 4096,
                .TimeoutSeconds = 120
            })

            If response Is Nothing OrElse Not response.Success Then
                Dim reason = If(response IsNot Nothing, response.ErrorMessage, "空响应")
                Debug.WriteLine($"[VbaAutoRepair] 修复请求失败: {reason}")
                GlobalStatusStrip.ShowWarning($"VBA 修复请求失败: {reason}")
                Return Nothing
            End If

            Dim fixedCode = ExtractVbaCode(response.Content)
            If String.IsNullOrWhiteSpace(fixedCode) Then
                Debug.WriteLine("[VbaAutoRepair] 无法从模型回复中解析出 VBA 代码")
                GlobalStatusStrip.ShowWarning("无法从 AI 回复中解析出 VBA 代码，自动修复结束")
                Return Nothing
            End If
            Return fixedCode
        Catch ex As Exception
            Debug.WriteLine($"[VbaAutoRepair] 修复出错: {ex.Message}")
            GlobalStatusStrip.ShowWarning($"VBA 自动修复出错: {ex.Message}")
            Return Nothing
        End Try
    End Function

    Private Shared Function BuildRepairSystemPrompt(appTypeName As String) As String
        Dim app = If(String.IsNullOrWhiteSpace(appTypeName), "Office", appTypeName.Trim())
        Return "你是资深 Office VBA 修复专家。用户在 " & app & " 中运行 AI 生成的 VBA 代码失败了。" & vbCrLf &
               "请根据给出的代码、运行日志和错误信息，找出并修复问题，保持原有功能意图不变。" & vbCrLf &
               "要求：" & vbCrLf &
               "1. 只返回修复后的完整 VBA 代码：要么是完整语句（不含 Sub/Function 包装），要么是完整的 Sub/Function 定义，可直接放进 VBA 模块运行。" & vbCrLf &
               "2. 用 ```vba 代码块包裹，代码块外只允许一句简短说明。" & vbCrLf &
               "3. 只使用 " & app & " 的 VBA 对象模型；若代码声明了变量，保持 Option Explicit 兼容的显式声明。" & vbCrLf &
               "4. 如果运行日志显示同一错误反复出现，必须换一种修复思路，不要重复上一次的改法。"
    End Function

    Private Shared Function BuildRepairUserPrompt(currentCode As String, errorHistory As List(Of String)) As String
        Dim sb As New StringBuilder()
        sb.AppendLine("以下 VBA 代码运行失败，请修复：")
        sb.AppendLine("```vba")
        sb.AppendLine(If(currentCode, "").Trim())
        sb.AppendLine("```")
        sb.AppendLine()
        sb.AppendLine("运行日志与错误（按时间顺序）：")
        If errorHistory Is Nothing OrElse errorHistory.Count = 0 Then
            sb.AppendLine("（无历史错误记录）")
        Else
            For i = 0 To errorHistory.Count - 1
                sb.AppendLine($"第 {i + 1} 次运行：{errorHistory(i)}")
            Next
        End If
        sb.AppendLine()
        sb.AppendLine("请返回修复后的完整 VBA 代码。")
        Return sb.ToString()
    End Function

    ''' <summary>
    ''' 从模型回复中提取 VBA 代码：优先取 ```vba/```vb 代码块（取最长者）；
    ''' 没有代码块时，回复本身像 VBA 就原样采用；再不行取第一个 Sub/Function 到最后一个 End Sub/End Function。
    ''' </summary>
    Public Shared Function ExtractVbaCode(response As String) As String
        If String.IsNullOrWhiteSpace(response) Then Return Nothing
        Dim text = response.Trim()

        Dim best As String = Nothing
        Try
            Dim matches = Regex.Matches(text, "```(?<lang>[A-Za-z0-9]*)[ \t]*\r?\n(?<code>.*?)```", RegexOptions.Singleline)
            For Each m As Match In matches
                Dim lang = m.Groups("lang").Value.ToLowerInvariant()
                Dim code = m.Groups("code").Value
                If lang = "" OrElse lang = "vba" OrElse lang = "vb" OrElse lang = "vbnet" OrElse lang = "vbscript" Then
                    If best Is Nothing OrElse code.Length > best.Length Then best = code
                End If
            Next
        Catch ex As Exception
            Debug.WriteLine($"[VbaAutoRepair] 解析代码块失败: {ex.Message}")
        End Try
        If Not String.IsNullOrWhiteSpace(best) Then Return NormalizeExtractedCode(best)

        ' 回复本身就是一个纯代码段
        If Regex.IsMatch(text, "^\s*(Option\s+(Explicit|Compare)|Imports\s+\w+|(Public\s+|Private\s+|Static\s+)*(Sub|Function)\s+\w+)", RegexOptions.IgnoreCase) Then
            Return NormalizeExtractedCode(text)
        End If

        ' 回复是说明文字 + 内嵌完整过程：取第一个过程声明到最后一个 End Sub/End Function
        Dim startMatch = Regex.Match(text, "(?im)^\s*(Public\s+|Private\s+|Friend\s+|Static\s+)*(Sub|Function)\s+\w+")
        If startMatch.Success Then
            Dim endMatches = Regex.Matches(text, "(?im)^\s*End\s+(Sub|Function)\s*$")
            If endMatches.Count > 0 Then
                Dim lastEnd = endMatches(endMatches.Count - 1)
                If lastEnd.Index > startMatch.Index Then
                    Return NormalizeExtractedCode(text.Substring(startMatch.Index, lastEnd.Index + lastEnd.Length - startMatch.Index))
                End If
            End If
        End If

        Return Nothing
    End Function

    Private Shared Function NormalizeExtractedCode(code As String) As String
        Dim trimmed = If(code, "").Trim()
        If trimmed.Length = 0 Then Return Nothing
        Return trimmed
    End Function

    ''' <summary>压成一行并截断，进日志/弹窗用。</summary>
    Private Shared Function TruncateOneLine(text As String, maxLength As Integer) As String
        Dim flat = If(text, "").Replace(vbCr, " ").Replace(vbLf, " ")
        flat = Regex.Replace(flat, "\s+", " ").Trim()
        If flat.Length <= maxLength Then Return flat
        Return flat.Substring(0, maxLength) & "…"
    End Function

End Class
