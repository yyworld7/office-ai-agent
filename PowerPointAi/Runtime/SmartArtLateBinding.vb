' <summary>
' Office 2007 兼容层：SmartArt 相关 COM 访问。
'
' Office 2007 的 Primary Interop Assembly 里没有 SmartArt / SmartArtNode / SmartArtNodes /
' SmartArtLayout / SmartArtLayouts 这些类型（它们是 Office 2010 才加进 PIA 的），因此编译期
' 不能写死强类型引用，否则整包都无法在 Office 2007 上编译。
'
' 这里改成 late binding：按类型名在运行时解析，Office 2010+ 上行为与原来一致，
' Office 2007 上 SmartArt 相关能力自然缺席（Office 2007 的对象模型本身没有这些成员）。
' </summary>
' <remarks>
' 只做「类型识别 + 成员调用」的薄封装，不引入第二套执行链：
' 调用方仍然是 PowerPointAi 的 Runtime 层，COM 对象仍由宿主的 Finally 释放。
' </remarks>
Imports System
Imports System.Reflection
Imports Microsoft.VisualBasic.CompilerServices

Namespace OfficeRuntime

    ''' <summary>
    ''' Office 2007 没有 SmartArt PIA 类型时的 late-binding 辅助。
    ''' </summary>
    Friend NotInheritable Class SmartArtLateBinding

        Public Const SmartArtTypeName As String = "Microsoft.Office.Core.SmartArt"
        Public Const SmartArtNodeTypeName As String = "Microsoft.Office.Core.SmartArtNode"
        Public Const SmartArtNodesTypeName As String = "Microsoft.Office.Core.SmartArtNodes"
        Public Const SmartArtLayoutTypeName As String = "Microsoft.Office.Core.SmartArtLayout"
        Public Const SmartArtLayoutsTypeName As String = "Microsoft.Office.Core.SmartArtLayouts"

        Private Shared _typeCache As New Dictionary(Of String, Type)()

        ''' <summary>
        ''' 取运行时 office 程序集里某个类型的 Type；取不到返回 Nothing。
        ''' </summary>
        Public Shared Function TryResolveType(typeName As String) As Type
            If String.IsNullOrWhiteSpace(typeName) Then Return Nothing
            If _typeCache.ContainsKey(typeName) Then Return _typeCache(typeName)

            Dim resolved As Type = Nothing
            For Each loaded In AppDomain.CurrentDomain.GetAssemblies()
                Try
                    resolved = loaded.GetType(typeName, throwOnError:=False, ignoreCase:=False)
                    If resolved IsNot Nothing Then Exit For
                Catch
                End Try
            Next
            If resolved Is Nothing Then
                ' Office 2007 的 PIA 是 12.0、Office 2013+ 的是 15.0，两套都试。
                Dim officeCandidates As String() = {
                    "office, Version=12.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c",
                    "office, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"}
                For Each fullName In officeCandidates
                    Try
                        Dim officeAssembly = Assembly.Load(fullName)
                        resolved = officeAssembly.GetType(typeName, throwOnError:=False, ignoreCase:=False)
                        If resolved IsNot Nothing Then Exit For
                    Catch
                    End Try
                Next
            End If

            _typeCache(typeName) = resolved
            Return resolved
        End Function

        ''' <summary>
        ''' 某个 COM 值是不是指定类型（按类型名判断，不要求编译期引用该类型）。
        ''' </summary>
        Public Shared Function IsOfType(value As Object, typeName As String) As Boolean
            If value Is Nothing Then Return False
            Dim t = TryResolveType(typeName)
            If t Is Nothing Then Return False
            Return t.IsInstanceOfType(value)
        End Function

        ''' <summary>
        ''' 读取 COM 对象的属性；失败返回 Nothing。
        ''' </summary>
        Public Shared Function GetProperty(target As Object, propertyName As String) As Object
            If target Is Nothing Then Return Nothing
            Try
                ' COM 对象的 GetType() 返回 System.__ComObject，不能直接 InvokeMember；
                ' 用 VB 运行时的 late binding（走 IDispatch），这对 Office 对象模型是正确路径。
                ' LateGet(o, objType, name, args, paramnames, CopyBack)：objType 传 Nothing
                ' 表示运行时推断类型。
                Return LateBinding.LateGet(target, Nothing, propertyName, Nothing, Nothing, Nothing)
            Catch
                Return Nothing
            End Try
        End Function

        ''' <summary>
        ''' 调用 COM 对象上带单个参数的方法并取返回值；失败返回 Nothing。
        ''' </summary>
        Public Shared Function InvokeMethodWithArg(target As Object,
                                                  methodName As String,
                                                  argument As Object) As Object
            If target Is Nothing Then Return Nothing
            Try
                ' LateCall 是 Sub（无返回值）；要取方法结果用 LateGet。
                Return LateBinding.LateGet(target, Nothing, methodName, New Object() {argument}, Nothing, Nothing)
            Catch
                Return Nothing
            End Try
        End Function

        ''' <summary>
        ''' 取集合的第 index 项（0 基）；失败返回 Nothing。
        ''' </summary>
        Public Shared Function GetItem(collection As Object, index As Integer) As Object
            If collection Is Nothing Then Return Nothing
            Try
                ' Office 集合的 Item 是默认成员，直接 late get 即可（不同集合的 Item
                ' 可能是方法也可能是属性，LateGet 两种都能取到）。
                Return LateBinding.LateGet(collection, Nothing, "Item", New Object() {index}, Nothing, Nothing)
            Catch
                Return Nothing
            End Try
        End Function

        ''' <summary>
        ''' 集合的元素个数；取不到返回 0。
        ''' </summary>
        Public Shared Function GetCount(collection As Object) As Integer
            If collection Is Nothing Then Return 0
            Try
                Dim count = GetProperty(collection, "Count")
                If count Is Nothing Then Return 0
                Return Convert.ToInt32(count)
            Catch
                Return 0
            End Try
        End Function

        ''' <summary>
        ''' 枚举集合里的每一项（late binding）。
        ''' </summary>
        Public Shared Function Enumerate(collection As Object) As IEnumerable(Of Object)
            Dim items As New List(Of Object)()
            If collection Is Nothing Then Return items
            Dim count = GetCount(collection)
            For i = 0 To count - 1
                Dim item = GetItem(collection, i)
                If item Is Nothing Then
                    Continue For
                End If
                items.Add(item)
            Next
            Return items
        End Function

    End Class

End Namespace
