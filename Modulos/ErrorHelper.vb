Imports BSC.Data

Module ErrorHelper
    Public poError As ErrorInfo
    Public plError As Boolean

    Public Function ErrorClear()
        plError = False
        poError = Nothing
    End Function

    Public Sub ErrorSet(ByVal title As Helper.ConfigKeys, ByVal msg As Helper.ConfigKeys)
        ErrorSet(Helper.CfgRead(title), Helper.CfgRead(msg))
    End Sub

    Public Sub ErrorSet(ByVal title As String, ByVal msg As Helper.ConfigKeys)
        ErrorSet(title, Helper.CfgRead(msg))
    End Sub

    Public Sub ErrorSet(ByVal title As String, ByVal msg As String)
        poError = New ErrorInfo(title, msg)
        plError = True
    End Sub
End Module
