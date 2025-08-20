Namespace BuyerEaseBH

    Public Class HelpParameters
        Private Parameters As New Collection()

        Public Sub setParameter(ByVal OptionIdentifier As String, ByVal ParameterCollection As Collection)
            On Error Resume Next
            Parameters.Remove(OptionIdentifier)
            Parameters.Add(ParameterCollection, OptionIdentifier)
            On Error GoTo 0
        End Sub

        Public Function getParameter(ByVal OptionIdentifier As String) As Collection
            On Error Resume Next
            getParameter = Parameters.Item(OptionIdentifier)
            On Error GoTo 0
        End Function

        Public Sub RemoveParameter(ByVal OptionIdentifier As String)
            On Error Resume Next
            Parameters.Remove(OptionIdentifier)
            On Error GoTo 0
        End Sub
    End Class

End Namespace
