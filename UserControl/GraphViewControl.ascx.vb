Partial Class UserControl_GraphViewControl
    Inherits System.Web.UI.UserControl

    Private _contentID As String
    Public Property ContentID() As String
        Get
            Return _contentID
        End Get
        Set(ByVal value As String)
            _contentID = value
        End Set
    End Property

    Private _caption As String
    Public Property Caption() As String
        Get
            Return _caption
        End Get
        Set(ByVal value As String)
            _caption = value
        End Set
    End Property

    Private _height As String
    Public Property Height() As String
        Get
            Return _height
        End Get
        Set(ByVal value As String)
            _height = value
        End Set
    End Property

    Private _width As String
    Public Property Width() As String
        Get
            Return _width
        End Get
        Set(ByVal value As String)
            _width = value
        End Set
    End Property

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If String.IsNullOrEmpty(ContentID) Then Return

        dvGraph.InnerHtml = "<center><iframe id='ifrGraph" & ContentID & "' name='ifrGraph" & ContentID & "' frameborder='no' " _
                & " width='" & IIf(String.IsNullOrEmpty(Width), "850", Width) & "px' height='" & IIf(String.IsNullOrEmpty(Height), "460", Height) & "px' " _
                & " src='DashboardGraph.aspx?ContentID=" & ContentID & "'></iframe></center>"
        'ScriptManager.RegisterStartupScript(Me, Me.GetType(), "JS", "setTimeout(function(){SetAttributeByID('ifrGraph" & ContentID & "','','src','DashboardGraph.aspx?ContentID=" & ContentID & "');},500);", True)
    End Sub

    Private Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.PreRender
        BuildClientSideScript()
    End Sub

    Private Sub BuildClientSideScript()
        Dim sbScript As New System.Text.StringBuilder
        sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

        sbScript.Append("function ReLoadCS() {" & vbNewLine)
        sbScript.Append("   var sVal, arr, iForceReload = 0;" & vbNewLine)
        sbScript.Append("   sVal = GetValueByID('hdReLoadCSParam');" & vbNewLine)
        sbScript.Append("   arr = sVal.split('|');" & vbNewLine)
        sbScript.Append("   sVal = allTrim(arr[0]);" & vbNewLine)
        sbScript.Append("   if(IsBlank(sVal)) return;" & vbNewLine)
        sbScript.Append("   if(arr.length > 1) iForceReload = getInteger(arr[1]);" & vbNewLine)
        'sbScript.Append("   if(sVal == 'CS')" & vbNewLine)
        sbScript.Append("    ifrGraph" & ContentID & ".location.reload(); return;" & vbNewLine)
        'sbScript.Append("   LoadCS(sVal,iForceReload)" & vbNewLine)
        sbScript.Append("}" & vbNewLine)

        sbScript.Append("function ConfigRepCS(jContentID) { " & vbNewLine)
        sbScript.Append("   SetValueByID('hdReLoadCSParam','',jContentID+'|0');" & vbNewLine)
        sbScript.Append("   jsC1Window_Show('Helps/FormConfigReportSelection.aspx?FormID=BUYEREASEDASHBOARD&ContentID='+jContentID+'&PostActionButton=btnReLoadCS', 'Advance Filter...', 1, false, false, 600, 500);" & vbNewLine)

        sbScript.Append("  }" & vbNewLine)

        sbScript.Append(" </script> " & vbNewLine)
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
    End Sub
End Class
