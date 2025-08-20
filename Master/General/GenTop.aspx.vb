Namespace BuyerEaseBH

    Partial Class GenTop
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public strGentypeID, strOptionID, strGenTypeDescr As String
        Public intOpenMode As Int16

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here        
            Dim StrQry As String
            Dim Dataset As New DataSet()

            CommonFxn = Session("CommonFxn")
            strOptionID = Trim(Request("OptionID"))
            strGentypeID = Request("GenTypeID")
            intOpenMode = Request("OpenMode")

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            StrQry = "Select Top 1 Gen.GenTypeDescr from GenDef Gen " & _
                " inner join UserRight Ur on  /* Ur.ExtraParam = Gen.GenID+'|' and  */" & _
                " Ur.OptionID= '" & strOptionID & "' and Ur.UserID='" & CommonFxn.User.ID & "'" & _
                " where Gen.GenTypeID = '" & strGentypeID & "' " & _
                "	        And " & IIf(CommonFxn.User.ContactType = 2, "Gen.IsPrivilege in (2,3)", IIf(CommonFxn.User.ContactType = 1, "Gen.IsPrivilege in (1,3)", "1=1")) & " "
            Dataset = CommonFxn.GetData(StrQry)

            If Dataset.Tables(0).Rows.Count > 0 Then
                strGenTypeDescr = Dataset.Tables(0).Rows(0).Item("GenTypeDescr")
            End If
            Me.Title = "GenTop"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('GENTOP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
