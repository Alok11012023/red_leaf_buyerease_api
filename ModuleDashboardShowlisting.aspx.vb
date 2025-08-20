Namespace BuyerEaseBH

    Partial Class ModuleDashboardShowlisting
        Inherits System.Web.UI.Page

        Protected WithEvents CboItem As System.Web.UI.WebControls.DropDownList

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public ds As DataSet
        Public dtTrasaction, dtReport As DataTable

        Public strOptionID, strModuelID, strTransaction, strCatgID, strSelectedCatgID, strItemID, ItemCode, strVal, strCallingRef As String
        Public intItemType, intHideCatg, intMode, intPageSize, intproductsel, FieldIndex, FieldReturnVal, intProdFabType, intsearch As Integer
        Public blnCanAdd, blnCanEdit As Boolean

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
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionId"))
            strModuelID = Trim(Request("ModduleID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intMode = IIf(Val(Request("Mode")) = 0, 0, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            Me.Title = Trim(strTransaction)
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim drow As DataRow

            ' -- Load Team Header --------------------------
            strQry = " Select ISNULL(Sys.pRowID,'') as pRowID, ISNULL(Sys.ModuleID,'') as ModuleID, " & _
                " ISNULL(Sys.Module_Name,'') as ModuleName, ISNULL(sys.OptionID,'') as OptionID, ISNULL(Sys.Module_Type,'') as ModuleType, " & _
                " ISNULL(Sys.Description,'') as Description, ISNULL(Sys.URL,'') as URL " & _
                " From SysModuleMenu Sys Where ModuleID = '" & Trim(strModuelID) & "' And Module_Type = '01' " & _
                " Order By ModuleID "
            strQry &= "             " & Chr(253) & "            " & _
                   " Select ISNULL(Sys.pRowID,'') as pRowID, ISNULL(Sys.ModuleID,'') as ModuleID, " & _
                   " ISNULL(Sys.Module_Name,'') as ModuleName, ISNULL(sys.OptionID,'') as OptionID, ISNULL(Sys.Module_Type,'') as ModuleType, " & _
                   " ISNULL(Sys.Description,'') as Description, ISNULL(Sys.URL,'') as URL " & _
                   " From SysModuleMenu Sys Where ModuleID = '" & Trim(strModuelID) & "' And Module_Type = '02' " & _
                   " Order By ModuleID "

            ds = CommonFxn.GetData(strQry)
            dtTrasaction = ds.Tables(0)
            dtReport = ds.Tables(1)
            If dtTrasaction.Rows.Count <= 0 Then
                strTransaction = "Featuer yet Not Implemented"

            Else
                strTransaction = Trim(dtTrasaction.Rows(0).Item("ModuleName"))
            End If

            Return True
        End Function
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('BUYEREASESHOWLISTING', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
