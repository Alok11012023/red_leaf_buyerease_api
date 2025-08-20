Namespace BuyerEaseBH

    Partial Class ProductHelpList
        Inherits System.Web.UI.Page

        Protected WithEvents CboItem As System.Web.UI.WebControls.DropDownList

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet()
        Public DtCategory, DtDetails As DataTable

        Public HelpIdField, HelpTextfield As String

        Public strOptionID, strItemDescr, strCatgID, ItemCode, strVal As String
        Public intItemType, intHideCatg, intMode, intPageSize, intproductsel, FieldIndex, FieldReturnVal, intProdFabType, intsearch, intSelectedPage, intTotalPages As Integer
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

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            strOptionID = Request("OptionID")
            intMode = IIf(Val(Request("Mode")) = 0, 0, 1)
            HelpIdField = Trim(Request("IdField"))
            HelpTextfield = Trim(Request("TextField"))
            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)
            FieldReturnVal = IIf(Val(Request("FieldReturn")) = 0, 0, Val(Request("FieldReturn")))

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            If Not Page.IsPostBack Then
                BtnSearchGo_ServerClick(sender, e)
            End If
            FillDetail()
            Me.Title = "Product Help"

        End Sub
        Private Sub BtnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            intSelectedPage = 0
            FillDetail()
        End Sub
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry As String


            strQry = "Select ISNULL(GP.MainDescr,'') +'|'+ ISNULL(GP.pGenRowID,'') As ReturnValues, " & _
                    " ISNULL(GP.MainDescr,'') as Product, ISNULL(GP.pGenRowID,'')  As ProdID, ISNULL(GSC.MainDescr,'') as SubCategory, " & _
                    " ISNULL(GC.MainDescr,'') as Category " & _
                    " from GenMst GP  " & _
                    " Inner Join GenMst GSC on GSC.pGenRowID = GP.ChrVal3 and GSC.GenID='020' " & _
                    " Inner Join GenMst GC on GC.pGenRowID = GSC.ChrVal1 and GC.GenID='015'  " & _
                    " Where GP.GenID='035' and GP.recEnable = 1"

            If strProcRange <> "" Then strQry &= " And " & strProcRange

            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( ISNULL(GP.MainDescr,'') Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " ) "
            End If

            strQry &= " Order By Product "

            DataSet = CommonFxn.GetData(strQry)
            DtDetails = DataSet.Tables(0)
            FillDetail = DtDetails

            ' -- Compute Page Variables ------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DtDetails.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Function
        
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('ProductHelpList', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Select -------------------------------------------------------
            sbScript.Append("function selectme(jProdRowID) {" & vbNewLine)
            sbScript.Append("   jsCallMasterForm('ITEM_PROD_HELP', '', jProdRowID, 2, '" & strOptionID & "');" & vbNewLine)
            sbScript.Append("   CloseME();" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
            'If (Not String.IsNullOrEmpty(sbAddScript)) Then
            '    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSAddScript" & Convert.ToString(Me.ClientID), "<script type='text/javascript' language='javascript'>" & sbAddScript & "</script>", False)
            'End If

        End Sub
    End Class

End Namespace
