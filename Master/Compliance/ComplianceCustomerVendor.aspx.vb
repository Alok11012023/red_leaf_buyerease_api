Namespace BuyerEaseBH

    Partial Class ComplianceCustomerVendor
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtDtl As DataTable

        Public strOptionID, strCustomerID, strVendorID, strCustomerName, strVendorName As String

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
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strCustomerID = Trim(Request("CustomerID"))
            strVendorID = Trim(Request("VendorID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            Me.Title = "Is Vendor Compliant?"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry, strView As String

            ' -- Validate Customer & Vendor ---------------------------------------------
            strCustomerName = FrontObject.RetrieveInfo("AssoHeader", "pRowID='" & strCustomerID & "'", "DisplayName")
            strVendorName = FrontObject.RetrieveInfo("AssoHeader", "pRowID='" & strVendorID & "'", "DisplayName")
            If Trim(strCustomerName) = "" Or Trim(strVendorName) = "" Then Return False
            ' ---------------------------------------------------------------------------

            ' -- Load Vendor's Compliance Status as per Customer's Requirements ---------
            strQry = " Select tbl.ComplianceDescr, Grade = ISNULL(tbl.GradeDescr,'') +' ('+ ISNULL(tbl.SignDescr,'') + lTrim(rTrim(ISNULL(tbl.MarksRequired,0))) +')', " & _
                " ISNULL(tbl.VendorComplianceRowID,'') As VendorComplianceRowID, tbl.MarksObtained, " & _
                " Pass = (CASE WHEN tbl.Pass > 0 THEN 'P' ELSE 'F' END), " & _
                " GradeObtained = (Case tbl.VendorGradeID  When '' Then '' Else ISNULL(vGrade.CriteriaDescr,'') +' ('+ ISNULL(vGrade.SignDescr,'') + lTrim(rTrim(ISNULL(vGrade.Marks,0))) +')' End) " & _
                " FROM dbo.GetComplianceView ('" & strCustomerID & "','" & strVendorID & "') AS tbl" & _
                " Left Join ComplianceCriteria vGrade on vGrade.pRowID = tbl.VendorGradeID " & _
                " Order by tbl.CustomerComplianceRowID "
            ' ---------------------------------------------------------------------------
            '' -- Load Vendor's Compliance Status as per Customer's Requirements ---------
            'strView = POFxn.GetComplianceView(strVendorID)
            'strQry = " Select tbl.ComplianceDescr, Grade = ISNULL(tbl.GradeDescr,'') +' ('+ ISNULL(tbl.SignDescr,'') + lTrim(rTrim(ISNULL(tbl.MarksRequired,0))) +')', " & _
            '    " ISNULL(tbl.VendorComplianceRowID,'') As VendorComplianceRowID, tbl.MarksObtained, tbl.Pass, " & _
            '    " GradeObtained = (Case tbl.VendorGradeID  When '' Then '' Else ISNULL(vGrade.CriteriaDescr,'') +' ('+ ISNULL(vGrade.SignDescr,'') + lTrim(rTrim(ISNULL(vGrade.Marks,0))) +')' End) " & _
            '    " From (" & strView & ") tbl " & _
            '    " Left Join ComplianceCriteria vGrade on vGrade.pRowID = tbl.VendorGradeID " & _
            '    " Where tbl.CustomerID = '" & strCustomerID & "' " & _
            '    " Order by tbl.CustomerComplianceRowID "
            '' ---------------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            dtDtl = Dataset.Tables(0)
            Return True
        End Function

#End Region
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
            sbScript.Append(" InitJS('COMPLIANCECUSTOMERVENDOR', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
