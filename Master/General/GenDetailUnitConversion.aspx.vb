Namespace BuyerEaseBH

    Partial Class GenDetailUnitConversion
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public Dataset As New DataSet
        Public UCTable As DataTable

        Public strOptionID, strGenID As String
        Public intGenLevel, intActionOnLoad, intSearchWithin, intPageSize, intSelectedPage, intTotalPages As Integer
        Public strHeading As String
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

#Region " Load Form "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(GenDetailUnitConversion))
            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Request("OpenMode")
            CommonFxn = Session("CommonFxn")
            strGenID = Trim(Request("GenID"))
            If Not Page.IsPostBack Then txtSearch.Value = Trim(Request("SearchString"))

            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------

            If (Val(Request("hdsearch")) = 0 Or Val(Request("hdsearch")) = 1) Then : intSearchWithin = 1
            Else : intSearchWithin = 0
            End If

            If Not Page.IsPostBack Then txtSearch.Value = ""
            If Not Page.IsPostBack Then
                buttGo_ServerClick(sender, e)
            End If
            Me.Title = "Unit Conversion Master"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub buttGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles buttGo.ServerClick, btnPageReload.ServerClick
            FillUnitConversionDetail()
        End Sub
        Private Sub FillUnitConversionDetail()
            Dim strQry, strSearch As String

            strSearch = Replace(txtSearch.Value, "'", "''")

            strQry = " Select GDUC.UnitID1, GDUC.UnitID2, GDUC.NumVal1, GM.Maindescr As Unit1, GM1.Maindescr As Unit2 From GenDetailUnitConversion GDUC " & _
                     " Inner Join GENMST GM On GM.PGenRowID = GDUC.UnitID1 Inner Join GenMst GM1 On GM1.PGenRowID = GDUC.UnitID2 " & _
                     " Where GM.GenID = '" & strGenID & "' "

            If Trim(strSearch) <> "" Then
                strQry &= " And (GM.Maindescr Like '%" & strSearch & "%'  OR  GM1.Maindescr Like '%" & strSearch & "%'  OR  GDUC.NumVal1 Like '%" & strSearch & "%' )"
            End If

            strQry &= " Order By GM.Maindescr, GDUC.NumVal1 "

            Dataset = CommonFxn.GetData(strQry)
            UCTable = Dataset.Tables(0)
            strHeading = strHeading & IIf(Trim(strHeading) <> "", " <small>[" & UCTable.Rows.Count & "]</small>", "")

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(UCTable.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))

            ' ------------------------------------------------------------------------------

        End Sub
#End Region

#Region " Update and Delete Via Ajax "

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function UpdateUnitConversion_ViaAJAX(ByVal strUnit1ID As String, ByVal strUnit2ID As String, ByVal dblNumVal1 As Double) As String
            Dim strUpdateQry As String
            Dim strRtn As String = ""
            If Trim(strUnit1ID) <> "" And Trim(strUnit2ID) <> "" Then
                strUpdateQry = "Update GenDetailUnitConversion Set numVal1 = '" & Format(dblNumVal1, "0.00##") & "', recDt = getDate() Where UnitID1 = '" & strUnit1ID & "' And UnitID2 = '" & strUnit2ID & "'"
                CommonFxn = HttpContext.Current.Session("CommonFxn")
                If (CommonFxn.ExecuteQuery(strUpdateQry) < 0) Then
                    strRtn = "Could not Update!"
                End If
            End If
            Return strRtn
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function DeleteUnitConversion_ViaAJAX(ByVal strUnit1ID As String, ByVal strUnit2ID As String) As String
            Dim strDelQry As String
            Dim strRtn As String = ""
            If Trim(strUnit1ID) <> "" And Trim(strUnit2ID) <> "" Then
                strDelQry = "Delete From GenDetailUnitConversion Where UnitID1 = '" & strUnit1ID & "' And UnitID2 = '" & strUnit2ID & "'"
                CommonFxn = HttpContext.Current.Session("CommonFxn")
                If (CommonFxn.ExecuteQuery(strDelQry) < 0) Then
                    strRtn = "Could not Delete!"
                End If
            End If
            Return strRtn
        End Function

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('GenDetailUnitConversion', GenDetailUnitConversion , '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            ' ----------------------------------------------------------------------   

            '----------Global Variable Intialization for C1 Window Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Update UnitConversion Value--------------------------------------------------------------
            sbScript.Append("function jsUpdateUnitConversion(iSelectedRow,txtValue){" & vbNewLine)
            sbScript.Append("  if (AjaxObj == null) return;" & vbNewLine)
            sbScript.Append("  var sUnit1ConversionRow, sUnit2ConversionRow, sNumVal1, sRtnVal, sMsg = ''; " & vbNewLine)
            sbScript.Append("  sUnit1ConversionRow = GetValueByID('hdUnit1ID_' + iSelectedRow); " & vbNewLine)
            sbScript.Append("  sUnit2ConversionRow = GetValueByID('hdUnit2ID_' + iSelectedRow); " & vbNewLine)
            sbScript.Append("  checkNumeric(txtValue,0);" & vbNewLine)
            sbScript.Append("  sNumVal1 = GetValueByID('txtDescription_' + iSelectedRow); " & vbNewLine)
            sbScript.Append("  if(sNumVal1 == 0) return;" & vbNewLine)
            sbScript.Append("  if(IsBlank(sUnit1ConversionRow) || IsBlank(sUnit2ConversionRow)) return;" & vbNewLine)
            sbScript.Append("  sRtnVal = AjaxObj.UpdateUnitConversion_ViaAJAX(sUnit1ConversionRow, sUnit2ConversionRow, sNumVal1);" & vbNewLine)
            sbScript.Append("  if (sRtnVal == null || sRtnVal.value == null)" & vbNewLine)
            sbScript.Append("    sMsg = 'Error. Could not Update!';" & vbNewLine)
            sbScript.Append("  else sMsg = sRtnVal.value; " & vbNewLine)
            sbScript.Append("  if(!IsBlank(sMsg)) alert(sMsg); " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -------------------------------------------------------------------------------------


            ' ---- Delete UnitConversion ------------------------------------------------------------------- 
            sbScript.Append("function jsDeleteUnitConversion(iSelectedRow){" & vbNewLine)
            sbScript.Append("  if (AjaxObj == null) return;" & vbNewLine)
            sbScript.Append("  var sRtnVal, sUnit1ConversionRow, sUnit2ConversionRow, sMsg = ''; " & vbNewLine)
            sbScript.Append("  sUnit1ConversionRow = GetValueByID('hdUnit1ID_' + iSelectedRow); " & vbNewLine)
            sbScript.Append("  sUnit2ConversionRow = GetValueByID('hdUnit2ID_' + iSelectedRow); " & vbNewLine)
            sbScript.Append("  if(IsBlank(sUnit1ConversionRow) || IsBlank(sUnit2ConversionRow)) return;" & vbNewLine)
            sbScript.Append("  if(!confirm('Are you sure to delete the Record?')) return;" & vbNewLine)
            sbScript.Append("  sRtnVal = AjaxObj.DeleteUnitConversion_ViaAJAX(sUnit1ConversionRow, sUnit2ConversionRow);" & vbNewLine)
            sbScript.Append("  if (sRtnVal == null || sRtnVal.value == null)" & vbNewLine)
            sbScript.Append("    sMsg = 'Error. Could not Delete!';" & vbNewLine)
            sbScript.Append("  else sMsg = sRtnVal.value; " & vbNewLine)
            sbScript.Append("  if(IsBlank(sMsg)){ jsSetControlAfterDelete(iSelectedRow, ''); }" & vbNewLine)
            sbScript.Append("  jsErrorCode2Msg(iSelectedRow, sMsg);" & vbNewLine)
            sbScript.Append("} " & vbNewLine)

            ' -------------------------------------------------------------------------------------

            ' ---- Set Control After Delete ------------------------------------------------------- 
            sbScript.Append("function jsSetControlAfterDelete(iSelectedRow, sRtnVal){" & vbNewLine)
            sbScript.Append("   SetAttributeByID('trGridDetails_' + iSelectedRow, 'html', 'display', ((IsBlank(sRtnVal))? 'none' : '')); " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -------------------------------------------------------------------------------------

            ' ---- Error Message ------------------------------------------------------------------

            sbScript.Append("function jsErrorCode2Msg(iSelectedRow, sMsg) {" & vbNewLine)
            sbScript.Append("   SetValueByID('spnErrorMsg_' + iSelectedRow, 'html', sMsg);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('spnErrorMsg_' + iSelectedRow, 'html', 'display', (IsBlank(sMsg) ? 'none' : ''));" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            ' -------------------------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append(" switch (" & intActionOnLoad & ") {" & vbNewLine)
            sbScript.Append("	case 1:	" & vbNewLine)
            sbScript.Append("	    break;" & vbNewLine)
            sbScript.Append("   default:" & vbNewLine)
            sbScript.Append("		if(GetObjectByID('txtSearch')!=null)" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtSearch', '', 'focus', '');}" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace