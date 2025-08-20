Namespace BuyerEaseBH

    Partial Class EnclNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon


        Protected WithEvents btnRemove As System.Web.UI.HtmlControls.HtmlInputButton
        Protected WithEvents btnEnable As System.Web.UI.HtmlControls.HtmlInputButton
        Protected WithEvents btnDisable As System.Web.UI.HtmlControls.HtmlInputButton

        Public Dataset As New DataSet
        Dim dsTemp As New DataSet
        Public dtEnclosure As New DataTable

        Public strOptionID, strContextID, strContextString, strContextType, strRemoveStatus As String
        Public intDtFormat, intPageSize, intParentID, intMode, intIsMandatory As Integer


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

#Region " Load Data "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(EnclNav))
            Dim strParam, arrParam() As String
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strContextID = Trim(Request("ContextID"))
            strContextType = Request("ContextType")
            strContextString = FrontObject.FixURL(Trim(Request("ContextString")))
            intParentID = Val(Request("ParentID"))
            strParam = Trim(Request("Param"))
            intMode = Request("Mode")
            intIsMandatory = Val(Request("IsMandatory"))
            arrParam = Split(strParam, "|")
            If arrParam.Length < 2 Then ReDim Preserve arrParam(2)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If strContextID = "" Then Response.Redirect(CommonFxn.GErrorPage)
            FillData()

            Me.Title = "Enclosure(s) " & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString))

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub FillData()
            Dim strSql As String
            strSql = " Select ISNULL(E.pRowID,'') As pRowID, Isnull(E.EnclType,'') as EnclType, " & _
                " ISNULL(sys.SubDescr,'') as EnclFileType, ISNULL(E.ImageName,'') As ImageName, " & _
                " ISNULL(E.ImageExtn,'') As ImageExtn, ISNULL(E.Title,'') As Title, 0 as RemoveFlag, ISNULL(E.numVal1, 0) As numVal1," & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(E.ImageExtn)),'') As FileIcon " & _
                " from Enclosures E " & _
                " Left Join sysData22 sys on sys.GenID ='11' and sys.MainID = E.ContextType " & _
                "       And sys.SubID = E.EnclType " & _
                " Where E.ContextID = '" & strContextID & "' and E.ContextType='" & strContextType & "' " & _
                " And IsMandatory = 0"

            Dataset = CommonFxn.GetData(strSql)
            dtEnclosure = Dataset.Tables(0)
        End Sub
#End Region

        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim drEncl() As DataRow
            Dim arrEnclTemp(), Qry, strFilePath As String
            Dim i, intDeleteEncl As Integer

            '---Remove Enclousers-----------------------------------------------------
            arrEnclTemp = Split(Trim(Request("hdBulkActionParameter")), "~")

            If Not IsNothing(arrEnclTemp) Then
                For i = 0 To UBound(arrEnclTemp)
                    drEncl = dtEnclosure.Select("pRowID= '" & arrEnclTemp(i) & "'")
                    If drEncl.Length > 0 Then
                        drEncl(0).Item("RemoveFlag") = 1
                    End If
                Next
            End If

            ' === Save Enclosuers (Remove only) ==================================================================
            For i = 0 To dtEnclosure.Rows.Count - 1
                If dtEnclosure.Rows(i).Item("RemoveFlag") = 1 Then
                    intDeleteEncl = CommonFxn.ExecuteQuery("Begin Tran")
                    If intDeleteEncl < 0 Then
                        ErrorCode2Msg("DB connectivity failed!")
                    End If

                    If intDeleteEncl >= 0 Then
                        intDeleteEncl = IIf(CommonFxn.CheckForeignKey("Enclosures", strContextID, dtEnclosure.Rows(i).Item("pRowID")), -1, 0)
                    End If

                    ' Remove Enclosuers
                    If intDeleteEncl >= 0 Then
                        Qry = " Delete from Enclosures where pRowID = '" & dtEnclosure.Rows(i).Item("pRowID") & "' and ContextType='" & strContextType & "' And IsMandatory = 0"
                        intDeleteEncl = CommonFxn.ExecuteQuery(Qry, dtEnclosure.Rows(i).Item("pRowID"), "Deletion", "Enclosures")
                    End If
                    If intDeleteEncl < 0 Then
                        strRemoveStatus &= "0`" & dtEnclosure.Rows(i).Item("Title") & "|"
                        CommonFxn.ExecuteQuery("RollBack Tran")
                    Else
                        CommonFxn.ExecuteQuery("Commit Tran")
                        strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Enclousers\" & Trim(dtEnclosure.Rows(i).Item("ImageName"))
                        IO.File.Delete(strFilePath)
                    End If
                End If
            Next
            ' ===========================================================================================================
            FillData()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Save Details Via Ajax "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveDtlViaAjax(ByVal strEnclRowID As String, ByVal strVal As String, ByVal iType As Integer) As String

            '' strType = 0 -> EnclType; 1 -> Title; 2 -> Show In...

            Dim strQry As String

            If Trim(strEnclRowID) = "" Then Return ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            'Inserting the Data
            strQry = " Update Enclosures Set "

            Select Case iType
                Case 0
                    strQry &= " EnclType = '" & Trim(strVal) & "',"
                Case 1
                    strQry &= " Title = '" & Trim(strVal) & "',"
                Case 2
                    strQry &= " numVal1 = " & Val(strVal) & ","
                Case Else

            End Select

            strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
               " Where pRowID = '" & Trim(strEnclRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                Return ""
            End If

            Return "Record Update Successfully !!!!"
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EnclNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('ENCLNAV', EnclNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Global Variable Intialization for C1 Wondow Object --------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- On Page Load ---------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                sbScript.Append("   CloseME();" & vbNewLine)
            End If
            If intParentID = 0 And Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(700, 450, true); " & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------
            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkRemEncl_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Enclosure.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------


            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
