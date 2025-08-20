Namespace BuyerEaseBH

    Partial Class VendorRatingNav
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public dt As DataTable
        Public blnDelete As Boolean
        Public strOptionID, strpRowID, strUserID, strUserName, strAsOnDate, strRemoveStatus, sValue, arrParamString(), strParamString, strParamText As String
        Public intPageSize, intSelectedPage, intTotalPages, intMode, intDtFormat, intLoadUserSelection As Integer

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(VendorRatingNav))

            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))

            strParamString = Trim(Request("ParamInfo"))
            intLoadUserSelection = Val(Request("LoadUserSelection"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            ' -- Check user right ----------------------------------
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001"), 2, 0)
            blnDelete = CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "021")

            ' -- Advance Search String -------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("301055000", strParamText)
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            ' --------------------------------------------------------------
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next
            '--------------------------------------------------------------
            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            If Not Page.IsPostBack Then btnSearchGo_ServerClick(sender, e)
            LoadData()

            Me.Title = " Vendor Rating "
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

        Private Sub LoadData()
            Dim strQrys As String

            ' --- Load User List ----------------------------------------------
            strQrys = " Select Row_Number() Over(Order By vrHdr.pRowID desc) As RowNumber, vrHdr.pRowID, " & vbNewLine & _
                " Case vrHdr.Status When 0 Then 'Open' When 70 Then 'Approved' When 50 Then 'Cancelled' Else '' End As Status," & vbNewLine & _
                " vrHdr.StartDt, vrHdr.EndDt, ISNULL(itm.ItemDescr,'') As Item, " & vbNewLine & _
                " vrHdr.recAddDt, um.UserName " & vbNewLine & _
                " From VendorRatingHdr vrHdr " & vbNewLine & _
                " Left Join ItemMst itm On itm.pRowID = vrHdr.ItemID " & vbNewLine & _
                " Left Join UserMaster um On um.pUserID = vrHdr.recUser " & vbNewLine & _
                " Where 1=1 "

            ' --- Status ----------------------------------------------------
            Select Case Val(arrParamString(26))
                Case 99             ' All
                    ' DO Nothing            
                Case Else
                    If Trim(arrParamString(26)) <> "" Then strQrys &= " And vrHdr.Status = " & Val(arrParamString(26)) & " "
            End Select

            ' --- Search -------------------------------------------------------
            If arrParamString(30) <> "" Then
                txtSearch.Value = Trim(arrParamString(46))
            End If
            If Trim(txtSearch.Value) <> "" Then
                strQrys &= " And (1=2 "
                If Val(arrParamString(30)) = 11 OrElse Val(arrParamString(30)) = 0 Then
                    strQrys &= " Or " & _
                    "   ISNULL(itm.ItemDescr,'') like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' "
                End If
                strQrys &= ") "
            End If

            ' --- Period -------------------------------------------------------
            If (Val(arrParamString(24)) = 99) Then
                strQrys &= " And vrHdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    " And DateAdd(d, -1, vrHdr.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "
            End If

            ' -----------------------------------------------------------------

            ' --- Item --------------------------------------------------------
            If Trim(arrParamString(60)) <> "" Then
                strQrys &= " And vrHdr.ItemID = '" & Trim(arrParamString(60)) & "' "
            End If

            ' -----------------------------------------------------------------

            ' --- Final Query -------------------------------------------------
            strQrys = " WITH ROW_TABLE AS (" & strQrys & ") " & _
                "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
                "   FROM ROW_TABLE " & _
                "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
                "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
                "   ORDER BY RowNumber  "
            ' -----------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQrys)
            dt = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages ----------------------------
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If DataSet.Tables.Count > 0 Then If DataSet.Tables(0).Rows.Count > 0 Then intTotalPages = Val(DataSet.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------------
        End Sub
#End Region

#Region " Delete, Disable, Enable "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String

            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
               
                If intJobDone >= 0 Then
                    strQry = "Delete From VendorRatingDtl Where VendorRatingHdrID = '" & arrChk(0) & "' "
                    intJobDone = CommonFxn.ExecuteQuery(strQry)
                End If

                If intJobDone >= 0 Then
                    strQry = "Delete From VendorRatingHdr Where pRowID = '" & arrChk(0) & "' "
                    intJobDone = CommonFxn.ExecuteQuery(strQry)
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intJobDone >= 0, 1, 0) & "`" & arrChk(0)
            Next
            LoadData()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.VendorRatingNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('VENDORRATINGNAV', VendorRatingNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            ''-----------BulkAction-----------------------------------------------------------
            sbScript.Append("function BulkAction() {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemove_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemove_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE record.'); return; }" & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to Delete the selected record(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ''-----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(screen.availWidth - 40, screen.availHeight - 100, true);" & vbNewLine)
            End If

            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
