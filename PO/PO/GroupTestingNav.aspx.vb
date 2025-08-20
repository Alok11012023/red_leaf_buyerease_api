Namespace BuyerEaseBH

    Partial Class GroupTestingNav
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public dtGroup As DataTable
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
            Ajax.Utility.RegisterTypeForAjax(GetType(GroupTestingNav))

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
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("TaskToDoAdv", strParamText)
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

            Me.Title = " Group Testing "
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
            strQrys = " Select gt.pRowID, ISNULL(gt.CustomerID,'') As CustomerID, ISNULL(gt.VendorID,'') As VendorID, " & _
                " ISNULL((Case When Cust.DisplayName = '' Then Cust.Name Else Cust.DisplayName End),'') AS Customer," & _
                " ISNULL((Case When Ven.DisplayName = '' Then Ven.Name Else Ven.DisplayName End),'') AS Vendor," & _
                " " & _
                " ISNULL(Stuff((Select Distinct ', ' + Case When ISNULL(PO.BuyerPONo,'') = '' Then PO.IIPONo Else ISNULL(PO.BuyerPONo,'') End + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) " & _
                "       From POHdr PO " & _
                "       Inner Join POItemHdr On POItemHdr.POID = PO.pRowID " & _
                "       Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                "       Inner Join GroupTestingItemHdr gtItm On gtItm.POItemDtlID = POItemDtl.pRowID " & _
                "       Where gtItm.GroupID = gt.pRowID for xml path('')),1,2,''),'') As PONO, " & _
                " " & _
                " ISNULL(Stuff((Select Distinct ', ' + Case When ISNULL(POItemHdr.CustomerItemRef,'') = '' Then dbo.removeZero(ISNULL(Itm.ItemNo,''),3) " & _
                "       Else ISNULL(POItemHdr.CustomerItemRef,'') End " & _
                "		+ Case When ISNULL(genClr.MainDescr,'') <> '' Then '(' + ISNULL(genClr.MainDescr,'') + ')' Else '' End " & _
                "       From GroupTestingItemHdr gtItm " & _
                "       Inner Join POItemDtl dtl On dtl.pRowID = gtItm.POItemDtlID" & _
                "       Inner Join POItemHdr On POItemHdr.pRowID = dtl.POItemHdrID" & _
                "       Inner Join ItemMst Itm On Itm.pRowID = dtl.ItemID " & _
                "		Left join GenMst genClr On genClr.pGenRowID = dtl.ColorID And genClr.GenID = '010' " & _
                "		Where gtItm.GroupID = gt.pRowID for xml path('')),1,2,''),'') As CustomerItemRef, " & _
                " ActivityDoneCount = (Select Count(*) From GroupTestingLog Where GroupID = gt.pRowID And ActualDt is not null)" & _
                " From GroupTestingHdr gt " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = gt.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = gt.VendorID " & _
                " Where 1=1 "

            ' --- Status ----------------------------------------------------
            Select Case Val(arrParamString(26))
                Case 99             ' All
                    ' DO Nothing            
                Case Else
                    If Trim(arrParamString(26)) <> "" Then strQrys &= " And gt.Status = " & Val(arrParamString(26)) & " "
            End Select

            ' --- Search -------------------------------------------------------
            If Trim(txtSearch.Value) <> "" Then
                strQrys &= " And ( " & _
                    "   dbo.RemoveZero(gt.pRowID,3) like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or  ISNULL(Cust.DisplayName,'') like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or  ISNULL(Ven.DisplayName,'') like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    "   Or Exists (Select * From POHdr PO " & _
                    "               Inner Join POItemHdr On POItemHdr.POID = PO.pRowID " & _
                    "               Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "               Inner Join GroupTestingItemHdr gtItm On gtItm.POItemDtlID = POItemDtl.pRowID " & _
                    "               Where gtItm.GroupID = gt.pRowID And ISNULL(PO.BuyerPONo,PO.IIPONo) like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%')" & _
                    "" & _
                    "   Or Exists (Select * From GroupTestingItemHdr gtItm " & _
                    "               Inner Join POItemDtl dtl On dtl.pRowID = gtItm.POItemDtlID" & _
                    "               Inner Join POItemHdr On POItemHdr.pRowID = dtl.POItemHdrID" & _
                    "               Inner Join ItemMst Itm On Itm.pRowID = dtl.ItemID " & _
                    "		        Where gtItm.GroupID = gt.pRowID And Case When ISNULL(POItemHdr.CustomerItemRef,'') = '' Then dbo.removeZero(ISNULL(Itm.ItemNo,''),3) " & _
                    "               Else ISNULL(POItemHdr.CustomerItemRef,'') End like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%')" & _
                    " ) "
            End If

            ' --- Period -------------------------------------------------------
            If (Val(arrParamString(24)) = 2) Then
                strQrys &= " And gt.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    " And DateAdd(d, -1, gt.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "
            End If

            '' -- Right Side Selection Criteria -----------------------
            strQrys &= FrontObject.GetMultiSelectionHelp("gt.CustomerID", arrParamString(81))              ' Customer
            strQrys &= FrontObject.GetMultiSelectionHelp("gt.VendorID", arrParamString(82))                 ' Vendor

            strQrys &= " Order By gt.pRowID desc"

            ' -----------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQrys)
            dtGroup = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages ----------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtGroup.Rows.Count, intPageSize, intRemainder)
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
                    strQry = "Delete From GroupTestingLog Where GroupID = '" & arrChk(0) & "' "
                    intJobDone = CommonFxn.ExecuteQuery(strQry)
                End If

                If intJobDone >= 0 Then
                    strQry = "Delete From GroupTestingItemHdr Where GroupID = '" & arrChk(0) & "' "
                    intJobDone = CommonFxn.ExecuteQuery(strQry)
                End If

                If intJobDone >= 0 Then
                    strQry = "Delete From GroupTestingHdr Where pRowID = '" & arrChk(0) & "' "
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
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.GroupTestingNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('GROUPTESTINGNAV', GroupTestingNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
