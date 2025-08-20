Imports System.DataType
Namespace BuyerEaseBH

    Partial Class QuotationNav
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public dtQuotation, dtOverhead As DataTable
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
            Ajax.Utility.RegisterTypeForAjax(GetType(QuotationNav))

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
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "026"), 2, 0)
            blnDelete = CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "021")

            ' -- Advance Search String -------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("301038000", strParamText)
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

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            LoadData()
            Me.Title = " Quotation "
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            intSelectedPage = 0
            LoadData()
        End Sub

        Private Sub LoadData()
            Dim strQrys As String

            ' --- Load User List ----------------------------------------------
            strQrys = " Select Row_Number() Over(Order By q.pRowID desc) As RowNumber, q.pRowID, q.EnqHdrID, e.EnqNo, q.VendorID, ven.Name As Vendor, q.SentDate As QuotationDt, q.ItemID, itm.ItemDescr, " & vbNewLine & _
                " q.Price, q.Remark, q.Size, q.Material, q.Color, q.ValidTill, q.recAddDt " & vbNewLine & _
                " into #tmpVendorQuotation " & vbNewLine & _
                " From VendorQuotation q " & vbNewLine & _
                " Left Join ItemMst itm On itm.pRowID = q.ItemID " & vbNewLine & _
                " Left Join AssoHeader ven On ven.pRowID = q.VendorID " & vbNewLine & _
                " Left Join ReqEnquiryHdr e On e.pRowID = q.EnqHdrID " & vbNewLine & _
                "" & _
                " Where 1=1 " & vbNewLine

            '' --- Status ----------------------------------------------------
            'Select Case Val(arrParamString(26))
            '    Case 99             ' All
            '        ' DO Nothing            
            '    Case Else
            '        If Trim(arrParamString(26)) <> "" Then strQrys &= " And r.Status = " & Val(arrParamString(26)) & " "
            'End Select

            ' --- Search -------------------------------------------------------
            If arrParamString(30) <> "" Then
                txtSearch.Value = Trim(arrParamString(46))
            End If
            If Trim(txtSearch.Value) <> "" Then
                strQrys &= " And (1=2 "
                If Val(arrParamString(30)) = 11 OrElse Val(arrParamString(30)) = 0 Then
                    strQrys &= " Or  " & _
                    "   dbo.RemoveZero(ISNULL(q.pRowID,''),3) like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' "
                End If
                If Val(arrParamString(30)) = 21 OrElse Val(arrParamString(30)) = 0 Then
                    strQrys &= " Or " & _
                    "   ISNULL(e.EnqNo,'') like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' "
                End If
                If Val(arrParamString(30)) = 31 OrElse Val(arrParamString(30)) = 0 Then
                    strQrys &= " Or " & _
                    "   ISNULL(itm.ItemDescr,'') like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' "
                End If
                strQrys &= ")"
            End If

            ' --- Period -------------------------------------------------------
            If (Val(arrParamString(24)) = 99) Then
                strQrys &= " And q.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 1) & " " & _
                    " And DateAdd(d, -1, q.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 1) & " "
            End If

            ' Right Side Selection Criteria
            strQrys &= FrontObject.GetMultiSelectionHelp("q.VendorID", Trim(arrParamString(81)))


            ' -- Main Query -----
            strQrys &= " ;WITH ROW_TABLE AS " & vbNewLine & _
                " (" & vbNewLine & _
                "   Select * From #tmpVendorQuotation" & vbNewLine & _
                " ) " & vbNewLine & _
                " SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
                "   FROM ROW_TABLE " & _
                "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
                "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
                "   ORDER BY RowNumber  "

            strQrys &= " Select o.pRowID, o.QuotationHdrID, gdOver.pGenRowID As VendorOverheadID, o.Value, gdOver.MainDescr " & vbNewLine & _
                " From GenMst gdOver " & vbNewLine & _
                " Left Join VendorQuotationOverhead o On o.VendorOverheadID = gdOver.pGenRowID " & vbNewLine & _
                "   And QuotationHdrID in (Select Distinct pRowID From #tmpVendorQuotation " & vbNewLine & _
                "                           WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
                "                               AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & ") " & vbNewLine & _
                " Where gdOver.GenID = '596' And gdOver.recEnable = 1 " & vbNewLine & _
                " " & vbNewLine & _
                " Drop Table #tmpVendorQuotation "

            ' -----------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQrys)
            dtQuotation = DataSet.Tables(0)
            dtOverhead = DataSet.Tables(1)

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

#Region " Import "
        Private Sub btnImport_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnImport.ServerClick
            If btnFile.PostedFile Is Nothing OrElse btnFile.PostedFile.ContentLength < 1 Then Exit Sub
            Dim dtTemp As DataTable

            Dim strPath, strFile, sQry, sQuotationID, sValue As String
            ErrorCode2Msg("")
            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strFile = btnFile.PostedFile.FileName & "_" & Microsoft.VisualBasic.Strings.Format(Now, "yyyyMMddhhmmss") & ".xls"
            Try
                btnFile.PostedFile.SaveAs(strPath & strFile)
            Catch ex As Exception
                ErrorCode2Msg("File Import Failed! " & ex.Message)
            End Try

            Dim dtExlObj As DataTable
            Dim ExlObj As New ExcelObject(strPath & strFile)
            Try
                dtExlObj = ExlObj.GetSchema()
                For Each DrExl As DataRow In dtExlObj.Rows
                    If InStr("__" & LCase(Trim(DrExl("TABLE_NAME"))) & "__", "_xlnm#_filterdatabase") > 0 OrElse InStr("__" & LCase(Trim(DrExl("TABLE_NAME"))) & "__", "print_area") > 0 Then Continue For
                    Select Case Trim(DrExl("TABLE_NAME").ToString())
                        Case "Sheet1$"
                            dtTemp = ExlObj.ReadTable(Trim(DrExl("TABLE_NAME")))
                        Case Else
                    End Select
                Next
                If IsNothing(dtTemp) Then
                    ErrorCode2Msg("Invalid File! ")
                End If
                ExlObj.CloseConnection()
                dtExlObj = Nothing : ExlObj = Nothing
            Catch
                ErrorCode2Msg(" ERROR while reading Data ")
                ExlObj.CloseConnection()

            End Try

            ' ----- Import Data -----
            If Not dtTemp Is Nothing Then

                ' ----- Get Overheads -----
                sQry = " Select gdOver.pGenRowID, gdOver.MainDescr " & vbNewLine & _
                    " From GenMst gdOver " & vbNewLine & _
                    " Where gdOver.GenID = '596' And gdOver.recEnable = 1 "
                Dim ds = CommonFxn.GetData(sQry)
                Dim dtOverhead = ds.Tables(0)
                ' -------------------------

                If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then ErrorCode2Msg("Unable To Connect To The Database") : Exit Sub

                For i = 0 To dtTemp.Rows.Count - 1
                    sQuotationID = CommonFxn.GenerateNewID("VendorQuotation")

                    sQry = "Declare @LocID char(3);" & vbNewLine & _
                        "Declare @pRowID Char(10);" & vbNewLine & _
                        "Set @LocID = '" & CommonFxn.ApplicationValues.Item("Location") & "'; " & vbNewLine & vbNewLine

                    sQry &= "If Not Exists(Select * From VendorQuotation q Where q.EnqHdrID = '" & Trim(dtTemp.Rows(i)("EnqID")) & "' " & _
                        " And q.VendorID = '" & Trim(dtTemp.Rows(i)("VendorID")) & "' And q.ItemID = '" & Trim(dtTemp.Rows(i)("ItemID")) & "' " & _
                        " And ISNULL(q.Size,'') = '" & Trim(dtTemp.Rows(i)("Size")) & "' And ISNULL(q.Color,'') = '" & Trim(dtTemp.Rows(i)("Color")) & "') " & vbNewLine & _
                        "Begin " & vbNewLine

                    sQry &= vbTab & "Insert Into VendorQuotation (pRowID, LocID, VendorID, SentDate, EnqHdrID, ItemID, Price, " & _
                        " Remark, Size, Color, Material, recUser, recAddUser, ValidTill)" & vbNewLine & _
                        vbTab & "Values (" & _
                        " '" & sQuotationID & "'," & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & Trim(dtTemp.Rows(i)("VendorID")) & "'," & _
                        " NULL," & _
                        " '" & Trim(dtTemp.Rows(i)("EnqID")) & "'," & _
                        " '" & Trim(dtTemp.Rows(i)("ItemID")) & "'," & _
                        " '" & Converts.ToString(dtTemp.Rows(i)("Price")) & "'," & _
                        " '" & Converts.ToString(dtTemp.Rows(i)("Remark")) & "'," & _
                        " '" & Converts.ToString(dtTemp.Rows(i)("Size")) & "'," & _
                        " '" & Converts.ToString(dtTemp.Rows(i)("Color")) & "'," & _
                        " '" & Converts.ToString(dtTemp.Rows(i)("Material")) & "'," & _
                        " '" & CommonFxn.User.ID & "'," & _
                        " '" & CommonFxn.User.ID & "'," & _
                        " NULL" & vbNewLine & _
                        ")" & vbNewLine

                    For j = 0 To dtOverhead.Rows.Count - 1
                        sValue = Converts.ToString(dtTemp.Rows(i)(dtOverhead.Rows(j)("MainDescr")))
                        sQry &= " Select @pRowID = @LocID + RIGHT( '0000000000' + CONVERT ( VARCHAR,(ISNULL(max(substring(prowId,4,7)),0)+ 1)),7) From VendorQuotationOverhead " & vbNewLine
                        sQry &= " Insert Into VendorQuotationOverhead (pRowID, LocID, QuotationHdrID, VendorOverheadID, Value, recUser, recAddUser) " & vbNewLine & _
                                            " Values (@pRowID, @LocID, '" & sQuotationID & "', '" & dtOverhead.Rows(j)("pGenRowID") & "', '" & sValue & "', " & _
                                            " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' "
                        sQry &= ")" & vbNewLine
                    Next

                    sQry &= " End"
                    If CommonFxn.ExecuteQuery(sQry) < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not insert data!")
                        Exit Sub
                    End If
                Next
                CommonFxn.ExecuteQuery("COMMIT TRAN")
            End If
            ' -----------------------

            LoadData()
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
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
                    strQry = "Delete From VendorQuotationOverhead Where QuotationHdrID = '" & arrChk(0) & "' "
                    intJobDone = CommonFxn.ExecuteQuery(strQry)
                End If

                If intJobDone >= 0 Then
                    strQry = "Delete From VendorQuotation Where pRowID = '" & arrChk(0) & "' "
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
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.QuotationNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('QUOTATIONNAV', QuotationNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
