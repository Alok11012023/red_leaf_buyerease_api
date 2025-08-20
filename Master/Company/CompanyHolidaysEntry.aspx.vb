Namespace BuyerEaseBH

    Partial Class CompanyHolidaysEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Public dtHdr As DataTable
        Public strOptionID, strMainID, strCompanyID, strpRowID, strAuditLog As String
        Public intDtFormat, intMode, intSaveSuccess As Integer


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
            Ajax.Utility.RegisterTypeForAjax(GetType(CompanyHolidaysEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strCompanyID = Trim(Request("CompanyID"))
            strMainID = Trim(Request("MainID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                intMode = 0
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strMainID), 2, 0)
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            Me.Title = "Holiday(s) Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String
            Dim drStyle As DataRow

            ' -- Load Header ------------------------------------------- 
            strQry = "Select ch.pRowID, ch.HolidayDt, ch.HolidayDescr, " & _
               " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ch.recDt) recDt, " & _
               " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ch.recAddDt) recAddDt, " & _
               " ISNULL(um.UserName,'') As recUserName " & _
               " From CompanyHoliday CH " & _
               " Left outer join UserMaster um On um.pUserID = CH.recUser " & _
               " Where CH.pRowID = '" & strpRowID & "'"
            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

            If dtHdr.Rows.Count < 1 Then
                If intMode = 0 Then Return False
                intMode = 1
                strpRowID = ""
                drStyle = dtHdr.NewRow()
                drStyle("pRowID") = ""
                drStyle("HolidayDt") = System.DBNull.Value
                drStyle("HolidayDescr") = ""
                dtHdr.Rows.Add(drStyle)
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011", strMainID), 2, 0)
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If

            btnUpdate.Visible = intMode > 0
            Return True
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry As String
            Dim blnHdrDirty As Boolean

            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = False
            blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "HolidayDescr", Trim(Request("txtHolidayDescr")), blnHdrDirty)
            blnHdrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "HolidayDt", Request("txtDate"), blnHdrDirty, "D")
            ' -----------------------------------------------------------

            ' -- Server-side Validation ---------------------------------
            strQry = "Select HolidayDescr From CompanyHoliday " & _
                " Where pRowID <> '" & strpRowID & "' " & _
                " And HolidayDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HolidayDt"))) & " "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg(ds.Tables(0).Rows(0).Item(0) & " has already being planned for " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HolidayDt"), intDtFormat, True) & "!")
                Exit Sub
            End If

            ' -----------------------------------------------------------

            ' == Save DataTable to Database ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            If blnHdrDirty Then         ' Save Header Information
                If strpRowID = "" Then
                    strpRowID = CommonFxn.GenerateNewID("CompanyHoliday")
                    'Inserting the Data
                    strQry = "Insert into CompanyHoliday (pRowID, LocID, CompanyID, HolidayDescr, HolidayDt, " & _
                        " recDirty, recEnable, recUser) " & _
                        " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "',  " & _
                        " " & IIf(Trim(strCompanyID) = "", "null", "'" & strCompanyID & "'") & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("HolidayDescr")), "'", "''") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HolidayDt"))) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of ComponyHoliday", "CompanyHoliday") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert Holiday record!")
                        Exit Sub
                    End If
                Else
                    strQry = "Update CompanyHoliday Set " & _
                        " HolidayDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("HolidayDescr")), "'", "''") & "', " & _
                        " HolidayDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HolidayDt"))) & ", " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "'"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of ComponyHoliday", "CompanyHoliday") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Holiday record!")
                        Exit Sub
                    End If
                End If
            End If

            CommonFxn.ExecuteQuery("COMMIT TRAN")

            If Not LoadData() Then
                intSaveSuccess = 7
            Else
                intSaveSuccess = 1
            End If
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.CompanyHolidaysEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('COMPANYHOLIDAYSENTRY', CompanyHolidaysEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   var oTxt;" & vbNewLine)

            sbScript.Append("   oTxt = GetObjectByID('txtDate');" & vbNewLine)
            sbScript.Append("   if(oTxt != null && IsBlank(oTxt.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Date of Holiday.'); oTxt.focus(); return false; }" & vbNewLine)

            sbScript.Append("   oTxt = GetObjectByID('txtHolidayDescr');" & vbNewLine)
            sbScript.Append("   if(oTxt != null && IsBlank(oTxt.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Holiday Description.'); oTxt.focus(); return false; }" & vbNewLine)

            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("var oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("if(oForm != null) {" & vbNewLine)
                sbScript.Append("   var oObj = GetParentObjectByID('hdYear');" & vbNewLine)
                sbScript.Append("   if(oObj != null) " & vbNewLine)
                sbScript.Append("       oObj.value = '" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("HolidayDt"), 6) & "';" & vbNewLine)
                sbScript.Append("   oObj = GetParentObjectByID('btnSearchGo');" & vbNewLine)
                sbScript.Append("   if(oObj != null) oObj.click();" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
                sbScript.Append("CloseME();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append(" jsSetWindowPosition(480, 240, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
