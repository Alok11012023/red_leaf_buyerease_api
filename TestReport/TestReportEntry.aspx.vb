Namespace BuyerEaseBH

    Partial Class TestReportEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public ds As DataSet
        Public dtDtl As DataTable

        Public strOptionID, strTRID, strPOTnARowID, strPOTypeID, strPOTypeDescr, strAuditLog As String
        Public intDtFormat, intMode, intSaveSuccess As Int16
        Public blnTestReport, blnShowCompany, blnShowCustomer, blnShowVendor As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(TestReportEntry))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strTRID = Trim(Request("TRID"))
            strPOTnARowID = Trim(Request("POTnARowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            blnTestReport = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "041")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            If Trim(Request("hdTRID")) <> "" Then strTRID = Trim(Request("hdTRID"))

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit();")
            Me.Title = "Test Report"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            '-- Load Test Report Details ------------------------------------------
            strQry = " Select ISNULL(TR.pRowID,'') As pRowID, POTnA.pRowID As POTnARowID, ISNULL(TR.TestRemarks,'') As TestRemarks, " & _
                " ISNULL(TR.TestDt,getdate()) As TestDt, ISNULL(TR.ValidUpto, DateAdd(m, ISNULL(gActivity.numVal4,0), ISNULL(TR.TestDt,getdate()) ) ) As ValidUpto, " & _
                " ISNULL(TR.TestReportName,'') As TestReportName, ISNULL(TR.FileExtn,'') As FileExtn, ISNULL(TR.TestStatus,0) As TestStatus, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(ISNULL(TR.FileExtn,''))),'') As FileIcon, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo, " & _
                " ISNULL(POHdr.IIPONo,'') As IIPONo, ISNULL(POHdr.pRowID,'') As POID, POHdr.POType," & _
                " POStatus = (Case When Convert(int,POHdr.Status) = 0 Then POItemHdr.Status Else Convert(int,POHdr.Status) End), " & _
                " ISNULL(POHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(POHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(shMR.UserName,'') As MR, " & _
                " ISNULL(POHdr.QRID,'') as QRID, ISNULL(shQR.UserName,'') As QR, " & _
                " ISNULL(POHdr.QPAID,'') as QPAID, ISNULL(shQPA.UserName,'') As QPA, " & _
                " POHdr.ReciptDate, POHdr.BuyerPODt, POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, " & _
                " POItemDtl.EndDt, POTnA.EstimatedDt As TnATargetDt, POTnA.ActualDt As TnAActualDt, " & _
                " ISNULL(POTnA.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, ISNULL(gActivity.numVal4,0) As RetnPeriod, " & _
                " ISNULL(POItemHdr.pRowID,'') as POHdrRowID, ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef, " & _
                " ISNULL(POItemHdr.ItemID,'') As SetItemID, POItemHdr.Qty As SetQty, " & _
                " ISNULL(POItemHdr.ItemSet,'') As ItemSet, ISNULL(itmSet.ItemNo,'') As SetItemNo, " & _
                " ISNULL(POItemDtl.pRowID,'') as PODtlRowID, ISNULL(POItemDtl.ItemID,'') as ItemID, POItemDtl.QtySet, POItemDtl.OrderQty, " & _
                " ISNULL(POItemHdr.ColorID,'') As SetColorID, ISNULL(gdHdrClr.MainDescr,'') As SetColorDescr, " & _
                " ISNULL(POItemDtl.ColorID,'') As ColorID, ISNULL(genClr.MainDescr,'') As ItemColorDescr, " & _
                " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(POItemHdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(DtlItm.ItemDescr,'') As ItemDescr, " & _
                " " & _
                " ISNULL(POItemHdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID, " & _
                " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate, " & _
                " " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",TR.recDt) As recDt, ISNULL(um.UserName,'') As recUserName, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",TR.recAddDt) As recAddDt, ISNULL(umAdd.UserName,'') As recAddUserName, " & _
                " DateDiff( d, TR.ValidUpto, getdate()) As TestExpired, 0 As recDirty, 0 As RemoveFlag, " & _
                " ISNULL(TR.FilePathID,'') As ImagePathID " & _
                " From POTnA " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner join SubTeamHeader shMR ON shMR.pRowID = POHdr.MRTeam " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID " & _
                " Inner Join GenMst gActivity On gActivity.pGenRowID = POTnA.ActivityID " & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = POHdr.QRID " & _
                " Left join SubTeamHeader shQPA ON shQPA.pRowID = POHdr.QPAID " & _
                " Left Join ItemMst itmSet on itmSet.pRowID = POItemHdr.ItemID " & _
                " Left Join ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
                " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                " Left join GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " Left join POTnATesting TR On TR.POTnARowID = POTnA.pRowID And TR.pRowID = '" & strTRID & "' " & _
                " Left join UserMaster um On um.pUserID = TR.recUser " & _
                " Left join UserMaster umAdd On umAdd.pUserID = TR.recAddUser " & _
                " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = POItemHdr.SOItemDtlID " & _
                " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                " Where POTnA.pRowID = '" & strPOTnARowID & "' "
            ds = CommonFxn.GetData(strQry)
            dtDtl = ds.Tables(0)
            If dtDtl.Rows.Count < 1 Then Return False
            '---------------------------------------------------------------------

            '-- Set Audit Trail --------------------------------------------------
            If Trim(dtDtl.Rows(0).Item("pRowID")) <> "" Then
                strTRID = dtDtl.Rows(0).Item("pRowID")

                ' Audit Trail
                strAuditLog = "Created on " & Format(dtDtl.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                strAuditLog &= " by " & Trim(dtDtl.Rows(0).Item("recAddUserName"))
                If dtDtl.Rows(0).Item("recAddDt") < dtDtl.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtDtl.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                    strAuditLog &= " by " & Trim(dtDtl.Rows(0).Item("recUserName"))
                End If
            End If
            '---------------------------------------------------------------------

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtDtl.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            '------------------------------------------------------------------

            '-- Set Mode ---------------------------------------------------------
            If Trim(dtDtl.Rows(0).Item("pRowID")) = "" Then
                If Not blnTestReport Then Return False
                intMode = 1
            Else
                intMode = IIf(blnTestReport, 2, 0)
            End If
            '---------------------------------------------------------------------
            inpfileup.Visible = intMode > 0
            btnUpdate.Visible = intMode > 0
            Return True
        End Function
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strFile, strFileName, strFileExtn, strSourceFile, strDestFile, xtr() As String
            Dim blnDirty As Boolean
            strFile = ""
            ' -- Get File Details ------------------------------------------------
            blnDirty = GetFormValues()
            If Not blnDirty And Trim(inpfileup.PostedFile.FileName) = "" Then Exit Sub
            ' --------------------------------------------------------------------

            ' -- Get File Details ------------------------------------------------
            strFileName = "" : strFileExtn = ""
            If Trim(inpfileup.PostedFile.FileName) <> "" Then
                strFile = inpfileup.PostedFile.FileName
                xtr = Split(strFile, "\")
                strFileName = Trim(xtr(UBound(xtr)))
                xtr = Split(strFileName, ".")
                If Trim(dtDtl.Rows(0).Item("TestReportName")) = "" Then dtDtl.Rows(0).Item("TestReportName") = Trim(xtr(0))
                strFileExtn = Trim(xtr(UBound(xtr)))
            End If
            ' --------------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            If Trim(strTRID) = "" Then
                strTRID = CommonFxn.GenerateNewID("POTnATesting")
                strQry = " Insert Into POTnATesting ( pRowID, LocID, POTnARowID, TestDt, ValidUpto, " & _
                    " TestStatus, TestReportName, TestRemarks, FileExtn, recUser, recAddUser, FilePathID) " & _
                    " Values ( '" & strTRID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strPOTnARowID & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("TestDt"))) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("ValidUpto"))) & ", " & _
                    " " & dtDtl.Rows(0).Item("TestStatus") & ", " & _
                    " '" & Replace(dtDtl.Rows(0).Item("TestReportName"), "'", "''") & "', " & _
                    " '" & Replace(dtDtl.Rows(0).Item("TestRemarks"), "'", "''") & "', " & _
                    " '" & Trim(strFileExtn) & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "'," & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'") & ")"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Insert Test Report Details!")
                    Exit Sub
                End If
            Else
                strQry = " Update POTnATesting Set " & _
                    " TestDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("TestDt"))) & ", " & _
                    " ValidUpto = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl.Rows(0).Item("ValidUpto"))) & ", " & _
                    " TestStatus = " & dtDtl.Rows(0).Item("TestStatus") & ", " & _
                    " TestReportName = '" & Replace(dtDtl.Rows(0).Item("TestReportName"), "'", "''") & "', " & _
                    " TestRemarks = '" & Replace(dtDtl.Rows(0).Item("TestRemarks"), "'", "''") & "', " & _
                    " " & IIf(Trim(strFileExtn) = "", "", " FileExtn = '" & Trim(strFileExtn) & "', ") & " " & _
                    " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                    " " & IIf(strFile <> "", ", FilePathID = " & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'"), "") & _
                    " Where pRowID = '" & strTRID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update Test Report Details!")
                    Exit Sub
                End If
            End If
            ' --------------------------------------------------------------------

            ' -- Upload Image ----------------------------------------------------
            'strDestFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "TestReport\"

            ' following line is added in place of previous commented line to support alternate path of Output and community folder, 
            ' Added by Mohit on 24 Jun 2015 for Indian Inc
            strDestFile = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(CommonFxn.AlternateFilePathToken)) & "TestReport\"

            If Trim(inpfileup.PostedFile.FileName) <> "" Then
                strFile = strDestFile & strTRID & "." & strFileExtn
                Try
                    inpfileup.PostedFile.SaveAs(strFile)
                Catch ex As Exception
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg(ex.Message)
                End Try
            End If
            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")

            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg("")
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
        Private Function GetFormValues() As Boolean
            Dim blnDirty As Boolean
            blnDirty = False
            blnDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "TestDt", Trim(Request("txtTestDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "ValidUpto", Trim(Request("txtValidUpto")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "TestReportName", Trim(Request("txtTestReportName")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "TestStatus", Val(Request("hdTestStatus")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtDtl.Rows(0), "TestRemarks", Trim(Request("txtTestRemarks")), blnDirty)
            Return blnDirty
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.TestReportEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('POTESTREPORTENTRY', TestReportEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- Calculate Validity ----------------------------------------------
            sbScript.Append("function CalcValidUpto() {" & vbNewLine)
            sbScript.Append("   var oTxt, oHD2, sVal, iMth = " & Val(dtDtl.Rows(0).Item("RetnPeriod")) & ";" & vbNewLine)
            sbScript.Append("   oTxt = GetObjectByID('txtTestDt');" & vbNewLine)
            sbScript.Append("   oHD2 = GetObjectByID('hdTestDt2');" & vbNewLine)
            sbScript.Append("   if(oTxt == null || oHD2 == null) return;" & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   ValidatingDateField(oTxt, 0, 'hdTestDt', 0, 1); " & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   if(allTrim(oTxt.value) == allTrim(oHD2.value)) return;" & vbNewLine)
            sbScript.Append("   oHD2.value = oTxt.value;" & vbNewLine)
            sbScript.Append("     " & vbNewLine)
            sbScript.Append("   // ------ Calculate Validity -------------------------------------------------" & vbNewLine)
            sbScript.Append("   sVal = jsDateAdd(oTxt.value, iMth, 1, 0);" & vbNewLine)
            sbScript.Append("   SetValueByID('txtValidUpto', '', sVal); SetValueByID('hdValidUpto', '', sVal);" & vbNewLine)
            sbScript.Append("   // ---------------------------------------------------------------------------" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Put Report Name -------------------------------------------------
            sbScript.Append("function putfilepath() {" & vbNewLine)
            sbScript.Append("   var i, xFile, xst;" & vbNewLine)

            sbScript.Append("   xFile = GetValueByID('inpfileup');" & vbNewLine)
            sbScript.Append("   if(IsBlank(xFile)) return; // && IsBlank(document.Form1.txtTestReportName.value))" & vbNewLine)

            sbScript.Append("   xst = xFile.split('\\');" & vbNewLine)
            sbScript.Append("   xFile = xst[xst.length-1];" & vbNewLine)
            sbScript.Append("   xst = xFile.split('.');" & vbNewLine)
            sbScript.Append("   for(i=0, xFile='';i<xst.length-1;i++) xFile += ( IsBlank(xFile) ? '' : '.') + xst[i];" & vbNewLine)
            sbScript.Append("   SetValueByID('txtTestReportName','', xFile);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   var oTxt;" & vbNewLine)

            sbScript.Append("   oTxt = GetObjectByID('txtTestDt');" & vbNewLine)
            sbScript.Append("   if(oTxt != null && IsBlank(oTxt.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Test Report Date.'); oTxt.focus(); return false; }" & vbNewLine)

            sbScript.Append("   oTxt = GetObjectByID('txtValidUpto');" & vbNewLine)
            sbScript.Append("   if(oTxt != null && IsBlank(oTxt.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Test Report Validity.'); oTxt.focus(); return false; }" & vbNewLine)

            sbScript.Append("   oTxt = GetObjectByID('txtTestRemarks');" & vbNewLine)
            sbScript.Append("   if(getInteger(GetValueByID('hdTestStatus')) > 0 && oTxt != null && IsBlank(oTxt.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Test Report Remarks.'); oTxt.focus(); return false; }" & vbNewLine)

            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("var oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("if(oForm != null) {" & vbNewLine)
                sbScript.Append("   var oObj = GetParentObjectByID('hdTRRowID');" & vbNewLine)
                sbScript.Append("   if(oObj != null) { " & vbNewLine)
                sbScript.Append("       oObj.value = '" & strTRID & "';" & vbNewLine)
                sbScript.Append("       oObj = GetParentObjectByID('btnSearchGo');" & vbNewLine)
                sbScript.Append("       if(oObj != null) oObj.click();" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
                sbScript.Append("CloseME();" & vbNewLine)
            End If
            If intMode > 0 Then
                sbScript.Append("   var oObj = GetObjectByID('txtTestRemarks');" & vbNewLine)
                sbScript.Append("   if(oObj != null) oObj.focus();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(720, 560, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
