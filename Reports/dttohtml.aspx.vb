Imports System.DataType

Namespace BuyerEaseBH
    Partial Class dttohtml
        Inherits System.Web.UI.Page

#Region " Initialization "
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Dim RepFxn As ReportFxn
        Dim POFxn As POClass

        Public ds, dsTemp, dsTemp1, dsNewPOA, dsReport1 As DataSet
        Public dtReport, dtUserColumnHdr, dt1, dt2, dtFormConfig As DataTable

        Public strRptOpt, strRepoID, strReportName, strUReportName, strSelectionCriteria, strSetText, strFullSetText, strSearchID, strSearchText, strSearchGo, strOrderByString, strReportFooter, strMoreCriteria, arrMoreCriteria(), strFooter, strOptionID, strUserTeam As String
        Public strGenID, strMainID, strWindowFormat, strMailTo, strURepID, strEmailError As String
        Public intDtFormat, intReportMode, intReportAction, strdt, intColCount, intLoop, intViewType As Integer
        Public strParamCriteria, SelCriteria As String
        Public blnFilterApplicable, blnFieldPickerApplicable, blnFurSel, blnTnA, blnHeaderFreeze As Boolean
        Public fw As System.IO.StreamWriter
        Public strPath, strFile, strFurtherSel, strSelectionCriteria1, SummarySel As String
        Public strXValue1, strXValue2, strXValue3, strValue, Summary, ShipSel, Ship As String
        Public strmore(120), arrParamString() As String
        Public intSkipSelSetting, intDONOTLoadSelSetting, i As Integer
        Public strHelpContent, strMailRptName As String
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
            Ajax.Utility.RegisterTypeForAjax(GetType(dttohtml))

            Dim strRedirectPath, strAttachment, strBody, strMailRowID, strTemp() As String

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strGenID = "" : strMainID = "" : strWindowFormat = "" : strHelpContent = "" : strFurtherSel = "" : strValue = ""

            intSkipSelSetting = Val(Request("SkipSelSetting"))
            intDONOTLoadSelSetting = Val(Request("DONOTLoadSelSetting"))
            strRepoID = Trim(Request("ParamInfo"))          'Report ID
            strRptOpt = Trim(Request("OptionID"))

            strSelectionCriteria = FrontObject.FixURL(Trim(Request("setDefValue")))
            strSetText = FrontObject.FixURL(Trim(Request("SetText")))
            strFullSetText = FrontObject.FixURL(Trim(Request("FullSetText")))
            strSearchID = Trim(Request("SearchID"))               ' Default text in HTC
            strSearchText = Trim(Request("SearchText"))
            strSearchGo = Trim(Request("SearchGo"))
            strMoreCriteria = FrontObject.FixURL(Trim(Request("MoreCriteria")))
            strURepID = Trim(Request("URepID"))             'On Demand Report Generation
            strUReportName = FrontObject.FixURL(Trim(Request("URepName"))).Replace("Selection Criteria - ", "")

            intReportMode = Val(Request("ReportMode"))          ' 0 - Display on Screen; 1 - Print; 6 - CSV; 7 - HTML; 8 - Excel; 9 - Doc
            intReportAction = Val(Request("ReportAction"))      ' 0 - Nothing; 8 - Email
            strMailTo = Trim(Request("MailTo"))
            strParamCriteria = Trim(Request("strParamCriteria"))
            SelCriteria = Trim(Request("SelCriteria"))
            strReportFooter = FrontObject.FixURL(Trim(Request("ReportFooter")))
            strdt = Val(Trim(Request("SelDate")))

            strXValue1 = Trim(Request("XValue1"))
            strXValue2 = Trim(Request("XValue2"))
            strXValue3 = Trim(Request("XValue3"))
            intColCount = Val(Trim(Request("intDisplayCol")))
            SummarySel = Trim(Request("SummaryOn"))
            ShipSel = Trim(Request("ShipStatus"))

            intViewType = Val(Trim(Request("ViewType")))                '0 - General; 1 - Additional Dashboard / TV Screen (Kiosk)

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            '========== Checking for TnA Rights =======================================
            blnTnA = CommonFxn.GetOption(Trim(Mid(strRptOpt, 1, 6)) & "052")
            '==========================================================================

            ' -- Adding a Combo in MIS082 Report -------------------------
            blnFurSel = True
            strValue = "Customer~1|Customer Department~2|Buyer~3" & "|Vendor~11|Vendor Contact~12" _
                & "|Team~21|MR~23|QR~24|LR~25|QPA~26" & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                & "|Product Category~36|Product~38" & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43"
            '------------------------------------------------------------

            If Not CommonFxn.CheckUserState(Request.RawUrl, strRptOpt, True) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            ' -- Initialize Variables -------------------------------------
            arrParamString = strSelectionCriteria.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            arrMoreCriteria = strMoreCriteria.Split("|")
            If arrMoreCriteria.Length < 10 Then ReDim Preserve arrMoreCriteria(9)
            ' -------------------------------------------------------------

            ' -- On Demand Report Generation ------------------------------
            SetRepConfigVars()
            ' -------------------------------------------------------------
            strMailRptName = strUReportName
            ' ----- Update Param String -----------------------------------
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            '------------------------------------------------------------
            blnHeaderFreeze = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~72")) > 0 AndAlso UCase(Trim(CommonFxn.User.Browser)) <> "EXPLORER"
            dtUserColumnHdr = FrontObject.GetUserColumn(Trim(strRepoID), strOrderByString, strURepID, strRptOpt, , False)
            RepFxn = New ReportFxn(CommonFxn, strRepoID, strSelectionCriteria, intReportMode, dtUserColumnHdr)
            ' -- Generate Report -----------------------------------------------------
            If Mid(strRepoID, 1, 3) = "GEN" Then
                strTemp = Mid(strRepoID, 4, 15).Split("|")
                If strTemp.Length < 2 Then ReDim Preserve strTemp(1)
                strGenID = strTemp(0) : strMainID = strTemp(1)

                dtReport = RepFxn.GeneralMasterListing(strGenID, strMainID)
                strWindowFormat = FrontObject.RetrieveInfo("GenDef", "GenID = '" & strGenID & "' ", "WindowFormat")
                blnFilterApplicable = False

            ElseIf Mid(strRepoID, 1, 4) = "TEAM" Then
                strGenID = Mid(strRepoID, 5, 2)
                dtReport = RepFxn.TeamListing(strGenID)
                blnFilterApplicable = False

            ElseIf Mid(strRepoID, 1, 4) = "ASSO" Then ' Associate Listing
                strGenID = Mid(strRepoID, 5, 2)
                dtReport = RepFxn.AssociateListing(strGenID)
                blnFilterApplicable = True

            ElseIf Mid(strRepoID, 1, 4) = "AADD" Then ' Associate Address Listing
                strGenID = Mid(strRepoID, 5, 2)
                dtReport = RepFxn.AssociateAddressListing(strGenID)
                blnFilterApplicable = True


            ElseIf Mid(strRepoID, 1, 4) = "ACON" Then ' Associate Contact Listing
                strGenID = Mid(strRepoID, 5, 2)
                dtReport = RepFxn.AssociateContactListing(strGenID)
                blnFilterApplicable = True

            ElseIf strRepoID = "MIS081" Then                'PO Analysis New
                dsNewPOA = RepFxn.OrderAnalysis()
                strHelpContent = "true"
                blnFilterApplicable = True
            ElseIf strRepoID = "MIS082" Then                  ' Order Analysis Summary
                dsReport1 = RepFxn.OrderSummaryReport()
                blnFilterApplicable = True
                Summary = Replace(RepFxn.strSummary, ",", "|")
                Ship = Replace(RepFxn.strShipStatus, ",", "|")
            ElseIf strRepoID = "MIS083" Then                ' Order Analysis Details
                OrderSelUpdate()
                OrderSummaryDrillDown()
                blnFilterApplicable = True
            ElseIf strRepoID = "ADMDA1" Then
                dsReport1 = RepFxn.DataAuditReport()
                blnFilterApplicable = True
                'dtReport = RepFxn.OrderDetailReport()
                'blnFilterApplicable = True
                'ElseIf strRepoID = "MIS082" Then                  ' PO Analysis Summary
                '    dtReport = RepFxn.POSummaryReport(SelCriteria, strParamCriteria)
                '    strFooter = RepFxn.strSelectionString
                '    blnFilterApplicable = True
                '    ' 'MakeSpecialReportSummary(strParamCriteria, SelCriteria)
                'ElseIf strRepoID = "MIS083" Then                ' PO Analysis Detail
                '   dtReport = RepFxn.OrderDetailReport(SelCriteria, strdt)
                '   dtReport = RepFxn.PODetailReport(SelCriteria, strParamCriteria)
                '    strFooter = RepFxn.strSelectionString
                ' 'dtReport = MakeSpecialReportDetails(strParamCriteria, SelCriteria)
                '    blnFilterApplicable = True
            ElseIf strRepoID = "071" Then      'Report Configuration Listing
                dtReport = RepFxn.ReportConfigurationListing()
                blnFilterApplicable = True
            Else
                blnFilterApplicable = IIf(intSkipSelSetting > 0, False, True)
                Select Case strRepoID
                    Case "011"                  ' Style Library Listing
                        dtReport = RepFxn.StyleLibraryListing011()

                    Case "011T"                 ' Style - Test Report Listing
                        dtReport = RepFxn.POTestReportForAStyle011T()

                    Case "012045"               ' PO Exception Reporting
                        dtReport = RepFxn.ExceptionReportingPO()

                    Case "012047"               ' SR Exception Reporting
                        dtReport = RepFxn.ExceptionReportingSR()

                    Case "012048"              ' Task to-do Exception Reporting
                        dtReport = RepFxn.ExceptionReportingTaskToDo()

                    Case "212045"              ' ALL PO Exception Reporting
                        dtReport = RepFxn.ExceptionReportingALLPO

                    Case "212047"              ' ALL SR Exception Reporting
                        dtReport = RepFxn.ExceptionReportingALLSR

                    Case "016"                  ' SR Listing
                        dtReport = RepFxn.SRListing016()

                    Case "301069000"            ' EDI Listing
                        dtReport = RepFxn.EDIListing301069000(arrMoreCriteria(0), arrMoreCriteria(1), arrMoreCriteria(2))

                    Case "017", "017PO", "017IL"        ' PO Listing
                        dtReport = RepFxn.POListing017()
                    Case "403026000"        ' Requisition Listing
                        dtReport = RepFxn.RequisitionListing403026000()

                    Case "VPO_01L", "VPO_11L", "VPO_31L", "VPO_36L"    ' VPO Listing - (01)Supplier PO , (11)Process Order , (31)Job Work Order , (36)Internal Work Order 
                        Dim frmDashBoard As String = Request("isTransit")
                        If frmDashBoard = "Yes" Then
                            dtReport = RepFxn.VPOListing(strRepoID.Substring(4, 2), True)
                        Else
                            dtReport = RepFxn.VPOListing(strRepoID.Substring(4, 2), False)
                        End If
                        strMailRptName = IIf(strRepoID = "VPO_01L", "Supplier Order Listing", IIf(strRepoID = "VPO_11L", "Process Order Listing", IIf(strRepoID = "VPO_31L", "Job Work Order Listing", "Internal Work Order Listing")))
                    Case "VPO_InvL"
                        dtReport = RepFxn.VPOInvoiceListing()
                    Case "018POL"               ' Product Offer Listing
                        dtReport = RepFxn.ProductOfferListing018()

                    Case "EnqL"                 ' Enquiry Listing
                        dtReport = RepFxn.EnquiryListing()

                    Case "402032000"                 ' Vendor Enquiry Listing
                        dtReport = RepFxn.VendorEnquiryListing()

                    Case "016SIL"               ' Sample Invoice Listing
                        dtReport = RepFxn.SampleInvoiceListing016()

                    Case "117", "117PO"         ' Purchase Order - Price Comparision
                        dtReport = RepFxn.POPriceListing117()
                        blnFilterApplicable = False

                    Case "119", "119PO"         ' PO Test Report Status
                        dtReport = RepFxn.POTestReportListing119()

                    Case "217", "217PO"         ' PO Tracking
                        dtReport = RepFxn.POTracking217()

                    Case "217QA"                ' PO QA MIS
                        dtReport = RepFxn.POTracking217QA()

                    Case "218"                  ' pre Production
                        dtReport = RepFxn.POTracking218()

                    Case "219", "219PO"         ' PO Modification Log
                        dtReport = RepFxn.POModificationLog219()

                    Case "221"                  ' PO Tracking (Extended) For CAZ
                        dtReport = RepFxn.POTracking221()

                    Case "317"                  '  PO History
                        dtReport = RepFxn.POHistory317()

                    Case "019"
                        dtReport = RepFxn.POvsShipmentListing()
                    Case "070"
                        dtReport = RepFxn.POvsVendorPOListing()

                    Case "343", "344"           ' Production & Procurement Activity
                        dtReport = RepFxn.Production_Procurement_Status()
                        '------------------------------------------------------------

                    Case "STK076"               ' Stock Statement - FG
                        dtReport = RepFxn.StockStatement076()

                    Case "STK077"               ' Stock Statement - RM
                        dtReport = RepFxn.StockStatement077()

                    Case "MatAllocL"            ' Material Allocation For MRP
                        dtReport = RepFxn.MaterialAllocation()

                        '------------------------------------------------------------

                    Case "096"
                        dtReport = RepFxn.CommentLog096()

                    Case "120", "120A"          ' QR Inspection Listing
                        If strRepoID = "120A" Then
                            dtReport = RepFxn.QRInspectionListing120A()
                        Else
                            dtReport = RepFxn.QRInspectionListing120()
                        End If

                    Case "220"                  ' QR Inspection Calendar
                        dtReport = RepFxn.QRInspectionCalendar220()

                    Case "021"                  ' Invoice Listing
                        dtReport = RepFxn.InvoiceListing021()

                    Case "022", "022LC"                  ' 022-Payment Listing, 022LC - LC Payment Listing
                        dtReport = RepFxn.GeneratePaymentListing()

                    Case "022C"                 ' Commision Listing
                        dtReport = RepFxn.GenerateCommissionListing()

                    Case "023"                  ' Shipping Consolidation Listing
                        dtReport = RepFxn.VesselListing023()

                    Case "DN01"                 ' Debit Note Listing
                        dtReport = RepFxn.DebitNoteListingDN01()

                    Case "025"                  ' Claim Listing
                        dtReport = RepFxn.GenerateClaimListing()

                        'Case "025W"            ' Warehouse Listing
                        '    dtReport = RepFxn.GenerateClaimWarehouseListing()
                    Case "LIS_ST"                  ' Shipment Tracking Listing
                        dtReport = RepFxn.ShipmentTrackingListing()

                    Case "ModLog_ST"                  ' Modification Log Shipment Tracking
                        dtReport = RepFxn.ModificationLog_ShipmentTracking()

                    Case "QI018"                ' Quality Issue Listing
                        dtReport = RepFxn.GenerateQIListing()

                    Case "0280"                 ' PO Final (AWB) Consolidation Listing
                        dtReport = RepFxn.POVesselListing0280()

                    Case "0282"                 ' PO Initial Consolidation Listing
                        dtReport = RepFxn.POVesselListing0282()

                    Case "127"                  ' Compliance Audit Listing
                        dtReport = RepFxn.ComplianceAudit127(strMoreCriteria)

                    Case "108"                  ' Inspection Level Listing
                        dtReport = RepFxn.InspectionLevelListing()
                        blnFilterApplicable = False

                    Case "109"                  ' Quality Level Listing
                        dtReport = RepFxn.QualityLevelListing()
                        blnFilterApplicable = False

                    Case "110"                  ' Material Listing
                        dtReport = RepFxn.MaterialListing110(arrMoreCriteria(0), arrMoreCriteria(1))
                        blnFilterApplicable = False

                    Case "CUSTDEPT"             ' Customer Department Listing
                        dtReport = RepFxn.CustomerDepartmentListing()

                    Case "USER"                 ' User Master Report
                        dtReport = RepFxn.UserMasterListing()
                        blnFilterApplicable = False

                        'Case "MIS080"              ' Order Execution Time Cycle
                        '    'dtReport = RepFxn.OrderExecutionCheck()
                        '    dtReport = RepFxn.OrderExecution()
                        '    strFooter = RepFxn.strSelectionString
                    Case "EMAILLOG"              ' User Master Report
                        dtReport = RepFxn.EMailLogFile()
                        blnFilterApplicable = True
                    Case "COSTSHEET"              ' User Master Report
                        dtReport = RepFxn.LoadCostSheet()
                        blnFilterApplicable = True
                    Case "VPO_PDTL"              ' Payment Details Listing
                        dtReport = RepFxn.VPO_PaymentDtl_Listing()
                        strReportName = "Payment Details Listing"
                        blnFilterApplicable = True
                    Case "ARTICLE39L"              ' Article Issue/Receive Listing
                        strReportName = "Issue Listing"
                        dtReport = RepFxn.Article39_Listing()
                        blnFilterApplicable = True
                    Case "ARTICLE40L"              ' Article Issue/Receive Listing
                        strReportName = "Receive Listing"
                        dtReport = RepFxn.Article40_Listing()
                        blnFilterApplicable = True
                    Case "MRP_14"              ' MRP Consumption Monitoring
                        strReportName = "MRP Consumption Monitoring"
                        dtReport = RepFxn.MRPConsumptionMonitoring()
                        blnFilterApplicable = True
                    Case "GT"              ' Group Testing Report
                        strReportName = "Group Testing Report"
                        dtReport = RepFxn.GroupTesting()
                        blnFilterApplicable = True
                    Case "OFFLINELOG"              ' Offline Access History
                        strReportName = "Offline Access History"
                        dtReport = RepFxn.OFFLINELOG()
                        blnFilterApplicable = True
                End Select
            End If

            If strRepoID <> "MIS083" Then strReportName = RepFxn.ReportName

            ' ------------------------------------------------------------------------

            'Load data from User Reports
            If Trim(strURepID) <> "" Then
                strReportName = FrontObject.RetrieveInfo("UserReports", "pRowID = '" & Trim(strURepID) & "'", "RepName")
                strReportFooter = FrontObject.RetrieveInfo("UserReports", "pRowID = '" & Trim(strURepID) & "'", "ReportFooter")
            End If
            If Trim(strUReportName) = "" Then strUReportName = strReportName
            strReportName = strUReportName
            ' ------------------------------------------------------------------------

            If strRepoID = "MIS082" Or strRepoID = "MIS083" Or strRepoID = "ADMDA1" Then
                blnFieldPickerApplicable = FrontObject.RetrieveInfo("sysRepConfigPO", "RepID = '" & strRepoID & "' ", "Count(*)") > 0
            Else
                blnFieldPickerApplicable = FrontObject.RetrieveInfo("sysRepConfig", "RepID = '" & strRepoID & "' ", "Count(*)") > 0
            End If
            If blnFieldPickerApplicable Then GetUserConfig()

            '' SetRepConfig()

            ' ----- Work on Report Mode - Download Files or Send Mail ----------------
            If Mid(strRepoID, 1, 3) = "218" Then                ' Pre-Production Report
                MakeExcelFile218()

            ElseIf intReportMode > 5 Then       ' 0 - Display on Screen; 1 - Print; 6 - CSV; 7 - HTML; 8 - Excel; 9 - Doc
                strAttachment = MakeFile()

                If intReportAction <> 0 Then       ' Email

                    Dim MailObj As New SendingMails(CommonFxn)
                    If Trim(strMailTo) <> "" Then
                        strAttachment = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) _
                            & "Temp\" & strAttachment
                        strBody = "This is an automatic generated email.  Please do not reply to this.<br /><br />Thanks & Regards."

                        If Not MailObj.SendMail("", CommonFxn.User.Name, Trim(strMailTo), strReportName, strBody, strAttachment, False) Then
                            strEmailError = "Error in sending the mail!<br />" & CommonFxn.ErrObj.ErrorMessage
                        Else
                            strEmailError = "Mail for '" & strReportName & "' has being sent to " & Trim(strMailTo)
                        End If
                        Exit Sub
                    Else
                        strAttachment = IIf(strAttachment <> "", "Temp\" & strAttachment, "")
                        strMailRowID = MailObj.DraftMail(strReportName, strReportName, strAttachment)
                        strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Email/SendEmail.aspx?OptionId=" & strRptOpt & "&pRowID=" & strMailRowID & "&Mode=1&Param=&URepID=" & strRepoID & "&URepName=" & strMailRptName & "&Attach=" & strAttachment & ""
                    End If
                Else    ' Download CSV, HTML, Excel, Doc
                    strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/" & strAttachment
                End If
                Response.Redirect(strRedirectPath)
            End If
            ' ------------------------------------------------------------------------

            If intViewType < 1 AndAlso (intReportMode <= 5 And InStr("__212__218__", strRepoID) < 1) Then MakeMenu()

            Me.Title = strReportName
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("dttohtml")
            BuildClientSideScript()
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function

#Region " Make Menu "
        Private Sub MakeMenu()
            Dim intLoop As Integer
            Dim dr As DataRow

            ' ------ Load an Empty Data Table -----------------------------------------
            ds = CommonFxn.GetData("Select 0 As id, 0 As Parent_ID, Space(255) As Title, " & _
                " Space(255) As URL, Space(255) As Image, 0 As Sequence Where 1=2 ")
            ' -------------------------------------------------------------------------

            ' ------ Add Help -----------------------------------------------------
            If blnFilterApplicable And Trim(strURepID) = "" And strHelpContent <> "" Then
                dr = ds.Tables(0).NewRow()
                dr("ID") = 99 : dr("Parent_id") = DBNull.Value : dr("Image") = "icon_help.gif" : dr("Sequence") = intLoop + 1
                dr("Title") = "Legends" : dr("URL") = "javascript:jsCallMasterForm(" & Chr(34) & "REPORT_LEGENDS" & Chr(34) & ")"
                ds.Tables(0).Rows.Add(dr)
                intLoop += 1
            End If
            ' -------------------------------------------------------------------------

            ' ------ Add Filter -----------------------------------------------------
            If blnFilterApplicable Then '    And Trim(strURepID) = "" Then
                dr = ds.Tables(0).NewRow()
                dr("ID") = 1 : dr("Parent_id") = DBNull.Value : dr("Image") = "filter.gif" : dr("Sequence") = intLoop + 1
                dr("Title") = "Filter" : dr("URL") = "javascript:OpenReportForm(0,0,0)"
                ds.Tables(0).Rows.Add(dr)
                intLoop += 1
            End If
            ' -------------------------------------------------------------------------

            ' ------ Add Columns -----------------------------------------------------
            If blnFieldPickerApplicable And Trim(strURepID) = "" Then
                If strRepoID <> "MIS081" And strRepoID <> "MIS082" And strRepoID <> "MIS083" Then
                    dr = ds.Tables(0).NewRow()
                    dr("ID") = 2 : dr("Parent_id") = DBNull.Value : dr("Image") = "wizard.gif" : dr("Sequence") = intLoop + 1
                    dr("Title") = "Columns" : dr("URL") = "javascript:FieldPicker()"
                    ds.Tables(0).Rows.Add(dr)
                    intLoop += 1
                End If
            End If
            ' -------------------------------------------------------------------------

            ' ------ Add Print --------------------------------------------------------
            dr = ds.Tables(0).NewRow()
            dr("ID") = 3 : dr("Parent_id") = DBNull.Value : dr("Image") = "print.jpg" : dr("Sequence") = intLoop + 1
            dr("Title") = "Print" : dr("URL") = "javascript:PrintMe()"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            '-------------------------------------------------------------

            ' -------------------------------------------------------------------------
            If strRepoID = "MIS081" Or strRepoID = "MIS082" Or strRepoID = "MIS080" Or strRepoID = "MIS083" Then
                ' ------ Add Exit ---------------------------------------------------------
                dr = ds.Tables(0).NewRow()
                dr("ID") = 9 : dr("Parent_id") = DBNull.Value : dr("Image") = "Exit.ico" : dr("Sequence") = intLoop + 1
                dr("Title") = "Exit" : dr("URL") = "javascript:CloseME()"
                ds.Tables(0).Rows.Add(dr)
                intLoop += 1
                ' -------------------------------------------------------------------------
                '-----------------------------------------------------------------------

                ' ------ Bind Menu --------------------------------------------------------
                FrontObject.CreateC1Menu(MainMenu, ds.Tables(0).DefaultView())
                ' -------------------------------------------------------------------------
                Exit Sub
            End If
            '---------------------------------------------------------------------------

            ' ------ Add Download -----------------------------------------------------
            ' Menu Heading
            dr = ds.Tables(0).NewRow()
            dr("ID") = 4 : dr("Parent_id") = DBNull.Value : dr("Image") = "icon_download.png" : dr("Sequence") = intLoop + 1
            dr("Title") = "Download" : dr("URL") = ""
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' Excel File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 41 : dr("Parent_id") = 4 : dr("Image") = "ms-excel.png" : dr("Sequence") = intLoop + 1
            dr("Title") = "� Excel" : dr("URL") = "javascript:OpenReportForm(1,8,0)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' Document File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 42 : dr("Parent_id") = 4 : dr("Image") = "ms-word.png" : dr("Sequence") = intLoop + 1
            dr("Title") = "� Document" : dr("URL") = "javascript:OpenReportForm(1,9,0)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' CSV File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 43 : dr("Parent_id") = 4 : dr("Image") = "icon_Excel.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "� CSV File" : dr("URL") = "javascript:OpenReportForm(1,6,0)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' HTML File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 44 : dr("Parent_id") = 4 : dr("Image") = "icon_HTML.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "� HTML File" : dr("URL") = "javascript:OpenReportForm(1,7,0)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' XML File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 45 : dr("Parent_id") = 4 : dr("Image") = "icon_XML.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "� XML File" : dr("URL") = "javascript:OpenReportForm(1,10,0)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1
            ' -------------------------------------------------------------------------

            ' ------ Add Email --------------------------------------------------------
            ' Menu Heading
            dr = ds.Tables(0).NewRow()
            dr("ID") = 5 : dr("Parent_id") = DBNull.Value : dr("Image") = "Unread.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "Email" : dr("URL") = ""
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' Excel File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 51 : dr("Parent_id") = 5 : dr("Image") = "ms-excel.png" : dr("Sequence") = intLoop + 1
            dr("Title") = "� Excel" : dr("URL") = "javascript:OpenReportForm(1,8,8)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' Document File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 52 : dr("Parent_id") = 5 : dr("Image") = "ms-word.png" : dr("Sequence") = intLoop + 1
            dr("Title") = "� Document" : dr("URL") = "javascript:OpenReportForm(1,9,8)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' CSV File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 53 : dr("Parent_id") = 5 : dr("Image") = "icon_Excel.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "� CSV File" : dr("URL") = "javascript:OpenReportForm(1,6,8)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' HTML File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 54 : dr("Parent_id") = 5 : dr("Image") = "icon_HTML.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "� HTML File" : dr("URL") = "javascript:OpenReportForm(1,7,8)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            ' XML File
            dr = ds.Tables(0).NewRow()
            dr("ID") = 55 : dr("Parent_id") = 5 : dr("Image") = "icon_XML.gif" : dr("Sequence") = intLoop + 1
            dr("Title") = "� XML File" : dr("URL") = "javascript:OpenReportForm(1,10,8)"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1
            ' -------------------------------------------------------------------------

            ' ------ Add Exit ---------------------------------------------------------
            dr = ds.Tables(0).NewRow()
            dr("ID") = 9 : dr("Parent_id") = DBNull.Value : dr("Image") = "Exit.ico" : dr("Sequence") = intLoop + 1
            dr("Title") = "Exit" : dr("URL") = "javascript:CloseME()"
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1
            '' -------------------------------------------------------------------------
            'Dim blnVendorSpecification = CommonFxn.GetOption("402096039")
            'If strRepoID = "018POL" AndAlso blnVendorSpecification Then
            '    ' ------ Vendor Specific Excel Formate  ---------------------------------------------------------
            '    dr = ds.Tables(0).NewRow()
            '    dr("ID") = 6 : dr("Parent_id") = DBNull.Value : dr("Image") = "icon_download.png" : dr("Sequence") = intLoop + 1
            '    dr("Title") = "Other Excel" : dr("URL") = ""
            '    ds.Tables(0).Rows.Add(dr)
            '    intLoop += 1

            '    'BRICORAMA XML File
            '    dr = ds.Tables(0).NewRow()
            '    dr("ID") = 61 : dr("Parent_id") = 6 : dr("Image") = "icon_Excel.gif" : dr("Sequence") = intLoop + 1
            '    dr("Title") = "� BRICORAMA Excel" : dr("URL") = "javascript:OpenReportForm(1,8,0)"
            '    ds.Tables(0).Rows.Add(dr)
            '    intLoop += 1

            '    'ALLURE XML File
            '    dr = ds.Tables(0).NewRow()
            '    dr("ID") = 62 : dr("Parent_id") = 6 : dr("Image") = "icon_Excel.gif" : dr("Sequence") = intLoop + 1
            '    dr("Title") = "� ALLURE XML Excel" : dr("URL") = "javascript:OpenReportForm(1,8,0)"
            '    ds.Tables(0).Rows.Add(dr)
            '    intLoop += 1
            '    ' -------------------------------------------------------------------------
            'End If
            ' ------ Bind Menu --------------------------------------------------------
            FrontObject.CreateC1Menu(MainMenu, ds.Tables(0).DefaultView())
            ' -------------------------------------------------------------------------
        End Sub
#End Region

#End Region

#Region " Report Configuration - On Demand "
        Private Sub SetRepConfigVars()
            Dim intLoop, intDays As Integer
            Dim strQry As String
            Dim ds0 As DataSet
            Dim blnDateCVaption As Boolean

            If Trim(strURepID) = "" Then Exit Sub

            ' -- Fetch Report Configuration -------------------------------
            strQry = "Select ReportString, IsNull(DateCaptionValue,'') As DateCaptionValue, UserDtFormat, recDt " & _
                " From UserReports Where pRowID = '" & Trim(strURepID) & "'"
            ds0 = CommonFxn.GetData(strQry)
            If ds0.Tables(0).Rows.Count < 1 Then Exit Sub
            strSelectionCriteria = Trim(ds0.Tables(0).Rows(0).Item("ReportString"))
            arrParamString = strSelectionCriteria.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            ' -------------------------------------------------------------

            ' ----- Update Param String -----------------------------------
            strSelectionCriteria = ""
            intDays = DateDiff(DateInterval.Day, ds0.Tables(0).Rows(0).Item("recDT"), Now)
            For intLoop = 0 To arrParamString.Length - 1
                If intLoop > 0 And intLoop < 4 Then
                    blnDateCVaption = False
                    If Trim(ds0.Tables(0).Rows(0).Item("DateCaptionValue")) <> "" And Mid(ds0.Tables(0).Rows(0).Item("DateCaptionValue"), intLoop, 1) = "1" Then blnDateCVaption = True
                    arrParamString(intLoop) = CommonFxn.DateCheck.ChangeDateFormat(arrParamString(intLoop), ds0.Tables(0).Rows(0).Item("UserDtFormat"), intDtFormat, IIf(blnDateCVaption, intDays, 0))
                End If
                strSelectionCriteria &= IIf(Trim(strSelectionCriteria) <> "", "|", "") & arrParamString(intLoop)
            Next
            '------------------------------------------------------------
        End Sub
#End Region

#Region " Format & Display Report "
        Public Sub FormatReport(Optional ByVal intReportMode As Integer = 0)
            Dim intLoop As Int16
            Dim strSelValue, strPeriod As String
            strPeriod = ""

            If strRepoID = "MIS081" Then
                strPeriod &= "<b>For The Period " & dsNewPOA.Tables(2).Rows(0).Item("FromDate") & " Till " & dsNewPOA.Tables(2).Rows(0).Item("ToDate") & "</b>"
            End If
            '----------------------------------------------------------------

            strSelValue = ""
            'Replace(Replace(Replace(Trim(strValue), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "")
            If Trim(Replace(strSetText, "|", "")) <> "" Then
                strSelValue &= "Selection Criteria: " & Replace(Trim(Replace(Replace(Replace(Trim(strSetText), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "")), "|", ",")
                For intLoop = 0 To 9
                    strSelValue = Replace(Replace(Replace(Replace(Trim(strSelValue), ",,", ","), ",,", ","), ",,", ","), ",,", ",")
                Next
            End If
            strSelValue &= " As on " & Format(Now, "MMM/dd/yyyy hh:mm tt") & " "

            If intReportMode <> 6 And Trim(strSelValue) <> "" Then      ' Not CSV
                '  PutValue(intReportMode, "<div name='divPage' id='divPage' style='OVERFLOW: auto; width: 100%; height: 720px'>")
                PutValue(intReportMode, "<table cellSpacing='0' " & IIf(blnHeaderFreeze, "style='position: fixed; top: 30px; left: 0px; background-color: white;'", "") & " width='100%' cellPadding='1' border='0'>")
                PutValue(intReportMode, "<tr style='height:30px;'>")
                '-----------------------------------------------------------------------
                If strPeriod <> "" Then
                    PutValue(intReportMode, "<td valign='middle' align='Left' class='questext2'>" & strPeriod & "&nbsp;</td><td valign='bottom' align='Right' class='questext2 Bold'>( Amount in US$ )</td></tr><tr>")
                End If
                '----------------------------------------------------------------------
                PutValue(intReportMode, "<td colspan='2' valign='middle' align='Left' class='questext2'>" & strSelValue & "&nbsp;</td>")
                PutValue(intReportMode, "</tr>")
                PutValue(intReportMode, "</table>")
            End If


            If blnFieldPickerApplicable Then
                If strRepoID = "MIS081" Then
                    FormatOrderAnalysis(intReportMode)
                    'FormatSpecialData(intReportMode)
                    '--------------------------------------------------------------------
                Else
                    FormatReportWithFieldPicker(intReportMode)
                End If
            Else
                FormatReportNoFieldPicker(intReportMode)
            End If

            ' Selection Criteria

            strSelValue = strFullSetText
            If InStr("--6--8--10--", "-" & Format(Val(intReportMode), "0") & "-") > 0 Then
                PutValue(intReportMode, Replace(Replace(Replace(Trim(strSelValue), vbTab, " "), Chr(13), " "), Chr(10), ""))
            Else ' Not CSV 
                strSelValue = "<p class='questext2'>Criteria: " & Replace(Replace(Replace(Trim(strSelValue), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "") & "</p>"
                PutValue(intReportMode, strSelValue)
            End If

            ' Report Footer
            If Trim(strReportFooter) <> "" Then
                If intReportMode = 6 Then   'CSV
                    PutValue(intReportMode, Replace(Replace(Replace(Trim(strReportFooter), vbTab, " "), Chr(13), " "), Chr(10), ""))
                Else ' Not CSV 
                    strSelValue = "<p class='questext2'>" & Replace(Replace(Replace(Trim(strReportFooter), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "") & "</p>"
                    PutValue(intReportMode, strSelValue)
                End If
            End If
        End Sub

        Public Sub FormatReportWithFieldPicker(ByVal intReportMode As Integer)
            Dim intColLoop, intRowLoop, intDisplayRowLoop, intSno, iCanSetVisibility, intValidationValue, intFieldLength As Integer
            Dim strValue, strValue2, strAnchorString, strAnchorStringTemp, strBGColor, strColAnchorString, strEditType, strActivityID As String
            Dim strRowString, strLastRowString, strTemp, strLastColumnValue() As String
            Dim dr(), dRow As DataRow
            Dim blnIsAlreadyAdded, blnNoWrap, blnApplicable As Boolean
            Dim dblDTotal(), dblGTotal() As Double
            ReDim dblDTotal(dtUserColumnHdr.Rows.Count - 1), strLastColumnValue(dtUserColumnHdr.Rows.Count - 1)
            ReDim dblGTotal(dtUserColumnHdr.Rows.Count - 1)
            intValidationValue = CommonFxn.GetValidationValue(36)
            Dim dtc As DataTable
            intColLoop = 0


            Dim dtSkip As DataTable
            dtSkip = MakeDT()
            dtc = dtReport.Copy()
            iCanSetVisibility = -1
            dr = dtReport.Select("", strOrderByString)
            '------------------------------- Selection Criteria Blank-------------------------------------------By Deepak 26/11/2014
            If dr.Length = 0 Then
                If intReportMode = 6 Then 'For CSV
                    strTemp = "<div class='questext2Big' style='text-align:center;'>No record found " & IIf(blnFilterApplicable, "for your Selection Criteria, please check filter option.", ".") & "</div>"
                Else
                    strTemp = "<td width='100%' align='center' valign='middle' ><div width='100%' class='questext2Big' style='text-align:center; " & IIf(blnHeaderFreeze, "margin-top:70px;", "") & "'><img src='../sysImages/frown.gif' alt='No Records Found'/></br>No record found " & IIf(blnFilterApplicable, "for your Selection Criteria, please check <a href='javascript:OpenReportForm(0,0,0)'>   filter  </a> option.", ".") & "</div></td>"


                    ' -------------------------------------------------------------------------

                End If
                If intReportMode <> 6 Then strTemp = "<tr>" & strTemp & "</tr></TABLE>"
                PutValue(intReportMode, strTemp)
                Exit Sub
            End If

            '------------------------------- Selection Criteria Blank-------------------------------------------By Deepak 26/11/2014

            strUserTeam = GetUserTeam()

            ' -- Put Column Heading ---------------------------------------------
            strTemp = ""
            If Val(arrParamString(61)) Or intSkipSelSetting = 1 Then
                If intReportMode = 6 Then 'For CSV
                    strTemp = "Sr. No." & vbTab
                Else
                    strTemp = "<td align='center' valign='middle' style='text-align:center;' class='FirstHeaderCell questext2 Bold XXSmall silver BorderTop BorderBottom BorderRightWhite" & " '>Sr.No</td>"
                End If
            End If


            For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                If intReportMode = 6 Then 'For CSV
                    strTemp &= IIf(intColLoop > 0, vbTab, "") _
                        & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                Else
                    strTemp &= "<td align='center' valign='middle' style='text-align:center; display:table-cell;' class='Header silver questext2 Bold XXSmall BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'>" _
                        & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</td>"
                End If
            Next

            If intReportMode <> 6 Then
                'strTemp = "<table cellSpacing='0' cellPadding='1' border='0'>" _
                '    & "<tr class='silver' align=center valign=middle>" & strTemp & "</tr>"
                strTemp = " <div style='" & IIf(blnHeaderFreeze, "margin-top: 60px;", "") & " background-color: white; z-index: 999;'><table id='tblHeader1' class='tblHeader1' cellSpacing='0' cellpadding='1' border='0'>" _
                    & "<tr class='silver' align='center' valign='middle' >" & strTemp & "</tr>"
            End If
            PutValue(intReportMode, strTemp)
            ' -------------------------------------------------------------------
            intDisplayRowLoop = 0
            While intRowLoop < dr.Length
                dRow = dr(intRowLoop)
                ReDim dblDTotal(dtUserColumnHdr.Rows.Count - 1), strLastColumnValue(dtUserColumnHdr.Rows.Count - 1)

                ' Supress Repeated Values
                strRowString = "" : strLastRowString = ""
                Do While intRowLoop < dr.Length
                    ' Build Row String
                    strRowString = ""
                    For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1

                        If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") > 0 Then       ' 1 - Count; 2 - Sum
                            blnIsAlreadyAdded = IsAlreadyAdded(dtSkip, dtUserColumnHdr.Rows(intColLoop).Item("ColumnNo"), dr(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FormulaField")))
                            If Not blnIsAlreadyAdded Then
                                If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 1 Then         ' Count
                                    dblGTotal(intColLoop) += 1
                                ElseIf dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 2 Then         ' Sum
                                    dblGTotal(intColLoop) += dr(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))
                                End If
                            End If
                        End If

                        If dtUserColumnHdr.Rows(intColLoop).Item("FieldFormula") < 1 Then
                            strRowString &= "|" & GetCellValueString(dr(intRowLoop), dtUserColumnHdr.Rows(intColLoop)) & "|"
                        End If
                    Next
                    If Trim(strLastRowString) <> "" And strRowString <> strLastRowString Then Exit Do
                    For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                        If dtUserColumnHdr.Rows(intColLoop).Item("FieldFormula") = 1 Then
                            dblDTotal(intColLoop) += dr(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))
                        ElseIf dtUserColumnHdr.Rows(intColLoop).Item("FieldFormula") = 2 Then
                            If Trim(dr(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))) <> Trim(strLastColumnValue(intColLoop)) Then
                                dblDTotal(intColLoop) += 1
                            End If
                            strLastColumnValue(intColLoop) = Trim(dr(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FieldName")))
                        End If
                    Next
                    intRowLoop += 1
                    strLastRowString = strRowString
                Loop

                ' Print Row 
                strTemp = "" : strColAnchorString = "" : strAnchorString = GetAnchorString(dRow, intDisplayRowLoop)
                strAnchorStringTemp = strAnchorString
                If Val(arrParamString(61)) = 1 Or intSkipSelSetting = 1 Then
                    intSno = intSno + 1
                    strValue = intSno
                    If intReportMode = 6 Then 'For CSV
                        strTemp = Val(strValue) & vbTab
                    Else
                        strTemp &= "<td valign=top align='right' " _
                            & " class='" & IIf(intReportMode > 0 Or Trim(strAnchorString) = "", "questext2", "questions") & " BorderRight, BorderBottom'>" _
                            & IIf(intReportMode > 0, "", strAnchorString) _
                            & Val(strValue) & "</a>&nbsp;</td>"
                    End If
                End If

                For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                    blnApplicable = True
                    strActivityID = ""
                    If strRepoID = "217" Then
                        intFieldLength = Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldName")).Length
                        If intFieldLength > 10 Then
                            strActivityID = Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldName")).Substring(intFieldLength - 10, 10)
                        End If
                        If dtReport.Columns.Contains("_h_Applicability_" & strActivityID) And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~59")) > 0 Then
                            blnApplicable = IIf((dRow.Item("_h_Applicability_" & strActivityID) = "NA" Or dRow.Item("_h_Applicability_" & strActivityID) = "NR"), False, True)
                        End If
                    End If

                    If UCase(Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))).StartsWith("_IMG_") Then
                        If iCanSetVisibility < 0 Then iCanSetVisibility = IIf(CommonFxn.GetOption("301015011"), 1, 0)

                        strBGColor = Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))
                        If intReportMode = 6 Then       'For CSV
                            strValue = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~" & (51 + Val(dRow.Item(strBGColor))).ToString("00")))
                            strTemp &= IIf(intColLoop > 0, vbTab, "") _
                                & Replace(Replace(Replace(strValue, Chr(10), ""), Chr(13), " "), vbTab, " ")
                        Else
                            strValue = Trim(dRow.Item("_H" & strBGColor))
                            strColAnchorString = ""
                            If Trim(strValue) <> "" And iCanSetVisibility > 0 Then
                                strColAnchorString = "onclick='TogglePOItemVisibility(this," & Chr(34) & strValue & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ")' "
                            End If
                            strTemp &= "<td nowrap valign='top' align='center' " _
                                & " class='" & IIf(intReportMode > 0 Or Trim(strColAnchorString) = "", "questext2", "questions") & " BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                                & "<img style='CURSOR: pointer' alt='Set Item Visibility' " _
                                & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dRow.Item(strBGColor))) & "' " _
                                & " " & strColAnchorString & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />" _
                                & "</td>"
                        End If
                    ElseIf Not UCase(Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))).StartsWith("_H_") Then
                        If dtUserColumnHdr.Rows(intColLoop).Item("FieldFormula") > 0 Then
                            strValue = Format(dblDTotal(intColLoop), "##,##0.##")
                        Else
                            If Not blnApplicable Then
                                strValue = IIf(dRow.Item("_h_Applicability_" & strActivityID) = "NR", "Not Required", "N/A")
                            Else
                                strValue = GetCellValueString(dRow, dtUserColumnHdr.Rows(intColLoop))
                            End If

                        End If

                        If intReportMode = 6 Then       'For CSV
                            strTemp &= IIf(intColLoop > 0, vbTab, "") _
                                & Replace(Replace(Replace(strValue, Chr(10), ""), Chr(13), " "), vbTab, " ")
                        Else
                            strColAnchorString = GetColumnAnchorString(dRow, dtUserColumnHdr.Rows(intColLoop), intDisplayRowLoop)
                            strBGColor = GetColorCode(dRow, dtUserColumnHdr.Rows(intColLoop))
                            blnNoWrap = InStr("DNZ", dtUserColumnHdr.Rows(intColLoop).Item("FieldType")) > 0


                            strValue = Replace(Replace(Replace(Trim(strValue), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "")
                            strEditType = "" : strValue2 = ""
                            If intValidationValue > 0 AndAlso InStr("__217__217PO__016__", "_" & strRepoID & "_") > 0 Then
                                strValue2 = GetCellValueEditString(dRow, dtUserColumnHdr.Rows(intColLoop), strEditType, intRowLoop)
                            End If
                            '---------------------------------------------------------------------------------
                            'AC Brother Customization-Add Multiple Invoice No Against Single Vessel---By DK(07May15)
                            If strRepoID = "023" And Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldName")) = "InvoiceNo" Then
                                strTemp &= "<td " & IIf(blnNoWrap, "nowrap", "") & " valign=top " _
                                     & " align='" & IIf(dtUserColumnHdr.Rows(intColLoop).Item("FieldType") = "N", "right", "left") & "' class=' BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "' >"
                                strTemp &= VesselWiseInvoiceNo(dRow.Item("_H_pRowID"))
                                strTemp &= "</td>"
                            ElseIf Trim(dtUserColumnHdr.Rows(intColLoop).Item("LinkOpen")) <> "" Then
                                Dim strAnchor As String

                                strAnchor = DynamicLinkOpen(dRow, Trim(dtUserColumnHdr.Rows(intColLoop).Item("LinkOpen")))
                                If strAnchor <> "" Then
                                    strAnchor = "<A class='questions' href='" & strAnchor & "' >"
                                Else
                                    strAnchor = "<A class='questions' href='#' >"
                                End If


                                '   strAnchor = "<A class='questions' href='javascript:jsCallMasterForm(" _
                                '& Chr(34) & "MRP_JWO" & Chr(34) & ", " _
                                '& Chr(34) & "302046000" & Chr(34) & ", " _
                                '& Chr(34) & "31" & Chr(34) & ", " _
                                '& Chr(34) & dRow.Item("pRowID") & Chr(34) & " " _
                                '& ")'>"
                                strTemp &= "<td " & IIf(blnNoWrap, "nowrap", "") & " valign=top " _
                             & " align='" & IIf(dtUserColumnHdr.Rows(intColLoop).Item("FieldType") = "N", "right", "left") & "' " _
                             & " class='" & IIf(intReportMode > 0 Or Trim(strEditType) <> "" Or Trim(strAnchor) & Trim(strColAnchorString) = "", "questext2", "questions") & " BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "' " _
                             & IIf(Trim(strBGColor) = "", "", "style='background-color:" & Trim(strBGColor) & "'") & ">" _
                             & IIf(intReportMode > 0 Or Trim(strEditType) <> "", "", IIf(Trim(strColAnchorString) <> "", strColAnchorString, strAnchor)) _
                             & IIf(intReportMode > 0 Or Trim(strEditType) = "", strValue, strValue2) & "</a>&nbsp;</td>"
                            Else
                                strTemp &= "<td " & IIf(blnNoWrap, "nowrap", "") & " valign=top " _
                                    & " align='" & IIf(dtUserColumnHdr.Rows(intColLoop).Item("FieldType") = "N", "right", "left") & "' " _
                                    & " class='" & IIf(intReportMode > 0 Or Trim(strEditType) <> "" Or Trim(strAnchorString) & Trim(strColAnchorString) = "", "questext2", "questions") & " BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "' " _
                                    & " style='" & IIf(Trim(strBGColor) = "", "", "background-color:" & Trim(strBGColor) & ";")

                                If dRow.Table.Columns.Contains(dtUserColumnHdr.Rows(intColLoop)("FieldName") & "_ForeColor") Then
                                    strAnchorString = Replace(strAnchorString, ">", " style='color:" & dRow(dtUserColumnHdr.Rows(intColLoop)("FieldName") & "_ForeColor") & ";'> ")
                                Else : strAnchorString = strAnchorStringTemp
                                End If

                                strTemp &= "'>" _
                                    & IIf(intReportMode > 0 Or Trim(strEditType) <> "", "", IIf(Trim(strColAnchorString) <> "", strColAnchorString, strAnchorString)) _
                                    & IIf(intReportMode > 0 Or Trim(strEditType) = "", strValue, strValue2) & "</a>&nbsp;</td>"
                            End If


                        End If
                    End If
                Next

                If intReportMode <> 6 Then strTemp = "<tr>" & strTemp & "<input type='hidden' name='hdRowLoop' id='hdRowLoop' /></tr>"
                PutValue(intReportMode, strTemp)
                intDisplayRowLoop += 1

            End While
            ' -------------------------------------------------------------------
            strTemp = "" : strValue = "" : blnIsAlreadyAdded = False
            ' -------------- Print Grand Total ----------------------------------
            If dtUserColumnHdr.Select("TotalFormula > 0").Length > 0 Then
                If Val(arrParamString(61)) = 1 Or intSkipSelSetting = 1 Then
                    If Not blnIsAlreadyAdded And Trim(strValue) = "" Then strValue = "Total" : blnIsAlreadyAdded = True
                    If intReportMode = 6 Then 'For CSV
                        strTemp = Trim(strValue) & vbTab
                    Else
                        strTemp &= "<td valign=top align='right' " _
                            & "  class='questext2 Bold silver BorderRightWhite  BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                            & Trim(strValue) & "&nbsp;</td>"
                    End If
                End If

                For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                    If UCase(Mid(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"), 1, 3)) <> "_H_" Then
                        If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 2 Then
                            strValue = Format(dblGTotal(intColLoop), "##,##0.##")
                        ElseIf dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 1 Then
                            strValue = Format(dblGTotal(intColLoop), "##,##0")
                        Else
                            strValue = ""
                        End If
                        If Not blnIsAlreadyAdded And Trim(strValue) = "" Then strValue = "Total" : blnIsAlreadyAdded = True
                        If intReportMode = 6 Then       'For CSV
                            strTemp &= IIf(intColLoop > 0, vbTab, "") & strValue
                        Else
                            strTemp &= "<td nowrap valign=top align='right' " _
                                & " class='questext2 Bold silver BorderRightWhite  BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                                & Trim(strValue) & "&nbsp;</td>"
                        End If
                    End If
                Next
            End If
            ' -------------------------------------------------------------------
            'Extra row with display none for Header Freeze to work properly, do not delete following <tr> tag
            If intReportMode = 0 Then 'For Display Only
                PutValue(intReportMode, "<tr style='display:none;'>")
                PutValue(intReportMode, "<td nowrap colspan=" & dtUserColumnHdr.Rows.Count & ">")
                PutValue(intReportMode, "&nbsp;</td>")
                PutValue(intReportMode, "</tr>")
            End If
            If intReportMode <> 6 Then strTemp = "<tr>" & strTemp & "</tr></TABLE></div>"
            PutValue(intReportMode, strTemp)
        End Sub
        Private Function MakeDT() As DataTable
            Dim strSQL As String
            Dim ds0 As DataSet
            strSQL = "Select Convert(varchar(20),'') As ColumnNo, Convert(varchar(100),'') As FormulaFieldValue Where 1=2 "
            ds0 = CommonFxn.GetData(strSQL)
            Return ds0.Tables(0)
        End Function
        Private Function IsAlreadyAdded(ByRef dt00 As DataTable, ByVal strColNo As String, ByVal strFormulaFieldValue As String) As Boolean
            IsAlreadyAdded = dt00.Select("ColumnNo = '" & Trim(strColNo) & "' And FormulaFieldValue = '" & Trim(strFormulaFieldValue) & "' ").Length > 0
            If IsAlreadyAdded Then Return True

            '' Add to dt00
            Dim drow As DataRow
            drow = dt00.NewRow()
            drow.Item("ColumnNo") = Trim(strColNo)
            drow.Item("FormulaFieldValue") = Trim(strFormulaFieldValue)
            dt00.Rows.Add(drow)
        End Function
        Private Function GetColorCode(ByVal dataRow As DataRow, ByVal configRow As DataRow, Optional ByVal ColorName As Boolean = True) As String
            If InStr("__217__217PO__217QA__221__016__127__", "_" & strRepoID & "_") < 1 Then Return ""

            Dim strColorCode, arr(), strFieldName, strActivityCode, strFieldName2 As String
            Dim intDelayDays As Integer

            strFieldName = configRow.Item("FieldName")
            intDelayDays = 0 : strColorCode = "" : strActivityCode = ""
            arr = strFieldName.Split("_")
            If arr.Length > 1 Then strActivityCode = arr(1)

            If strRepoID = "217QA" Then
                If UCase(Mid(strFieldName, 1, 4)) <> "STT_" Then Return ""
                strFieldName2 = "_h_COLOR_STAT_" & strActivityCode
                Try
                    strColorCode = dataRow.Item(strFieldName2)
                Catch ex As Exception
                End Try
                strColorCode = ColorName2Code(strColorCode, ColorName)
                Return strColorCode

            ElseIf strRepoID = "127" Then       ' Compliance Audit Listing
                If InStr("--marks_obtained--grade_achieved--", "-" & LCase(strFieldName) & "-") < 1 Then Return ""
                strFieldName2 = "_H_GradeColor"
                Try
                    strColorCode = dataRow.Item(strFieldName2)
                Catch ex As Exception
                End Try
                strColorCode = ColorName2Code(strColorCode, ColorName)
                Return strColorCode

            ElseIf InStr("__217__217PO__016__", "_" & strRepoID & "_") > 0 Then

                If UCase(Trim(strFieldName)) = "SEASON_WHEN_ORDER_EXPECTED" Then
                    If Trim(dataRow.Item(strFieldName)) <> "" Then Return "#FFFF66"
                ElseIf UCase(Trim(strFieldName)) = "NO_OF_PO_RECEIVED" Then
                    If Val(dataRow.Item(strFieldName)) > 0 Then Return "#33FF33"
                End If

                strFieldName2 = ""
                If UCase(Mid(strFieldName, 1, 4)) = "TGT_" Or UCase(Mid(strFieldName, 1, 4)) = "DAY_" Then
                    strFieldName2 = "_h_TGT_COLOR_STAT_" & strActivityCode
                ElseIf UCase(Mid(strFieldName, 1, 9)) = "STARTTGT_" Or UCase(Mid(strFieldName, 1, 5)) = "DAYS_" Then
                    strFieldName2 = "_h_StartTGT_COLOR_STAT_" & strActivityCode
                ElseIf UCase(Mid(strFieldName, 1, 4)) = "ACT_" Then '' Or UCase(Mid(strFieldName, 1, 4)) = "DAY_" Then
                    strFieldName2 = "_h_ACT_COLOR_STAT_" & strActivityCode
                ElseIf UCase(Mid(strFieldName, 1, 9)) = "STARTACT_" Then '' Or UCase(Mid(strFieldName, 1, 5)) = "DAYS_" Then
                    strFieldName2 = "_h_StartACT_COLOR_STAT_" & strActivityCode
                ElseIf UCase(Mid(strFieldName, 1, 9)) = "STARTACT_" Then '' Or UCase(Mid(strFieldName, 1, 5)) = "DAYS_" Then
                    strFieldName2 = "_h_StartACT_COLOR_STAT_" & strActivityCode
                ElseIf UCase(Trim(strFieldName)) = "SEASON_WHEN_ORDER_EXPECTED" Or UCase(Trim(strFieldName)) = "NO_OF_PO_RECEIVED" Then
                    strFieldName2 = "_h_" & strFieldName & "_COLOR_CODE_"
                End If
                If Trim(strFieldName2) = "" Then Return ""

                Try
                    strColorCode = dataRow.Item(strFieldName2)
                Catch ex As Exception
                End Try
                strColorCode = ColorName2Code(strColorCode, ColorName)
                Return strColorCode
            End If

            If strRepoID <> "221" Then Return ""
            If strRepoID = "221" And UCase(Mid(strFieldName, 1, 8)) = "REMARKS_" Then
                If Not IsDBNull(dataRow.Item("ACT_" & strActivityCode)) Then        ' Activity Comppleted
                    strColorCode = "green"
                ElseIf IsDBNull(dataRow.Item("ACT_" & strActivityCode)) And Not IsDBNull(dataRow.Item("STARTACT_" & strActivityCode)) Then  ' Submitted, but approval pending
                    If IsDBNull(dataRow.Item("TGT_" & strActivityCode)) Then Return ""
                    intDelayDays = DateDiff(DateInterval.Day, dataRow.Item("TGT_" & strActivityCode), Now())
                    If intDelayDays < 1 Then Return ""
                    strColorCode = "orange"
                ElseIf IsDBNull(dataRow.Item("ACT_" & strActivityCode)) And IsDBNull(dataRow.Item("STARTACT_" & strActivityCode)) Then  ' Pending to Submit
                    If IsDBNull(dataRow.Item("STARTTGT_" & strActivityCode)) Then Return ""
                    intDelayDays = DateDiff(DateInterval.Day, dataRow.Item("STARTTGT_" & strActivityCode), Now())
                    If intDelayDays < 1 Then Return ""
                    strColorCode = "yellow"
                End If
                strColorCode = ColorName2Code(strColorCode, ColorName)
                Return strColorCode

            End If

            If IsDBNull(dataRow.Item(strFieldName)) Then Return ""

            If UCase(Mid(strFieldName, 1, 4)) = "TGT_" Then
                strFieldName2 = "ACT_" & strActivityCode
                If Not IsDBNull(dataRow.Item(strFieldName2)) Then Return ""
                intDelayDays = DateDiff(DateInterval.Day, dataRow.Item(strFieldName), Now())

            ElseIf UCase(Mid(strFieldName, 1, 9)) = "STARTTGT_" Then
                strFieldName2 = "STARTACT_" & strActivityCode
                If Not IsDBNull(dataRow.Item(strFieldName2)) Then Return ""
                intDelayDays = DateDiff(DateInterval.Day, dataRow.Item(strFieldName), Now())

            ElseIf UCase(Mid(strFieldName, 1, 4)) = "ACT_" Then
                strFieldName2 = "TGT_" & strActivityCode
                If IsDBNull(dataRow.Item(strFieldName2)) Then Return ""
                intDelayDays = DateDiff(DateInterval.Day, dataRow.Item(strFieldName2), dataRow.Item(strFieldName))

            ElseIf UCase(Mid(strFieldName, 1, 9)) = "STARTACT_" Then
                strFieldName2 = "STARTTGT_" & strActivityCode
                If IsDBNull(dataRow.Item(strFieldName2)) Then Return ""
                intDelayDays = DateDiff(DateInterval.Day, dataRow.Item(strFieldName2), dataRow.Item(strFieldName))

            Else
                Return ""
            End If

            If intDelayDays > 10 Then
                strColorCode = ColorName2Code("orange", ColorName)
            ElseIf intDelayDays > 0 Then
                strColorCode = ColorName2Code("yellow", ColorName)
            End If

            Return strColorCode
        End Function
        Private Function ColorName2Code(ByVal strColorName As String, Optional ByVal ColorName As Boolean = True) As String
            Dim cc As New System.Drawing.ColorConverter
            Dim cn As System.Drawing.Color

            If ColorName Or Trim(strColorName) = "" Then Return strColorName

            If Not strColorName.StartsWith("#") Then strColorName = "#" & strColorName

            Try
                cn = cc.ConvertFromString(strColorName)
                Return System.Drawing.ColorTranslator.ToOle(cn).ToString()
            Catch ex As Exception
                Return ""
            End Try

            'Return (16777215 - Long.Parse(strColorName, System.Globalization.NumberStyles.HexNumber))

            'Select Case LCase(Trim(strColorName))
            '    Case "red"
            '        ColorName2Code = "3"
            '    Case "green"
            '        ColorName2Code = "4"
            '    Case "blue"
            '        ColorName2Code = "5"
            '    Case "yellow"
            '        ColorName2Code = "6"
            '    Case "orange"
            '        ColorName2Code = "45"
            '    Case Else

            'End Select

        End Function


        Private Sub FormatReportNoFieldPicker(ByVal intReportMode As Integer)
            Dim intColLoop, intRowLoop, intSno As Integer
            Dim strValue, strAnchorString, strTemp As String

            ' -- Put Column Heading ---------------------------------------------
            strTemp = ""
            If Val(arrParamString(61)) Or intSkipSelSetting = 1 Then
                If intReportMode = 6 Then 'For CSV
                    strTemp = "Sr. No." & vbTab
                Else
                    strTemp = "<td align='center' valign='middle' class='questext2 Bold XXSmall BorderLeft, BorderTop BorderBottom BorderRightWhite" & " '>Sr.No</td>"
                End If
            End If

            For intColLoop = 0 To dtReport.Columns.Count - 1
                If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                    If intReportMode = 6 Then
                        strTemp &= IIf(intColLoop > 0, vbTab, "") _
                            & Replace(Replace(dtReport.Columns(intColLoop).ColumnName, "_", " "), vbTab, " ")
                    Else
                        strTemp &= "<td align='center' valign='middle' class='questext2 Bold XXSmall " & IIf(intColLoop > 0, "", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'>" _
                            & Replace(dtReport.Columns(intColLoop).ColumnName, "_", " ") & "</td>"
                    End If
                End If
            Next
            If intReportMode <> 6 Then
                strTemp = "<table cellSpacing='0' cellPadding='1' border='0' width='100%'>" _
                    & "<tr class='silver' align=center valign=middle>" & strTemp & "</tr>"
            End If
            PutValue(intReportMode, strTemp)
            ' -------------------------------------------------------------------
            If Val(arrParamString(61)) = 1 Or intSkipSelSetting = 1 Then
                intSno = intSno + 1
                strValue = intSno : strAnchorString = ""
                If intReportMode = 6 Then 'For CSV
                    strTemp = Val(strValue) & vbTab
                Else
                    strTemp &= "<td valign=top align='right') " _
                        & "' class='" & IIf(intReportMode > 0 Or Trim(strAnchorString) = "", "questext2", "questions") & " BorderRight, BorderBottom' " _
                        & IIf(intReportMode > 0, "", strAnchorString) _
                        & Val(strValue) & "</a>&nbsp;</td>"
                End If
            End If

            ' -- Put Body -------------------------------------------------------
            While Not intRowLoop > dtReport.Rows.Count - 1
                strTemp = ""
                For intColLoop = 0 To dtReport.Columns.Count - 1
                    If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                        If IsDBNull(dtReport.Rows(intRowLoop).Item(intColLoop)) Then
                            strValue = ""
                        Else
                            If InStr(CommonFxn.dateDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                                strValue = CommonFxn.DateCheck.DateToString(dtReport.Rows(intRowLoop).Item(intColLoop))
                            Else
                                'If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) = "SNO" Then
                                'intSno = intSno + 1
                                'strValue = intSno
                                'Else
                                strValue = dtReport.Rows(intRowLoop).Item(intColLoop)
                            End If
                        End If
                        'End If

                        strAnchorString = GetAnchorString(dtReport.Rows(intRowLoop), intRowLoop)
                        If intReportMode = 6 Then
                            strTemp &= IIf(intColLoop > 0, vbTab, "") _
                                & Replace(Replace(Replace(strValue, Chr(10), ""), Chr(13), " "), vbTab, " ")
                        Else
                            strTemp &= "<td valign=top align='left' class='" & IIf(intReportMode > 0 Or Trim(strAnchorString) = "", "questext2", "questions") & " BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                                & IIf(intReportMode > 0, "", strAnchorString) _
                                & strValue & "</a>&nbsp;</td>"
                        End If
                    End If
                Next

                If intReportMode <> 6 Then strTemp = "<tr>" & strTemp & "<input type='hidden' name='hdRowLoop' id='hdRowLoop' /></tr>"
                PutValue(intReportMode, strTemp)
                intRowLoop += 1
            End While
            ' -------------------------------------------------------------------

            If intReportMode <> 6 Then PutValue(intReportMode, "</table>")
        End Sub
        Private Function GetCellValueEditString(ByVal dataRow As DataRow, ByVal configRow As DataRow, ByRef sEditType As String, ByVal rowIndex As Integer) As String
            sEditType = ""
            If CommonFxn.GetValidationValue(36) < 1 Then Return ""
            If intReportMode > 0 Then Return ""
            If InStr("__217__217PO__016__", "_" & strRepoID & "_") < 1 Then Return ""

            Dim intFieldPrecision, intMode, intCanTarget, intCanActual As Integer
            Dim strFieldName, strFieldValue, strFieldName2, strFieldValue2, strValue, strHTML, strFieldType, strActivityID, strColumnID, arr(), strOptionId As String
            Dim strDBTable, strRowIDFieldName, strDBRowID, strDBFieldName, sOnChangeJS As String
            Dim IsCanEdit, IsMandatory, blnCanTarget, blnCanActual, blnActual, blnActualSys, blnTarget, blnIsTnAOwner, blnIsTeam, IsPOApprovalEnabled, _
                IsBlankActualDt, IsBlankStartActualDt, blnFeedActual, blnShowActual As Boolean

            strFieldName = configRow.Item("FieldName")
            strFieldType = configRow.Item("FieldType")

            sEditType = "" : strActivityID = "" : strFieldValue = "" : strFieldName2 = "" : strFieldValue2 = ""
            strDBTable = "" : strRowIDFieldName = "" : strDBRowID = "" : strDBFieldName = "" : sOnChangeJS = ""
            IsCanEdit = False : IsMandatory = False
            IsBlankActualDt = False : IsBlankStartActualDt = False
            blnShowActual = True

            arr = strFieldName.Split("_")
            strColumnID = Trim(arr(0)) & "_"
            If arr.Length > 1 Then strActivityID = Trim(arr(1))


            If InStr("__217__217PO__", "_" & strRepoID & "_") > 0 Then      '' PO Track
                ' ======= 217 - PO Tracking ==================================================================================
                ' ----- Identify Update Info ----------------------------------------
                strDBTable = "POTnA" : strRowIDFieldName = "_h_POTnA_RowID" & strActivityID

                ' ======= Check Condition for Editable =======================================================================
                '------------------------Start Target Date & Target Date-------------------------------------
                strOptionId = IIf(dataRow.Item("POTypeID") > 50, "302016000", "301016000")
                blnTarget = CommonFxn.GetOption(Trim(Mid(strOptionId, 1, 6)) & "011")
                blnIsTnAOwner = dataRow.Item("IsTnAOwner") > 0
                If dataRow.Table.Columns.Contains("_h_POTnA_JointResponsibilityID_" & Trim(strActivityID)) Then
                    blnIsTeam = Val(dataRow.Item("_h_POTnA_JointResponsibilityID_" & Trim(strActivityID))) = CommonFxn.User.ContactType
                End If
                IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(dataRow.Item("POTypeID")) < 50, "21", "31") & "~08")) > 0
                blnCanTarget = blnTarget And (blnIsTnAOwner Or blnIsTeam) _
                          And Val(dataRow.Item("POItemStatus")) <= 20 _
                          And (Val(dataRow.Item("POStatus")) = 20 Or Val(dataRow.Item("POStatus")) = IIf(IsPOApprovalEnabled, 70, 0))

                If dataRow.Table.Columns.Contains("ACT_" & Trim(strActivityID)) Then
                    IsBlankActualDt = IsDBNull(dataRow.Item("ACT_" & Trim(strActivityID)))
                End If
                If dataRow.Table.Columns.Contains("STARTACT_" & Trim(strActivityID)) Then
                    IsBlankStartActualDt = IsDBNull(dataRow.Item("STARTACT_" & Trim(strActivityID)))
                End If
                '--------------------------------------------------------------------------------------------

                '------------------------Actual Date --------------------------------------------------------
                blnActual = CommonFxn.GetOption(Trim(Mid(strOptionId, 1, 6)) & "012")
                blnActualSys = CommonFxn.GetOption(Trim(Mid(strOptionId, 1, 6)) & "014")
                blnCanActual = blnActual And blnIsTeam _
                            And Val(dataRow.Item("POItemStatus")) < 20 _
                            And Val(dataRow.Item("POStatus")) = IIf(IsPOApprovalEnabled, 70, 0) _
                            And (Mid(strActivityID, 1, 3) <> "SYS" Or blnActualSys)

                blnFeedActual = blnCanActual

                If dataRow.Table.Columns.Contains("_h_POTnA_ActivityType_" & Trim(strActivityID)) Then
                    If "5678".IndexOf(dataRow.Item("_h_POTnA_ActivityType_" & Trim(strActivityID))) >= 0 Then
                        blnFeedActual = False : blnShowActual = Not IsBlankActualDt
                    End If
                End If
                '------------------------------------------------------------------------------------------
                ' ============================================================================================================

                ' ----- Identify Field Type -----------------------------------------
                strDBFieldName = ""
                If strColumnID.ToUpper().StartsWith("STARTTGT_") And Trim(strActivityID) <> "" Then
                    sEditType = "D" : strDBFieldName = "StartEstimatedDt"
                    IsCanEdit = blnCanTarget And IsBlankActualDt And IsBlankStartActualDt : IsMandatory = True

                ElseIf strColumnID.ToUpper().StartsWith("TGT_") And Trim(strActivityID) <> "" Then
                    sEditType = "D" : strDBFieldName = "EstimatedDt"
                    IsCanEdit = blnCanTarget And IsBlankActualDt : IsMandatory = True

                ElseIf strColumnID.ToUpper().StartsWith("STARTACT_") And Trim(strActivityID) <> "" Then
                    sEditType = "D" : strDBFieldName = "StartActualDt"
                    IsCanEdit = blnFeedActual And IsBlankActualDt : IsMandatory = False

                ElseIf strColumnID.ToUpper().StartsWith("ACT_") And Trim(strActivityID) <> "" Then
                    sEditType = "D" : strDBFieldName = "ActualDt"
                    IsCanEdit = blnFeedActual : IsMandatory = False

                ElseIf strColumnID.ToUpper().StartsWith("PLN_") And Trim(strActivityID) <> "" Then
                    sEditType = "D" : strDBFieldName = "PlanDt"
                    IsCanEdit = blnCanTarget And IsBlankActualDt : IsMandatory = False

                ElseIf strColumnID.ToUpper().StartsWith("REMARKS_") And Trim(strActivityID) <> "" Then
                    sEditType = "C" : strDBFieldName = "Remarks"
                    IsCanEdit = blnCanTarget And blnCanActual : IsMandatory = False

                ElseIf strColumnID.ToUpper().StartsWith("STM_") And Trim(strActivityID) <> "" Then
                    sEditType = "H" : strDBFieldName = "SubTeamMemberID" : strFieldName2 = "_h_STMID_" & strActivityID
                    IsCanEdit = blnCanTarget And IsBlankActualDt : IsMandatory = False

                End If
                ' -------------------------------------------------------------------
                ' ============================================================================================================

            ElseIf InStr("__016__", "_" & strRepoID & "_") > 0 Then         '' SR Track
                ' ======= 016 = Sample Tracking ==============================================================================
                ' ----- Identify Update Info ----------------------------------------
                strDBTable = "SmplTnA" : strRowIDFieldName = "_h_SmplTnA_RowID" & strActivityID
                ' -------------------------------------------------------------------
                ' ======= Check Condition for Editable =======================================================================
                strOptionId = "301006000"
                blnTarget = CommonFxn.GetOption(Trim(Mid(strOptionId, 1, 6)) & "011")
                blnCanTarget = blnTarget And Val(dataRow.Item("Status")) = 0

                If dataRow.Table.Columns.Contains("ACT_" & Trim(strActivityID)) Then
                    IsBlankActualDt = IsDBNull(dataRow.Item("ACT_" & Trim(strActivityID)))
                End If
                If dataRow.Table.Columns.Contains("STARTACT_" & Trim(strActivityID)) Then
                    IsBlankStartActualDt = IsDBNull(dataRow.Item("STARTACT_" & Trim(strActivityID)))
                End If
                '-------------------------------------------------------------------------------------------------------------
                If CommonFxn.User.ContactType > 0 Then
                    intMode = IIf(blnTarget, 2, 0)
                    blnActual = CommonFxn.GetOption(Trim(Mid(strOptionId, 1, 6)) & "011")
                    blnIsTeam = Val(dataRow.Item("JointID")) = Val(CommonFxn.User.ContactType)
                Else
                    intMode = IIf(Val(dataRow.Item("TeamMode")) <= 1 And blnTarget, 2, 0)
                    blnActual = CommonFxn.GetOption(Trim(Mid(strOptionId, 1, 6)) & "036")
                    blnIsTeam = InStr(strUserTeam, "|" & dataRow.Item("SubTeamID") & "|") > 0
                End If

                If Val(dataRow.Item("Status")) > 0 Then intMode = 0 : blnTarget = False : blnActual = False

                If (Val(CommonFxn.User.ContactType) > 0 Or blnTarget) Then intMode = 2

                blnCanActual = blnActual And blnIsTeam And Val(dataRow.Item("Status")) = 0

                intCanTarget = IIf(blnCanTarget, 2, 0)
                intCanActual = IIf(blnCanActual, 1, 0)
                '-------------------------------------------------------------------------------------------------------------
                ' ============================================================================================================
                ' ----- Identify Field Type -----------------------------------------
                strDBFieldName = ""
                If strColumnID.ToUpper().StartsWith("STARTTGT_") And Trim(strActivityID) <> "" Then
                    sEditType = "D" : strDBFieldName = "StartEstimatedDt"
                    IsCanEdit = intMode > 0 And IsBlankActualDt And IsBlankStartActualDt And blnCanTarget : IsMandatory = True

                ElseIf strColumnID.ToUpper().StartsWith("TGT_") And Trim(strActivityID) <> "" Then
                    sEditType = "D" : strDBFieldName = "EstimatedDt"
                    IsCanEdit = intMode > 0 And blnCanTarget And IsBlankActualDt : IsMandatory = True

                ElseIf strColumnID.ToUpper().StartsWith("STARTACT_") And Trim(strActivityID) <> "" Then
                    sEditType = "D" : strDBFieldName = "StartActualDt"
                    IsCanEdit = blnFeedActual And IsBlankActualDt : IsMandatory = False

                ElseIf strColumnID.ToUpper().StartsWith("ACT_") And Trim(strActivityID) <> "" Then
                    sEditType = "D" : strDBFieldName = "ActualDt"
                    IsCanEdit = blnCanActual : IsMandatory = False

                ElseIf strColumnID.ToUpper().StartsWith("REMARKS_") And Trim(strActivityID) <> "" Then
                    sEditType = "C" : strDBFieldName = "Remarks"
                    IsCanEdit = intMode > 0 And (blnCanTarget Or blnCanActual) : IsMandatory = False

                End If
                ' -------------------------------------------------------------------
                ' ============================================================================================================
            End If

            ' ----- Validate Parameters -----------------------------------------
            If Trim(sEditType) = "" Then Return ""
            If Not IsCanEdit Or Trim(strDBTable) = "" Or Trim(strRowIDFieldName) = "" Or Trim(strDBFieldName) = "" Then sEditType = "" : Return ""
            ' -------------------------------------------------------------------

            ' ----- Load Values -------------------------------------------------
            Try
                strDBRowID = Trim(dataRow.Item(strRowIDFieldName))

                If strFieldType = "D" Then
                    strFieldValue = CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName))
                ElseIf strFieldType = "N" Then
                    strValue = "0" & IIf(intFieldPrecision > 0, "." & Replace(Space(intFieldPrecision), " ", "0"), "")
                    strFieldValue = Format(Val(dataRow.Item(strFieldName)), strValue)
                Else : strFieldValue = Trim(Trim(dataRow.Item(strFieldName)))
                End If

                If Trim(strFieldName2) < "" Then strFieldValue2 = Trim(Trim(dataRow.Item(strFieldName2)))

            Catch ex As Exception
            End Try
            If Trim(strDBRowID) = "" Then sEditType = "" : Return ""
            ' -------------------------------------------------------------------

            ' ----- Build Input Field -------------------------------------------
            Select Case sEditType
                Case "D"
                    strFieldName2 = "txtDT" & Trim(strFieldName) & "_" & Trim(strDBRowID)
                    sOnChangeJS = SetJSMethod(dataRow, strColumnID, strActivityID, strDBTable, Trim(strFieldName), Trim(strDBRowID), rowIndex, strDBFieldName, blnTarget, blnActual)
                    strHTML = FrontObject.GetC1DateTextHTML(strFieldName2, "hd" & strFieldName2, _
                            strFieldValue, , IsCanEdit, IsMandatory, , , sOnChangeJS, FrontCommon.ShowMode.OnMouseOver)
                Case "C"
                    strFieldName2 = "txtTEXT" & Trim(strFieldName) & "_" & Trim(strDBRowID)
                    strHTML = FrontObject.GetValidHTMLTextBox(strFieldName2, "hd" & strFieldName2, _
                        strFieldValue, , , IsCanEdit, IsMandatory, , , sOnChangeJS, FrontCommon.ShowMode.OnMouseOver)
                Case "H"
                    strFieldName2 = "txtHELP" & Trim(strFieldName) & "_" & Trim(strDBRowID)
                    strHTML = FrontObject.GetHelpHTMLTextBox(strFieldName2, "hd" & strFieldName2, IsCanEdit, _
                        strFieldValue, strFieldValue2, IsCanEdit, IsMandatory, , , , sOnChangeJS, , , FrontCommon.ShowMode.OnMouseOver)
                Case Else
                    sEditType = "" : Return ""
            End Select
            ' -------------------------------------------------------------------

            Return strHTML
        End Function

        Private Function SetJSMethod(ByVal dataRow As DataRow, ByVal strColumnID As String, ByVal strActivityID As String, ByVal strDBTable As String, ByVal strFieldName As String, ByVal strDBRowID As String, ByVal rowIndex As String, ByVal strDBFieldName As String, ByVal blnTarget As Boolean, ByVal blnActual As Boolean) As String

            ' ------------------------ Declaration And Initialization -----------------------------------------------------
            Dim strFieldName1, strDeliveryTargetCaption, strDeliveryTargetLimit, strPOItemRowID As String
            Dim blnMaintainTargetRevisionLog, intActualDtCount, intCommentCount, intEnclosureCount, intQRPlanned, intTestCount, intCheckListCount, _
                 intSubActLog, intProdCount, iActivityStage, intCanTargetBeyondEndDate, intPOTypeID As Integer

            strFieldName1 = "txtDT" & Trim(strFieldName) & "_" & Trim(strDBRowID)
            strDeliveryTargetCaption = "" : strDeliveryTargetLimit = "" : strPOItemRowID = dataRow.Item("_H_DtlID")

            intPOTypeID = Val(dataRow.Item("POTypeID"))
            intCanTargetBeyondEndDate = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(intPOTypeID < 50, "21", "31") & "~53"))


            intActualDtCount = 0 'intActualDtCount = dtTnADtl.Select("ActualDt is not null").Length (PoTnA.ActualDt)
            intCommentCount = POFxn.POTnAHasComments(strPOItemRowID, CommonFxn.User.ID, POClass.CommentUnreadEnum.All, POClass.CommentForEnum.Anybody)
            intEnclosureCount = 0
            intQRPlanned = 0
            intTestCount = 0
            intCheckListCount = 0
            intSubActLog = 0
            intProdCount = 0

            blnMaintainTargetRevisionLog = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(intPOTypeID < 50, "21", "31") & "~54")) < 1 And _
             intActualDtCount + intCommentCount + intEnclosureCount + intQRPlanned + intTestCount + intCheckListCount + intSubActLog + intProdCount > 0

            ' -------------------------------------------------------------------------------------------------------------
            'sDateType,sPRowId, 

            If strColumnID.ToUpper().StartsWith("STARTTGT_") And Trim(strActivityID) <> "" Then

                Return "CheckStartTargetDate(" & Chr(34) & strFieldName1 & Chr(34) & ", " & Chr(34) & "hd" & strFieldName1 & Chr(34) & " ," & _
                    "" & Chr(34) & Replace(strFieldName1, "Start", "") & Chr(34) & ", " & rowIndex & ", 0, " & IIf(blnTarget, 1, 0) & "," & Chr(34) & strDBTable & Chr(34) & ", " & Chr(34) & strDBFieldName & Chr(34) & ", " & Chr(34) & strDBRowID & Chr(34) & ",1)"

            ElseIf strColumnID.ToUpper().StartsWith("TGT_") And Trim(strActivityID) <> "" Then

                If InStr("__217__217PO__", "_" & strRepoID & "_") > 0 Then      '' PO Track

                    If dataRow.Table.Columns.Contains("_h_POTnA_ActivityStage_" & Trim(strActivityID)) Then
                        iActivityStage = Val(dataRow.Item("_h_POTnA_ActivityStage_" & Trim(strActivityID)))
                    End If

                    ' --- Identify If there is any cap on Date ---------------------------------
                    If iActivityStage < 5 Then
                        If intCanTargetBeyondEndDate < 1 And Not IsDBNull(dataRow.Item("TnA_Delivery_Target")) Then
                            strDeliveryTargetCaption = "Delivery Target Date"
                            strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dataRow.Item("TnA_Delivery_Target"), 0)
                        ElseIf intCanTargetBeyondEndDate < 2 And Not IsDBNull(dataRow.Item("Extended_Date")) Then
                            strDeliveryTargetCaption = "Extended Delivery Date"
                            strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dataRow.Item("Extended_Date"), 0)
                        ElseIf intCanTargetBeyondEndDate < 2 And Not IsDBNull(dataRow.Item("ConfirmDelDt")) Then
                            strDeliveryTargetCaption = "Confirmed Delivery Date"
                            strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dataRow.Item("ConfirmDelDt"), 0)
                        ElseIf intCanTargetBeyondEndDate < 3 And Not IsDBNull(dataRow.Item("ETDDate")) Then
                            strDeliveryTargetCaption = Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(intPOTypeID < 50, "21", "31") & "~25")), "'", "&#039;") & " Date"
                            strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dataRow.Item("ETDDate"), 0)
                        End If
                    End If
                    ' --------------------------------------------------------------------------


                ElseIf InStr("__016__", "_" & strRepoID & "_") > 0 Then         '' SR Track

                    strDeliveryTargetCaption = "" : strDeliveryTargetLimit = ""
                    strDeliveryTargetLimit = CommonFxn.DateCheck.DateToString(dataRow.Item("TnAEndDt"), 0)
                    strDeliveryTargetCaption = strDeliveryTargetLimit

                End If

                Return "CheckTargetDate(" & Chr(34) & strFieldName1 & Chr(34) & ",  " & Chr(34) & "hd" & strFieldName1 & Chr(34) & ", " & _
                      " " & Chr(34) & strDeliveryTargetCaption & Chr(34) & ", " & Chr(34) & strDeliveryTargetLimit & Chr(34) & " , " & rowIndex & ", 0, " & _
                      " " & IIf(blnTarget, 1, 0) & "," & Chr(34) & strDBTable & Chr(34) & "," & Chr(34) & strDBFieldName & Chr(34) & "," & Chr(34) & strDBRowID & Chr(34) & ", 1)"

            ElseIf strColumnID.ToUpper().StartsWith("STARTACT_") And Trim(strActivityID) <> "" Then

                Return "CheckStartActualDate(" & Chr(34) & strFieldName1 & Chr(34) & ", " & Chr(34) & "hd" & strFieldName1 & Chr(34) & " ," & _
                    "" & Chr(34) & Replace(strFieldName1, "StartAct_", "ACT_") & Chr(34) & ", " & rowIndex & "," & strRepoID & ",0, " & IIf(blnActual, 1, 0) & "," & Chr(34) & strDBTable & Chr(34) & "," & Chr(34) & strDBFieldName & Chr(34) & ", " & Chr(34) & strDBRowID & Chr(34) & ",0)"

            ElseIf strColumnID.ToUpper().StartsWith("ACT_") And Trim(strActivityID) <> "" Then

                Return "CheckActualDate(" & Chr(34) & strFieldName1 & Chr(34) & ", " & Chr(34) & "hd" & strFieldName1 & Chr(34) & " , " & rowIndex & ", 0," & Chr(34) & strDBTable & Chr(34) & "," & Chr(34) & strDBFieldName & Chr(34) & "," & Chr(34) & strDBRowID & Chr(34) & ", 0)"

            ElseIf strColumnID.ToUpper().StartsWith("PLN_") And Trim(strActivityID) <> "" Then
                Return "CheckPlanDate(" & Chr(34) & strFieldName1 & Chr(34) & ", " & Chr(34) & "hd" & strFieldName1 & Chr(34) & ",  " & rowIndex & ", " & IIf(blnTarget, 1, 0) & "," & Chr(34) & strDBTable & Chr(34) & "," & Chr(34) & strDBFieldName & Chr(34) & ", " & Chr(34) & strDBRowID & Chr(34) & ", 0)"
            End If


            ' -------------------------------------------------------------------
            Return ""
        End Function

        Private Function GetCellValueString(ByVal dataRow As DataRow, ByVal configRow As DataRow) As String
            Dim intFieldPrecision As Integer
            Dim strNumberFormat, strFieldName, strFieldType, strColumnName As String
            Dim dateFlag As Boolean = False

            GetCellValueString = ""

            strFieldName = configRow.Item("FieldName")
            strFieldType = configRow.Item("FieldType")
            intFieldPrecision = configRow.Item("FieldPrecision")
            'strColumnName = configRow.Item("ColumnNo")

            Try


                If IsDBNull(dataRow.Item(strFieldName)) Then
                    GetCellValueString = ""
                Else
                    If strFieldType = "D" Then
                        GetCellValueString = CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName))
                    ElseIf strFieldType = "W" Then
                        GetCellValueString = Format(dataRow.Item(strFieldName), "ddd")
                    ElseIf strFieldType = "N" Then
                        strNumberFormat = "##,##0" & IIf(intFieldPrecision > 0, "." & Replace(Space(intFieldPrecision), " ", "0"), "")
                        GetCellValueString = Format(dataRow.Item(strFieldName), strNumberFormat)
                    ElseIf strFieldType = "I" Then
                        If intReportMode = 8 And Trim(dataRow.Item(strFieldName)) <> "" Then        ' Export to Excel
                            GetCellValueString = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Replace(Trim(dataRow.Item(strFieldName)), "/", "!~|")
                            'Trim(dataRow.Item(strFieldName))
                        ElseIf intReportMode = 6 Then                                               ' Export to CSV
                            GetCellValueString = Trim(dataRow.Item("_h_" & strFieldName & "_Name"))
                        ElseIf InStr("__0__7__9__", "_" & intReportMode & "_") > 0 And Trim(dataRow.Item(strFieldName)) <> "" Then '  HTML, Word, Form
                            strNumberFormat = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Replace(Trim(dataRow.Item(strFieldName)), "/", "!~|"), "\", "|~!") & _
                                "&Width=" & Val(dataRow.Item("_h_" & strFieldName & "_Width")) & _
                                "&Height=" & Val(dataRow.Item("_h_" & strFieldName & "_Height"))
                            GetCellValueString = "<img src=" & Chr(34) & strNumberFormat & Chr(34) & " alt='' border='0' />"

                        Else
                            GetCellValueString = "&nbsp;"
                        End If

                        'If intReportMode = 0 Or intReportMode = 9 Or intReportMode = 7 Then 'html,word,Form
                        '    Select Case strFieldName
                        '        Case "FileIcon_"
                        '            If Trim(dataRow.Item("FileIcon_")) <> "" Then
                        '                strNumberFormat = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                        '                  & "SRImage\" & Trim(dataRow.Item("_h_ImageName"))
                        '                strNumberFormat = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                        '                        "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strNumberFormat, "/", "!~|") & _
                        '                        "&Width=120&Height=120"
                        '            Else
                        '                strNumberFormat = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/SysImages/clip.gif"
                        '            End If
                        '            GetCellValueString = "<img src='" & strNumberFormat & "' alt='" & dataRow.Item("_h_ReportExtn") & " File' style='border: none' />"
                        '    End Select
                        'ElseIf intReportMode = 6 Then 'To Import In  CSV
                        '    Select Case strFieldName
                        '        Case "FileIcon_"
                        '            strNumberFormat = Trim(dataRow.Item("_h_ImageTitle"))
                        '            GetCellValueString = strNumberFormat
                        '    End Select
                        'Else
                        '    Select Case strFieldName
                        '        Case "FileIcon_"
                        '            If Trim(dataRow.Item("FileIcon_")) <> "" Then   'To Import In Excel
                        '                strNumberFormat = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                        '                  & "SRImage\" & Trim(dataRow.Item("_h_ImageName"))
                        '            Else
                        '                strNumberFormat = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "SysImages\clip.gif"
                        '            End If
                        '            GetCellValueString = strNumberFormat
                        '    End Select

                        'End If

                    ElseIf strFieldType = "Z" And intFieldPrecision > 0 Then
                        GetCellValueString = FrontObject.removeZeros(dataRow.Item(strFieldName), intFieldPrecision)
                    Else
                        GetCellValueString = dataRow.Item(strFieldName)
                    End If
                End If
            Catch ex As Exception
                GetCellValueString = "Error: " & ex.Message
            End Try
        End Function


        Function CreateDatePicker(ByVal dtAnyDate As Object, ByVal iDtFormat As Int16, Optional ByVal blnLong As Boolean = False, Optional ByVal blnCentuary As Boolean = True, Optional ByVal Sep As String = "-") As String
            If IsDBNull(dtAnyDate) Then Return ""
            Dim mFor, yFor, dFor As String


            mFor = "MM" & IIf(blnLong, "M", "")
            yFor = "yy" & IIf(blnCentuary, "yy", "")

            dFor = IIf(iDtFormat = 6, yFor, IIf(iDtFormat = 5, mFor & Sep & "dd", IIf(iDtFormat = 4, "dd" & Sep & mFor, IIf(iDtFormat = 3, mFor & Sep & yFor, IIf(iDtFormat = 2, mFor & Sep & "dd" & Sep & yFor, "dd" & Sep & mFor & Sep & yFor)))))

            CreateDatePicker = Format(dtAnyDate, dFor)
        End Function

        Private Function GetAnchorString(ByVal dRow As DataRow, Optional ByVal intDisplayRowLoop As Integer = 0) As String
            Dim int0Loop As Integer
            Dim strItemParam As String
            Dim dr() As DataRow

            GetAnchorString = ""

            If Mid(strRepoID, 1, 3) = "GEN" Then  ' Gen Def Report
                GetAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" _
                     & Chr(34) & "GDTL" & Chr(34) & ", " _
                     & Chr(34) & strGenID & Chr(34) & ", " _
                     & Chr(34) & strMainID & Chr(34) & ", " _
                     & Chr(34) & dRow.Item("_H_RowID") & IIf(Trim(strWindowFormat) = "", "", "," & strWindowFormat) & Chr(34) & ", " _
                     & Chr(34) & Chr(34) & ", " _
                     & intDisplayRowLoop & ")'>"
            ElseIf Mid(strRepoID, 1, 4) = "ASSO" Or strRepoID = "CUSTDEPT" Then  ' Associate Entry
                GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                     & Chr(34) & IIf(dRow.Item("_H_AssoType") = "01", "CUS", "VEN") & Chr(34) & ", " _
                     & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                     & Chr(34) & Chr(34) & ", " _
                     & Chr(34) & Chr(34) & ", " _
                     & Chr(34) & Chr(34) & ", " _
                     & intDisplayRowLoop & ")'>"

            ElseIf Mid(strRepoID, 1, 4) = "TEAM" Then
                If strGenID = "99" Then 'Team Entry
                    GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "TEAME" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"
                Else 'Sub-Team Entry
                    GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "SUBT" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & strGenID & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"
                End If

                'ElseIf Mid(strRepoID, 1, 4) = "ITEM" Then 'Style Library
                '    GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                '                 & Chr(34) & "ITEM" & Chr(34) & ", " _
                '                 & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                '                 & Chr(34) & Chr(34) & ", " _
                '                 & Chr(34) & Chr(34) & ", " _
                '                 & Chr(34) & Chr(34) & ", " _
                '                 & intDisplayRowLoop & ")'>"
            Else
                Select Case strRepoID
                    Case "007"                                  ' Style Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "SET" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "011"                                  ' Style Library Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "ITEM" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "016"                                  ' SR Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "SRE" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("SR_No") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "018POL"                                  ' Product Offer Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "EnqL"                                  ' Enquiry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "Enquiry" & Chr(34) & ", " _
                             & Chr(34) & "301026000" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "402032000"                                  ' Vendor Enquiry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "402032000" & Chr(34) & ", " _
                             & Chr(34) & "402032000" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "016SIL"                                  ' Sample Invoice Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "PRESALES_SMS_Invoice" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & " " _
                             & ")'>"

                    Case "071"                                  ' Report Configuration
                        Dim strString As String
                        strString = ""

                        strString = dRow.Item("_H_RepId") & "|" & dRow.Item("RepName") & "|" & _
                            dRow.Item("_h_pRowID") & "|" & dRow.Item("_h_ReportString") & "|" & _
                            dRow.Item("_h_ReportText") & "|" & dRow.Item("_h_MoreCriteria")

                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                           & Chr(34) & "REPCONFIG" & Chr(34) & ", " _
                           & Chr(34) & strString & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & intDisplayRowLoop & ")'>"

                    Case "301069000"                                  ' EDI Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "EDIENTRY" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_h_EDIpRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"


                    Case "017", "017PO", "017IL"                         ' PO Entry
                        If Trim(dRow.Item("_H_DtlID")) <> "" Then
                            GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                               & Chr(34) & "POI" & Chr(34) & ", " _
                               & Chr(34) & dRow.Item("_H_POID") & Chr(34) & ", " _
                               & Chr(34) & dRow.Item("_H_DtlID") & Chr(34) & ", " _
                               & Chr(34) & IIf(strRepoID = "117PO", "302015000", "301015000") & Chr(34) & ", " _
                               & Chr(34) & Chr(34) & ", " _
                               & intDisplayRowLoop & ")'>"
                        Else
                            GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                                 & Chr(34) & "BPO" & Chr(34) & ", " _
                                 & Chr(34) & dRow.Item("_H_POID") & Chr(34) & ", " _
                                 & Chr(34) & IIf(strRepoID = "017PO", "302015000", "301015000") & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " _
                                 & intDisplayRowLoop & ")'>"
                        End If

                    Case "VPO_01L", "VPO_11L", "VPO_31L", "VPO_36L"                         ' VPO Entry
                        'If Trim(dRow.Item("_H_DtlID")) <> "" Then
                        '    GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                        '       & Chr(34) & "VPOIENT" & Chr(34) & ", " _
                        '       & Chr(34) & IIf(strRepoID = "VPO_01L", "302041000", IIf(strRepoID = "VPO_11L", "302044000", IIf(strRepoID = "VPO_31L", "302046000", "302048000"))) & Chr(34) & ", " _
                        '       & Chr(34) & strRepoID.Substring(4, 2) & Chr(34) & ", " _
                        '       & Chr(34) & dRow.Item("_H_DtlID") & Chr(34) & ", " _
                        '       & Chr(34) & dRow.Item("_H_VPOID") & Chr(34) & ", " _
                        '       & Chr(34) & IIf(strRepoID = "VPO_01L", "32", IIf(strRepoID = "VPO_11L", "34", IIf(strRepoID = "VPO_31L", "36", "38"))) & Chr(34) & ", " _
                        '       & intDisplayRowLoop & ")'>"
                        'Else
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                            & Chr(34) & "VPOENT" & Chr(34) & ", " _
                            & Chr(34) & IIf(strRepoID = "VPO_01L", "302041000", IIf(strRepoID = "VPO_11L", "302044000", IIf(strRepoID = "VPO_31L", "302046000", "302048000"))) & Chr(34) & ", " _
                            & Chr(34) & strRepoID.Substring(4, 2) & Chr(34) & ", " _
                            & Chr(34) & dRow.Item("_H_VPOID") & Chr(34) & ", " _
                            & Chr(34) & IIf(strRepoID = "VPO_01L", "32", IIf(strRepoID = "VPO_11L", "34", IIf(strRepoID = "VPO_31L", "36", "38"))) & Chr(34) & ", " _
                            & intDisplayRowLoop & ")'>"
                        'End If

                    Case "VPO_InvL"                         ' VPO Invoice Listing
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                           & Chr(34) & IIf(Trim(dRow.Item("InvOrdeType")) = "", "GeneralInvoiceEntry", "VPOINV") & "" & Chr(34) & ", " _
                           & Chr(34) & IIf(Trim(dRow.Item("InvOrdeType")) = "", "301035000", Trim(dRow.Item("_H_InvID"))) & Chr(34) & ", " _
                           & Chr(34) & IIf(Trim(dRow.Item("InvOrdeType")) = "", 1, Trim(dRow.Item("InvOrdeType"))) & Chr(34) & ", " _
                           & Chr(34) & IIf(Trim(dRow.Item("InvOrdeType")) = "", Trim(dRow.Item("_H_InvID")), "301035000") & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & intDisplayRowLoop & ")'>"

                    Case "117", "117PO"                         ' PO Price Comparision
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                           & Chr(34) & "POI" & Chr(34) & ", " _
                           & Chr(34) & dRow.Item("_H_POID") & Chr(34) & ", " _
                           & Chr(34) & dRow.Item("_h_POItemHdrRowID") & Chr(34) & ", " _
                           & Chr(34) & IIf(strRepoID = "117PO", "302015000", "301015000") & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & intDisplayRowLoop & ")'>"

                    Case "217", "217PO"                         ' PO Tracking
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "CAL" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_DtlID") & Chr(34) & ", " _
                             & Chr(34) & IIf(strRepoID = "217PO", "302016000", "301016000") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "217QA"                                  ' PO QA MIS - opens PO TnA
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "BPO" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_POID") & Chr(34) & ", " _
                             & Chr(34) & IIf(strRepoID = "217QAPO", "302015000", "301015000") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "221"                                  ' PO Tracking (Extended) For CAZ
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "PTNA" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_DtlID") & Chr(34) & ", " _
                             & Chr(34) & IIf(strRepoID = "221PO", "302016000", "301016000") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "317"                                  ' PO HIstory
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "PTNA" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_DtlID") & Chr(34) & ", " _
                             & Chr(34) & IIf(strRepoID = "317PO", "302016000", "301016000") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "218"                                  ' PO Pre-Production
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "PTNA" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_DtlID") & Chr(34) & ", " _
                             & Chr(34) & IIf(strRepoID = "218PO", "302016000", "301016000") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "219", "219PO"                         ' PO Modification Log
                        If InStr("--21--22--23--24--25--26--27--28--29--30--", "-" & Format(Val(dRow.Item("_h_ContextType")), "00") & "-") > 0 Then
                            GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                               & Chr(34) & "BPO" & Chr(34) & ", " _
                               & Chr(34) & dRow.Item("_H_POID") & Chr(34) & ", " _
                               & Chr(34) & IIf(strRepoID = "219PO", "302015000", "301015000") & Chr(34) & ", " _
                               & Chr(34) & Chr(34) & ", " _
                               & Chr(34) & Chr(34) & ", " _
                               & intDisplayRowLoop & ")'>"
                        Else
                            GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                               & Chr(34) & "POI" & Chr(34) & ", " _
                                 & Chr(34) & dRow.Item("_H_POID") & Chr(34) & ", " _
                               & Chr(34) & dRow.Item("_h_POItemHdrRowID") & Chr(34) & ", " _
                               & Chr(34) & IIf(strRepoID = "219PO", "302015000", "301015000") & Chr(34) & ", " _
                               & Chr(34) & Chr(34) & ", " _
                               & intDisplayRowLoop & ")'>"

                        End If

                    Case "119"                                  ' Test Report Status
                        If True Or IsDBNull(dRow.Item("TestValidUpTo")) Then
                            GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                            & Chr(34) & "PTNA" & Chr(34) & ", " _
                            & Chr(34) & dRow.Item("_H_POItemDtlRowID") & Chr(34) & ", " _
                            & Chr(34) & IIf(strRepoID = "119PO", "302016000", "301016000") & Chr(34) & ", " _
                            & Chr(34) & Chr(34) & ", " _
                            & Chr(34) & Chr(34) & ", " _
                            & intDisplayRowLoop & ")'>"
                        Else
                            GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                           & Chr(34) & "TESTRA" & Chr(34) & ", " _
                           & Chr(34) & dRow.Item("_H_POTnARowID") & Chr(34) & ", " _
                           & Chr(34) & IIf(strRepoID = "119PO", "302016000", "301016000") & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & intDisplayRowLoop & ")'>"
                        End If

                    Case "343", "344"                          '  Production & Procurement Activity
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                            & Chr(34) & "CAL" & Chr(34) & ", " _
                            & Chr(34) & dRow.Item("_H_DtlID") & Chr(34) & ", " _
                            & Chr(34) & "301016000" & Chr(34) & ", " _
                            & Chr(34) & Chr(34) & ", " _
                            & Chr(34) & Chr(34) & ", " _
                            & intDisplayRowLoop & ")'>"

                    Case "011T"                                  ' Test Report Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                           & Chr(34) & "TESTRE" & Chr(34) & ", " _
                           & Chr(34) & dRow.Item("_h_TestReportRowID") & Chr(34) & ", " _
                           & Chr(34) & dRow.Item("_H_POTnARowID") & Chr(34) & ", " _
                           & Chr(34) & "301016000" & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & intDisplayRowLoop & ")'>"

                    Case "019", "070"                        ' PO vs Shipment Summary
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                           & Chr(34) & "POI" & Chr(34) & ", " _
                           & Chr(34) & dRow.Item("_H_POID") & Chr(34) & ", " _
                           & Chr(34) & dRow.Item("_h_POHdrRowID") & Chr(34) & ", " _
                           & Chr(34) & IIf(strRepoID = "019PO", "302015000", "301015000") & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & intDisplayRowLoop & ")'>"

                    Case "STK076", "STK077"                         ' Stock Statement
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                           & Chr(34) & IIf(strRepoID = "STK077", "CHLNENTMAT", "CHLNENT") & Chr(34) & ", " _
                           & Chr(34) & dRow.Item("_h_ChallanHdrID") & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & intDisplayRowLoop & ")'>"

                    Case "MatAllocL"                         ' PO Material Allocation Listing
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                           & Chr(34) & "PO_MATAllocation" & Chr(34) & ", " _
                           & Chr(34) & "302051000" & Chr(34) & ", " _
                           & Chr(34) & "1" & Chr(34) & ", " _
                           & Chr(34) & dRow.Item("_h_AllocHdrID") & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ", " _
                           & intDisplayRowLoop & ")'>"

                    Case "096"
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                               & Chr(34) & "COMLOG" & Chr(34) & ", " _
                               & Chr(34) & Replace(Replace(Replace(Trim(dRow.Item("_h_CommentNvgString")), Chr(10), ""), Chr(13), ""), Chr(34), "") & Chr(34) & ", " _
                               & Chr(34) & Chr(34) & ", " _
                               & Chr(34) & Chr(34) & ", " _
                               & Chr(34) & Chr(34) & ", " _
                               & intDisplayRowLoop & ")'>"
                        '----------------------------------------------------------------------

                    Case "012045"                                  ' PO Exceptions
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "PTNA" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("Order_Detail_Number") & Chr(34) & ", " _
                             & Chr(34) & IIf(Val(dRow.Item("_h_POTypeID")) > 50, "302016000", "301016000") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "012047"                                  ' SR Exceptions
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "STNA" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_RowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "012048"                                  ' Task to-do Exceptions
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "TTNA" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_RowID") & Chr(34) & ", " _
                             & Chr(34) & CommonFxn.User.ID & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "120"                                  ' QR Inspection Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "QRE" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & Val(dRow.Item("InspectionVersion")) & Chr(34) & ", " _
                             & Chr(34) & Val(dRow.Item("InspectionMode")) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "220"                                  ' QR Calendar

                        If dRow.Item("_H_recType") = 1 _
                                                        And dRow.Item("_H_Status") = 0 _
                                                        And Trim(dRow.Item("_H_VendorID")) <> "" _
                                                        And Trim(dRow.Item("_H_CustomerID")) <> "" _
                                                        And Trim(dRow.Item("_H_QRID")) <> "" _
                                                        And Trim(dRow.Item("_H_ActivityID")) <> "" Then

                            strItemParam = ""           ' dRow.Item("_H_pRowID")
                            dr = dtReport.Select("_H_recType = '" & dRow.Item("_H_recType") & "' and _H_POID = '" & dRow.Item("_H_POID") & "' and _H_ActivityID = '" & dRow.Item("_H_ActivityID") & "' ")
                            For int0Loop = 0 To dr.Length - 1
                                strItemParam &= IIf(Trim(strItemParam) = "", "", "|") _
                                    & dr(int0Loop).Item("_H_pRowID")
                            Next

                            GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                                & Chr(34) & "QRADD" & Chr(34) & ", " _
                                & Chr(34) & dRow.Item("_H_VendorID") _
                                        & "!~|" & dRow.Item("_H_CustomerID") _
                                        & "!~|" & dRow.Item("_H_QRID") _
                                        & "!~|" & dRow.Item("_H_ActivityID") _
                                        & "!~|" & CommonFxn.DateCheck.DateToString(dRow.Item("Date_")) _
                                        & "!~|" & dRow.Item("_H_POType") _
                                        & "!~|" & dRow.Item("_H_CompanyID") _
                                        & "!~|" & strItemParam & Chr(34) & ", " _
                                & Chr(34) & "hdRowLoop" & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " _
                                & intDisplayRowLoop & ")'>"

                        ElseIf dRow.Item("_H_recType") > 0 Then
                            GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                                 & Chr(34) & IIf(dRow.Item("_H_recType") = 2, "TTD", IIf(dRow.Item("_H_recType") = 3, "TTD_N", "PTNA")) & Chr(34) & ", " _
                                 & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                                 & Chr(34) & IIf(Val(dRow.Item("_H_POType")) > 50, "302016000", "301016000") & Chr(34) & ", " _
                                 & Chr(34) & CommonFxn.User.ID & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " _
                                 & intDisplayRowLoop & ")'>"
                        Else
                            GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                                 & Chr(34) & "QRE" & Chr(34) & ", " _
                                 & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                                 & Chr(34) & Val(dRow.Item("InspectionVersion")) & Chr(34) & ", " _
                                 & Chr(34) & Val(dRow.Item("InspectionMode")) & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " _
                                 & intDisplayRowLoop & ")'>"
                        End If

                    Case "021", "022", "022C"                                 ' Invoice Entry; Payment Entry;Commsion Listing
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "INVE" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "023"                                  ' Vessel Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "VESS" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & 1 & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "025"                                  ' Claim Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "CLAIM" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_RowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "025W"                                  ' Claim Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "CLAIM" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_RowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "QI018"                                  ' Quality Issue
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "QualityIssue" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_RowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"
                    Case "DN01"                                  ' Debit Note Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "DEBITNOTE" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_RowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "0280"                                  ' Vessel (Final) Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "VESS" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_VslpRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "0282"                                  ' Vessel (Initial) Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "VESS" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_VslpRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "127"                                  ' Compliance Audit
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "AUDIT" & Chr(34) & ", " _
                             & Chr(34) & strMoreCriteria & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("Audit_No") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "USER"              ' User Master Report
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "USER" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pUserID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "AADD"              ' Associate Address Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "AADD" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_AssoType") & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_AddrType") & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_AddrRowID") & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "ACON"              ' Associate Contact Entry
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "ACON" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_AssoType") & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_ContactType") & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_ContactRowID") & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"
                    Case "VPO_PDTL"              ' Vendor Payment Detail Added By DK--22July15(Toram Cutomization0
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "VPOPaymentEntry" & Chr(34) & ", " _
                             & Chr(34) & "302049000" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("pRowID") & Chr(34) & ", " _
                             & "1)'>"
                    Case "ARTICLE39L"              ' Article Issue--By DK 10OC2015
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "ARTICLE_ENTRY" & Chr(34) & ", " _
                             & Chr(34) & "301039000" & Chr(34) & ", " _
                              & Chr(34) & "39" & Chr(34) & ",1, " _
                             & Chr(34) & dRow.Item("pRowID") & Chr(34) & " " _
                             & ")'>"
                    Case "ARTICLE40L"              ' Article Receive--By DK 10OC2015
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "ARTICLE_ENTRY" & Chr(34) & ", " _
                             & Chr(34) & "301040000" & Chr(34) & ", " _
                             & Chr(34) & "40" & Chr(34) & ",1, " _
                             & Chr(34) & dRow.Item("pRowID") & Chr(34) & " " _
                             & ")'>"
                    Case "MRP_14"              ' MRP Cosnumation Monitoring
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "MRP" & Chr(34) & ", " _
                             & Chr(34) & "302031000" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("POItemRowID") & Chr(34) & ",1, " _
                             & Chr(34) & dRow.Item("pRowID") & Chr(34) & " " _
                             & ")'>"

                    Case "GT"                                 ' Group Testing
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "GTEnt" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "LIS_ST"                                 ' Shipment Tracking
                        GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "INVE" & Chr(34) & ", " _
                             & Chr(34) & dRow.Item("_H_pRowID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " _
                             & intDisplayRowLoop & ")'>"

                    Case "MIS081"                 ' Order Analysis
                        'Ashish
                        Dim i, yy, mm, dd As Integer
                        Dim setDefValue, SetText, FullSetText As String
                        Dim dtStart, dtEnd As Date

                        setDefValue = "" : SetText = "" : FullSetText = ""
                        dtStart = Nothing : dtEnd = Nothing

                        For i = 0 To dRow.Table.Columns.Count
                            If (i = intDisplayRowLoop) Then
                                strValue = dRow.Item("dt")
                                yy = System.Math.DivRem(dRow.Item("dt"), 100, yy)
                                mm = dRow.Item("dt") / 100

                                dtEnd = CommonFxn.DateCheck.GetLastDateOfMonth(CommonFxn.DateCheck.GetStringToDate("1-" & Format(mm, "00") & "-" & yy, intDtFormat))
                                setDefValue = "MIS088||1/1/2000|" & dtEnd.ToString & Replace(Space(20), " ", "|") _
                                            & "11||1|1|" & Replace(Space(6), " ", "|") & "||||" _
                                            & "1" & Replace(Space(4), " ", "|") & "1"

                                GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                                    & Chr(34) & "ORDERDT" & Chr(34) & ", " _
                                    & Chr(34) & Chr(34) & ", " _
                                    & Chr(34) & setDefValue & Chr(34) & ", " _
                                    & Chr(34) & SetText & Chr(34) & ", " _
                                    & Chr(34) & FullSetText & Chr(34) & ", " _
                                    & intDisplayRowLoop & ")'>"
                            End If
                        Next
                        'End Ashish
                        'GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                        '     & Chr(34) & "ORDERDT" & Chr(34) & ", " _
                        '     & Chr(34) & dRow.Item("dt") & Chr(34) & ", " _
                        '     & Chr(34) & dRow.Item("Months") & Chr(34) & ", " _
                        '     & Chr(34) & Chr(34) & ", " _
                        '     & Chr(34) & Chr(34) & ", " _
                        '     & intDisplayRowLoop & ")'>"
                        'Case "MIS082"                 ' Order Analysis Drill Down
                        '    GetAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                        '         & Chr(34) & "ORDERDrill" & Chr(34) & ", " _
                        '         & Chr(34) & dRow.Item("XValue1") & Chr(34) & ", " _
                        '         & Chr(34) & dRow.Item("XValue2") & Chr(34) & ", " _
                        '         & Chr(34) & dRow.Item("XValue3") & Chr(34) & ", " _
                        '         & Chr(34) & Chr(34) & ", " _
                        '         & intDisplayRowLoop & ")'>"

                    Case "012"                       ' T n A



                End Select
            End If
        End Function
        Private Function GetColumnAnchorString(ByVal dRow As DataRow, ByVal configRow As DataRow, Optional ByVal intDisplayRowLoop As Integer = 0) As String
            Dim strAnchorString, strFieldName, strFieldName2, strValue As String


            strAnchorString = "" : strFieldName2 = "" : strValue = ""
            strFieldName = configRow.Item("FieldName")

            Select Case strRepoID
                Case "017", "017PO", "017IL"                                  ' PO Listing - Open PO Nav
                    If Trim(strFieldName) = "Item_BriefDescription" Or Trim(strFieldName) = "Customer_Item_Reference" _
                            Or Trim(strFieldName) = "FileNumber" Then
                        strFieldName2 = ""
                        Try
                            strFieldName2 = dRow.Item(strFieldName)
                        Catch ex As Exception
                        End Try

                        'strValue = ""
                        'If Trim(strFieldName2) <> "" Then
                        '    arrVal = strSelectionCriteria.Split("|")
                        '    If arrVal.Length < 120 Then ReDim Preserve arrVal(119)
                        '    For ijk = 0 To arrVal.Length - 1
                        '        If Trim(strValue) <> "" Then strValue &= "|"
                        '        If ijk = 30 Then
                        '            strValue &= IIf(Trim(strFieldName) = "FileNumber", "11", "21")
                        '        ElseIf ijk = 46 Then
                        '            strValue &= Trim(strFieldName2)
                        '        Else : strValue &= Trim(arrVal(ijk))
                        '        End If
                        '    Next

                        'Else : strValue = strSelectionCriteria
                        'End If

                        'strValue2 = strSetText

                        strAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" _
                             & Chr(34) & "PONAV" & Chr(34) & ", " _
                             & Chr(34) & IIf(strRepoID = "017PO", "302015000", "301015000") & Chr(34) & ", " _
                             & Chr(34) & IIf(strRepoID = "017PO", "900012", "900011") & Chr(34) & ", " _
                             & Chr(34) & "0" & Chr(34) & ", " _
                             & Chr(34) & "" & Chr(34) & ", " _
                             & Chr(34) & "" & Chr(34) & ", " _
                             & Chr(34) & FrontObject.FixURL(Trim(strFieldName2), False) & Chr(34) & " " _
                             & ")'>"
                    End If

                Case "217QA"                                  ' PO QA MIS - opens PO TnA Wizard
                    If UCase(Mid(strFieldName, 1, 4)) = "TGT_" Or UCase(Mid(strFieldName, 1, 4)) = "ACT_" _
                            Or UCase(Mid(strFieldName, 1, 9)) = "STARTTGT_" Or UCase(Mid(strFieldName, 1, 9)) = "STARTACT_" _
                            Or UCase(Mid(strFieldName, 1, 4)) = "DAY_" Or UCase(Mid(strFieldName, 1, 4)) = "STT_" Then

                        strFieldName2 = "_h_POTnA_RowID" & strFieldName.Split("_")(1)
                        Try
                            strValue = dRow.Item(strFieldName2)
                        Catch ex As Exception
                        End Try
                        If Trim(strValue) <> "" Then
                            strAnchorString = "<A class='questions' href='javascript:jsCallMasterForm(" _
                                 & Chr(34) & "POTNAWIZ" & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " _
                                 & Chr(34) & IIf(strRepoID = "217QAPO", "302016000", "301016000") & Chr(34) & ", " _
                                 & Chr(34) & Trim(strValue) & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " _
                                 & Chr(34) & "00000" & "00000" & "11110" & "01000" & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " _
                                 & intDisplayRowLoop & ")'>"
                        End If
                    End If

                Case "343", "344"
                    If Trim(strFieldName) = "POTnA_ProdQty" Then
                        strValue = ""
                        Try
                            strValue = dRow.Item("_H_POTnAID")
                        Catch ex As Exception
                        End Try
                        If Trim(strValue) <> "" Then
                            strAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" _
                                & Chr(34) & "TNA_PROD_FEED" & Chr(34) & ", " _
                                & Chr(34) & Trim(strValue) & Chr(34) & ", " _
                                & Chr(34) & "301016000" & Chr(34) & ")'>"
                        End If
                    End If
            End Select

            Return strAnchorString
        End Function
        Private Function GetAnchorStringMIS(ByVal dRow As DataRow, ByVal strReportID As String, Optional ByVal ColumnNo As Integer = 0) As String

            GetAnchorStringMIS = ""
            Select Case strRepoID
                Case "MIS081"                 ' Order Analysis
                    'Ashish
                    Dim i, yy As Integer
                    Dim setDefValue As String
                    Dim dtStart, dtEnd As Date

                    setDefValue = ""
                    dtStart = Nothing : dtEnd = Nothing

                    If ColumnNo = 1 Then        'Opren Order
                        strValue = "01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString
                        dtEnd = CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat)
                        dtEnd = dtEnd.AddDays(-1)
                        setDefValue = "MIS088||1-1-2000|" & CommonFxn.DateCheck.DateToString(dtEnd) & Replace(Space(18), " ", "|") _
                                        & "11|||1|1||0||1|0|0||$$NEXTLEVEL$$|0|0|||0|" _
                                        & Replace(Space(42), " ", "|")
                        For i = 81 To 119
                            If Trim(arrParamString(i)) <> "" Then
                                setDefValue &= Replace(arrParamString(i), "'", "") & "|"
                            End If
                        Next
                    ElseIf ColumnNo = 2 Then        'New Order Received
                        strValue = "01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString
                        dtStart = CommonFxn.DateCheck.GetFirstDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        ' dtStart = CommonFxn.DateCheck.GetFirstDateOfMonth("01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString)
                        dtEnd = CommonFxn.DateCheck.GetLastDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        setDefValue = "MIS088||" & CommonFxn.DateCheck.DateToString(dtStart) & "|" & CommonFxn.DateCheck.DateToString(dtEnd) & Replace(Space(18), " ", "|") _
                                      & "75|||1|1||0||1|0|0||$$NEXTLEVEL$$|0|0|||1|" _
                                        & Replace(Space(42), " ", "|")
                        For i = 81 To 119
                            If Trim(arrParamString(i)) <> "" Then
                                setDefValue &= Replace(arrParamString(i), "'", "") & "|"
                            End If
                        Next
                    ElseIf ColumnNo = 4 Then    'Shipment BackLog
                        strValue = "01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString
                        dtEnd = CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat)
                        dtEnd = dtEnd.AddDays(-1)
                        setDefValue = "MIS088||1-1-2000|" & CommonFxn.DateCheck.DateToString(dtEnd) & Replace(Space(18), " ", "|") _
                                           & "11|||0|1||0||1|0|0||$$NEXTLEVEL$$|0|0|||0|" _
                                        & Replace(Space(42), " ", "|")
                        For i = 81 To 119
                            If Trim(arrParamString(i)) <> "" Then
                                setDefValue &= Replace(arrParamString(i), "'", "") & "|"
                            End If
                        Next
                    ElseIf ColumnNo = 5 Then        'Shipment targeted
                        strValue = "01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString
                        dtStart = CommonFxn.DateCheck.GetFirstDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        ' dtStart = CommonFxn.DateCheck.GetFirstDateOfMonth("01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString)
                        dtEnd = CommonFxn.DateCheck.GetLastDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        setDefValue = "MIS088||" & CommonFxn.DateCheck.DateToString(dtStart) & "|" & CommonFxn.DateCheck.DateToString(dtEnd) & Replace(Space(18), " ", "|") _
                                        & "11|||1|1||0||1|0|0||$$NEXTLEVEL$$|0|0|||1|" _
                                        & Replace(Space(42), " ", "|")
                        For i = 81 To 119
                            If Trim(arrParamString(i)) <> "" Then
                                setDefValue &= Replace(arrParamString(i), "'", "") & "|"
                            End If
                        Next
                    ElseIf ColumnNo = 6 Then    'Order Shipped
                        strValue = "01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString
                        dtStart = CommonFxn.DateCheck.GetFirstDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        ' dtStart = CommonFxn.DateCheck.GetFirstDateOfMonth("01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString)
                        dtEnd = CommonFxn.DateCheck.GetLastDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        setDefValue = "MIS088||1-1-2000|" & CommonFxn.DateCheck.DateToString(dtEnd) & Replace(Space(18), " ", "|") _
                                        & "65|||1|1||0||1|0|0||$$NEXTLEVEL$$|0|0|||1|" _
                                        & Replace(Space(42), " ", "|")
                        For i = 81 To 119
                            If Trim(arrParamString(i)) <> "" Then
                                setDefValue &= Replace(arrParamString(i), "'", "") & "|"
                            End If
                        Next
                    ElseIf ColumnNo = 7 Then        'Cancel 
                        strValue = "01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString
                        dtStart = CommonFxn.DateCheck.GetFirstDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        ' dtStart = CommonFxn.DateCheck.GetFirstDateOfMonth("01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString)
                        dtEnd = CommonFxn.DateCheck.GetLastDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        setDefValue = "MIS088||1-1-2000|" & CommonFxn.DateCheck.DateToString(dtEnd) & Replace(Space(18), " ", "|") _
                                        & "50|||1|1||0||1|0|0||$$NEXTLEVEL$$|0|0|||1|" _
                                        & Replace(Space(42), " ", "|")
                        For i = 81 To 119
                            If Trim(arrParamString(i)) <> "" Then
                                setDefValue &= Replace(arrParamString(i), "'", "") & "|"
                            End If
                        Next
                    ElseIf ColumnNo = 8 Then        'Balance Shipment
                        strValue = "01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString
                        dtEnd = CommonFxn.DateCheck.GetLastDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        setDefValue = "MIS088||1-1-2000|" & CommonFxn.DateCheck.DateToString(dtEnd) & Replace(Space(18), " ", "|") _
                                           & "11|||0|1||0||1|0|0||$$NEXTLEVEL$$|0|0|||0|" _
                                        & Replace(Space(42), " ", "|")
                        For i = 81 To 119
                            If Trim(arrParamString(i)) <> "" Then
                                setDefValue &= Replace(arrParamString(i), "'", "") & "|"
                            End If
                        Next
                    ElseIf ColumnNo = 9 Then        'Pending Order to execute
                        'dtStart = CommonFxn.DateCheck.GetStringToDate("1-1-2000", intDtFormat)
                        strValue = "01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString
                        dtEnd = CommonFxn.DateCheck.GetLastDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        setDefValue = "MIS088||1-1-2000|" & CommonFxn.DateCheck.DateToString(dtEnd) & Replace(Space(18), " ", "|") _
                                        & "11|||1|1||0||1|0|0||$$NEXTLEVEL$$|0|0|||0|" _
                                        & Replace(Space(42), " ", "|")
                        For i = 81 To 119
                            If Trim(arrParamString(i)) <> "" Then
                                setDefValue &= Replace(arrParamString(i), "'", "") & "|"
                            End If
                        Next
                    ElseIf ColumnNo = 22 Then        'New Order Received Summary
                        ''dtStart = CommonFxn.DateCheck.GetStringToDate("1-1-2000", intDtFormat)
                        'strValue = "01-" & Format(dRow.Item("dt") Mod 100, "00") & "-" & System.Math.DivRem(dRow.Item("dt"), 100, yy).ToString
                        'dtEnd = CommonFxn.DateCheck.GetLastDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        setDefValue = "MIS088||" & arrParamString(2) & "|" & arrParamString(3) & Replace(Space(18), " ", "|") _
                                        & "11|||1|1||0||1|0|0||$$NEXTLEVEL$$|0|0|||0|" _
                                        & Replace(Space(42), " ", "|")
                        For i = 81 To 119
                            If Trim(arrParamString(i)) <> "" Then
                                setDefValue &= Replace(arrParamString(i), "'", "") & "|"
                            End If
                        Next
                    ElseIf ColumnNo = 25 Then        'Shipment targeted Summary
                        dtStart = CommonFxn.DateCheck.GetFirstDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        dtEnd = CommonFxn.DateCheck.GetLastDateOfMonth(CommonFxn.DateCheck.GetStringToDate(strValue, intDtFormat))
                        setDefValue = "MIS088||" & CommonFxn.DateCheck.DateToString(dtStart) & "|" & CommonFxn.DateCheck.DateToString(dtEnd) & Replace(Space(18), " ", "|") _
                                           & "11|||0|1||0||1|0|0||$$NEXTLEVEL$$|0|0|||0|" _
                                        & Replace(Space(42), " ", "|")
                        For i = 81 To 119
                            If Trim(arrParamString(i)) <> "" Then
                                setDefValue &= Replace(arrParamString(i), "'", "") & "|"
                            End If
                        Next
                    End If

                    If ColumnNo = 2 Then
                        GetAnchorStringMIS = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
& Chr(34) & strReportID & Chr(34) & ", " _
& Chr(34) & "401071000" & Chr(34) & ", " _
& Chr(34) & Replace(Replace(setDefValue, "#", "%23"), "&", "%26") & Chr(34) & ", " _
& Chr(34) & Replace(Replace(strSetText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
& Chr(34) & Replace(Replace(strFullSetText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
& Chr(34) & "0" & Chr(34) & ")'>"
                    Else
                        GetAnchorStringMIS = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
& Chr(34) & strReportID & Chr(34) & ", " _
& Chr(34) & "401071000" & Chr(34) & ", " _
& Chr(34) & Replace(Replace(setDefValue, "#", "%23"), "&", "%26") & Chr(34) & ", " _
& Chr(34) & Replace(Replace(strSetText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
& Chr(34) & Replace(Replace(strFullSetText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
& Chr(34) & "0" & Chr(34) & ")'>"
                    End If

            End Select
        End Function
        Private Sub PutValue(ByVal intReportMode As Integer, ByVal strString As String)
            If intReportMode = 0 Then
                Response.Write(Replace(strString, "&nbsp;", ""))
            ElseIf intReportMode = 6 Then
                fw.WriteLine(Replace(strString, "&nbsp;", ""))
            Else
                fw.WriteLine(Replace(strString, "&nbsp;", ""))
            End If
        End Sub
#End Region

#Region "Get Vessel Invoice No"
        Public Function VesselWiseInvoiceNo(ByVal sVesselHdrID As String) As String
            Dim strSql, strValue As String
            If sVesselHdrID = "" Then Return ""
            strValue = ""
            strSql = " Select Isnull(InvHdr.InvNo,'') As InvNo,InvHdr.pRowID From VesselAWBDtl AWB2    Inner Join InvoiceHdr InvHdr On InvHdr.AWBNo = AWB2.pRowID	"
            strSql &= " Where AWB2.VesselHdrID='" & sVesselHdrID & "' "
            ds = CommonFxn.GetData(strSql)
            If ds.Tables(0).Rows.Count < 1 Then Return ""
            For T = 0 To ds.Tables(0).Rows.Count - 1

                If T > 0 Then strValue &= "<br> "
                'strValue &= "<a class='questions'  >" & Trim(ds.Tables(0).Rows(T).Item("InvNo")) & "</a>"
                strValue &= "<a class='questions' title='Invoice No' href=javascript:jsCallMasterForm(" & Chr(34) & "INVENTRY" & Chr(34) & "," & Chr(34) & Trim(ds.Tables(0).Rows(T).Item("pRowID")) & Chr(34) & "," & Chr(34) & "0" & Chr(34) & "," & Chr(34) & "301031000" & Chr(34) & ") >" & Trim(ds.Tables(0).Rows(T).Item("InvNo")) & "</a>"

            Next

            Return strValue
        End Function
#End Region

#Region " Get & Save User Config "
        Private Sub GetUserConfig()
            If Not blnFieldPickerApplicable Then Exit Sub

            'Dim intLoop, intColLoop As Integer
            'Dim DataSet As DataSet
            'Dim strSql, strView As String
            'Dim blnUserConfig As Boolean

            'If Trim(strURepID) <> "" Then
            '    blnUserConfig = RepFxn.RetrieveInfo("userRepColumn", "RepID = '" & strRepoID & "' And URepID = '" & strURepID & "' ", "Count(*)") > 0
            '    'ElseIf Trim(strURepID) = "" And strRepoID = "MIS083" Then
            '    '   blnUserConfig = RepFxn.RetrieveInfo("userRepConfig", "RepID = '" & strRepoID & "' And UserID = 'DEL0MIS083' ", "Count(*)") > 0
            'ElseIf (Trim(strRepoID) = "MIS082") Or (Trim(strRepoID) = "MIS083") Then '[Pooja][26/May/2007]
            '    blnUserConfig = RepFxn.RetrieveInfo("UserRepConfigPO", "RepID = '" & strRepoID & "' And UserID = 'DEL0MIS082' ", "Count(*)") > 0
            'ElseIf (Trim(strRepoID) = "ADMDA1") Then
            '    blnUserConfig = RepFxn.RetrieveInfo("userRepConfigPO", "RepID = '" & strRepoID & "' And UserID = '" & CommonFxn.User.ID & "' ", "Count(*)") > 0
            'Else
            '    blnUserConfig = RepFxn.RetrieveInfo("userRepConfig", "RepID = '" & strRepoID & "' And UserID = '" & CommonFxn.User.ID & "' ", "Count(*)") > 0
            'End If

            'If strRepoID = "217" Then               ' PO Tracking
            '    strView = "(Select RepID, ColumnNo, ColumnName, " & _
            '        " FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap " & _
            '        " From sysRepConfig Where RepID = '" & strRepoID & "' " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~01' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Target Date' As ColumnName, " & _
            '        " 'StartTGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3) " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~02' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Target Date' As ColumnName, " & _
            '        " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~11' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Actual Date' As ColumnName, " & _
            '        " 'StartAct_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3)" & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~12' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Actual Date' As ColumnName, " & _
            '        " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~13' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
            '        " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        " ) "
            '    '"                Union                              " & _
            '    '" Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Target Date' As ColumnName, " & _
            '    '" 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '    '" From GenMst Where GenID = '045' And recEnable = 1 " & _
            '    '" " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '    '"                Union                              " & _
            '    '" Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - Completion Date' As ColumnName, " & _
            '    '" 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '    '" From GenMst Where GenID = '045' And recEnable = 1 " & _
            '    '" " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '    '"                Union                              " & _
            '    '" Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~3' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
            '    '" 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 1 As FieldWrap " & _
            '    '" From GenMst Where GenID = '045' And recEnable = 1 " & _
            '    '" " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '    '" ) "
            'ElseIf strRepoID = "217QA" Then               ' PO QA MIS
            '    strView = "(Select RepID, ColumnNo, ColumnName, " & _
            '        " FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap " & _
            '        " From sysRepConfig Where RepID = '" & strRepoID & "' " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Target Date' As ColumnName, " & _
            '        " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - Completion Date' As ColumnName, " & _
            '        " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~6' As ColumnNo, MainDescr +' - Days' As ColumnName, " & _
            '        " 'DAY_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~7' As ColumnNo, MainDescr +' - Completion & Timeliness' As ColumnName, " & _
            '        " 'STT_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 1 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        " ) "
            'ElseIf strRepoID = "221" Then               ' Order Tracking For CAZ
            '    strView = "(Select RepID, ColumnNo, ColumnName, " & _
            '        " FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap " & _
            '        " From sysRepConfig Where RepID = '" & strRepoID & "' " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~01' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Target Date' As ColumnName, " & _
            '        " 'StartTGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3) " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~02' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Target Date' As ColumnName, " & _
            '        " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~11' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Submission ' Else 'Start ' End) +' Actual Date' As ColumnName, " & _
            '        " 'StartAct_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 And numVal3 in(2,3)" & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~12' As ColumnNo, MainDescr +' - ' +(Case When numVal3=2 Then 'Approval ' When numVal3=3 Then 'Completion ' Else '' End) +' Actual Date' As ColumnName, " & _
            '        " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~13' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
            '        " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        " ) "
            'ElseIf strRepoID = "317" Then               ' PO History
            '    strView = "(Select RepID, ColumnNo, ColumnName, " & _
            '        " FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap " & _
            '        " From sysRepConfig Where RepID = '" & strRepoID & "' " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Target Date' As ColumnName, " & _
            '        " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - Completion Date' As ColumnName, " & _
            '        " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~3' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
            '        " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 1 As FieldWrap " & _
            '        " From GenMst Where GenID = '045' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " "
            '    strSql = "Select pGenRowID,numval3 From GenMst " & _
            '            " Where GenID = '045' And recEnable = 1 Order by pGenRowID  "
            '    DataSet = CommonFxn.GetData(strSql)
            '    For intColLoop = 0 To DataSet.Tables(0).Rows.Count - 1
            '        If Left(DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID"), 3) = "SYS" Then
            '            strView &= "        Union                              " & _
            '                   " Select '" & strRepoID & "' As RepID, '011~" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "~3' As ColumnNo, MainDescr +' - Inspector Name' As ColumnName, " & _
            '                    " 'Inspector_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '                   " From GenMst Where GenID = '045' And recEnable = 1  And pGenRowID='" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "'" & _
            '                    " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " "
            '            strView &= "        Union                              " & _
            '                   " Select '" & strRepoID & "' As RepID, '011~" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "~4' As ColumnNo, MainDescr +' - AcceptedQuantity' As ColumnName, " & _
            '                    " 'AcceptedQuantity_'+pGenRowID As FieldName, 'N' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '                   " From GenMst Where GenID = '045' And recEnable = 1  And pGenRowID='" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "'" & _
            '                     " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " "
            '        ElseIf DataSet.Tables(0).Rows(intColLoop).Item("numval3") > 0 Then
            '            strView &= "        Union                              " & _
            '                 " Select '" & strRepoID & "' As RepID, '011~" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "~5' As ColumnNo, MainDescr +' - ExpiryDate' As ColumnName, " & _
            '                 " 'ExpiryDate_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '                 " From GenMst Where GenID = '045' And recEnable = 1  And pGenRowID='" & DataSet.Tables(0).Rows(intColLoop).Item("pGenRowID") & "'" & _
            '                 " " & IIf(blnUserConfig, "", " And LocID = 'SYS' ") & " "

            '        End If
            '    Next
            '    strView &= " ) "

            'ElseIf strRepoID = "016" Then            ' Sample Tracking
            '    strView = "(Select RepID, ColumnNo, ColumnName, " & _
            '        " FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap " & _
            '        " From sysRepConfig Where RepID = '" & strRepoID & "' " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '010~'+MainID+'~1' As ColumnNo, MainDescr As ColumnName, " & _
            '        " 'TSPC_'+MainID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 0 As FieldWidth, 1 As FieldWrap " & _
            '        " From sysData22 Where GenID = '12' " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~1' As ColumnNo, MainDescr +' - Target Date' As ColumnName, " & _
            '        " 'TGT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '047' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'DEL' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~2' As ColumnNo, MainDescr +' - Completion Date' As ColumnName, " & _
            '        " 'ACT_'+pGenRowID As FieldName, 'D' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 0 As FieldWrap " & _
            '        " From GenMst Where GenID = '047' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'DEL' ") & " " & _
            '        "                Union                              " & _
            '        " Select '" & strRepoID & "' As RepID, '011~'+pGenRowID+'~3' As ColumnNo, MainDescr +' - Remarks' As ColumnName, " & _
            '        " 'Remarks_'+pGenRowID As FieldName, 'C' FieldType, 0 As FieldPrecision, 0 As FieldFormula, 12 As FieldWidth, 1 As FieldWrap " & _
            '        " From GenMst Where GenID = '047' And recEnable = 1 " & _
            '        " " & IIf(blnUserConfig, "", " And LocID = 'DEL' ") & " " & _
            '        " ) "
            '    '========================================================================================================================================
            '    '========================================================================================================================================
            'ElseIf (Trim(strRepoID) = "MIS082") Or (Trim(strRepoID) = "MIS083") Or (Trim(strRepoID) = "ADMDA1") Then   '[Pooja][26/May/2007]
            '    strView = "sysRepConfigPO "
            'Else
            '    strView = "sysRepConfig"
            'End If

            ''strSql = " Select sys.ColumnNo, sys.ColumnName, sys.FieldName, " & _
            ''    " sys.FieldType, sys.FieldPrecision, sys.FieldFormula, " & _
            ''    " ISNULL(us.SeqNo,9999) As SeqNo, ISNULL(us.OrderbySeq,0) " & _
            ''    " From " & strView & " sys " & _
            ''    " " & IIf(blnUserConfig, " Inner ", " Left ") & " Join userRepConfig us " & _
            ''    "           On us.RepID = sys.RepID " & _
            ''    "               And us.ColumnNo = sys.ColumnNo " & _
            ''    "               And us.UserID = '" & CommonFxn.User.ID & "' " & _
            ''    " Where sys.RepID = '" & strRepoID & "' " & _
            ''    " Order by SeqNo Asc, sys.ColumnNo Asc, ColumnName Asc "

            ''strSql &= "         " & Chr(253) & "            " & _
            ''    " Select sys.FieldName " & _
            ''    " From " & strView & " sys   " & _
            ''    " Inner Join userRepConfig us on us.RepID = sys.RepID " & _
            ''    "               And us.ColumnNo = sys.ColumnNo " & _
            ''    "               And us.UserID = '" & CommonFxn.User.ID & "' " & _
            ''    "               And us.OrderBySeq > 0 " & _
            ''    " Where sys.RepID = '" & strRepoID & "'" & _
            ''    " Order by OrderBySeq Asc "

            'strSql = " Select sys.ColumnNo, sys.ColumnName, sys.FieldName, " & _
            '    " sys.FieldType, sys.FieldPrecision, sys.FieldFormula, sys.FieldWidth, sys.FieldWrap, " & _
            '    " ISNULL(us.SeqNo,9999) As SeqNo, ISNULL(us.OrderbySeq,0) " & _
            '    " From " & strView & " sys "
            'If Trim(strURepID) <> "" Then
            '    strSql &= " " & IIf(blnUserConfig, " Inner ", " Left ") & " Join userRepColumn us " & _
            '        "           On us.RepID = sys.RepID " & _
            '        "               And us.ColumnNo = sys.ColumnNo " & _
            '        "               And us.URepID = '" & strURepID & "' "
            'ElseIf (Trim(strRepoID) = "MIS082") Or (Trim(strRepoID) = "MIS083") Then '[Pooja] [26/May/2007]
            '    strSql &= " " & IIf(blnUserConfig, " Inner ", " Left ") & " Join userRepConfigPO us " & _
            '            "           On us.RepID = sys.RepID " & _
            '            "           And us.ColumnNo = sys.ColumnNo " & _
            '            "           And us.UserID = 'DEL0MIS082' "

            'Else
            '    strSql &= " " & IIf(blnUserConfig, " Inner ", " Left ") & " Join userRepConfig us " & _
            '        "           On us.RepID = sys.RepID " & _
            '        "               And us.ColumnNo = sys.ColumnNo " & _
            '        "               And us.UserID = '" & CommonFxn.User.ID & "' "
            'End If
            'strSql &= " Where sys.RepID = '" & strRepoID & "' " & _
            '    " Order by SeqNo Asc, sys.ColumnNo Asc, ColumnName Asc "


            'strSql &= "         " & Chr(253) & "            " & _
            '                    " Select sys.FieldName " & _
            '                    " From " & strView & " sys   "

            'If Trim(strURepID) <> "" Then
            '    strSql &= " Inner Join userRepColumn us on us.RepID = sys.RepID " & _
            '        "               And us.ColumnNo = sys.ColumnNo " & _
            '        "               And us.URepID = '" & strURepID & "' " & _
            '        "               And us.OrderBySeq > 0 "
            '    'ElseIf (Trim(strURepID) = "") Then
            '    '    strSql &= " Inner Join userRepConfig us on us.RepID = sys.RepID " & _
            '    '        "               And us.ColumnNo = sys.ColumnNo " & _
            '    '        "               And us.UserID = 'DEL0MIS083'" & _
            '    '        "               And us.OrderBySeq > 0 "
            'ElseIf (Trim(strRepoID) = "MIS082") Or (Trim(strRepoID) = "MIS083") Then '[Pooja] [26/May/2007]
            '    strSql &= " Inner Join userRepConfigPO us on us.RepID = sys.RepID " & _
            '        "               And us.ColumnNo = sys.ColumnNo " & _
            '        "               And us.UserID = 'DEL0MIS082'" & _
            '        "               And us.OrderBySeq > 0 "
            'ElseIf (Trim(strRepoID) = "ADMDA1") Then
            '    strSql &= " Inner Join userRepConfigPO us on us.RepID = sys.RepID " & _
            '         "               And us.ColumnNo = sys.ColumnNo " & _
            '         "               And us.UserID = '" & CommonFxn.User.ID & "' " & _
            '         "               And us.OrderBySeq > 0 "
            'Else
            '    strSql &= " Inner Join userRepConfig us on us.RepID = sys.RepID " & _
            '        "               And us.ColumnNo = sys.ColumnNo " & _
            '        "               And us.UserID = '" & CommonFxn.User.ID & "' " & _
            '        "               And us.OrderBySeq > 0 "
            'End If
            'strSql &= " Where sys.RepID = '" & strRepoID & "'" & _
            '    " Order by OrderBySeq Asc "
            'ds = CommonFxn.GetData(strSql)
            'dtUserColumnHdr = ds.Tables(0)

            'strOrderByString = ""
            'For intLoop = 0 To ds.Tables(1).Rows.Count - 1
            '    strOrderByString &= IIf(Trim(strOrderByString) = "", "", ",") _
            '        & ds.Tables(1).Rows(intLoop).Item("FieldName")
            'Next
            dtUserColumnHdr = RepFxn.dtUserColumnName
            'dtUserColumnHdr = FrontObject.GetUserColumn(Trim(strRepoID), strOrderByString, strURepID, strRptOpt, , False)
        End Sub
        Private Sub SetRepConfig()
            Dim intColumnNo, intCount, intFieldPrecision As Integer
            Dim strQry, strFieldType As String

            strQry = " Update sysRepConfig set RepID = 'old" & strRepoID & "', recDt=getdate() " & _
                " where RepID = '" & strRepoID & "' "
            CommonFxn.ExecuteQuery(strQry)

            intColumnNo = 0
            For intCount = 0 To dtReport.Columns.Count - 1
                If UCase(Mid(dtReport.Columns(intCount).ColumnName, 1, 3)) <> "_H_" Then
                    intColumnNo += 1 : intFieldPrecision = 0
                    If InStr(CommonFxn.dateDataTypes, "--" & LCase(dtReport.Columns(intCount).DataType.Name) & "--") > 0 Then
                        strFieldType = "D"
                    ElseIf InStr(CommonFxn.intDataTypes, "--" & LCase(dtReport.Columns(intCount).DataType.Name) & "--") > 0 Then
                        strFieldType = "N"
                    ElseIf InStr(CommonFxn.doubleDataTypes, "--" & LCase(dtReport.Columns(intCount).DataType.Name) & "--") > 0 Then
                        strFieldType = "N" : intFieldPrecision = 2
                    Else
                        strFieldType = "C"
                    End If
                    strQry = " insert into sysRepConfig (RepID, ColumnNo, ColumnName, FieldName, FieldType, FieldPrecision, FieldFormula ) " & _
                        " Values ( '" & strRepoID & "','" & Format(intColumnNo, "000") & "', " & _
                        " '" & Replace(Replace(dtReport.Columns(intCount).ColumnName, "'", "''"), "_", " ") & "', " & _
                        " '" & Replace(dtReport.Columns(intCount).ColumnName, "'", "''") & "', " & _
                        " '" & Replace(strFieldType, "'", "''") & "', " & _
                        " " & intFieldPrecision & ", 0 ) "
                    CommonFxn.ExecuteQuery(strQry)
                End If
            Next
        End Sub
        Private Function GetUserTeam() As String

            Dim strSql, strUserTeam As String
            strSql = "     " & Chr(253) & "        " & _
               " Select SubTeamID from UserTeams Where UserID = '" & CommonFxn.User.ID & "' Group by SubTeamID "
            '----------------------------------------------------------------------------
            dt1 = CommonFxn.GetData(strSql).Tables(0)

            '--- Build User Team String -------------------------------------------------
            strUserTeam = ""
            For intLoop = 0 To dt1.Rows.Count - 1
                strUserTeam &= "|" & dt1.Rows(intLoop).Item("SubTeamID") & "|"
            Next

            Return strUserTeam
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveDates(ByVal strTxtDt As String, ByVal strDBTable As String, ByVal sDBFieldName As String, ByVal strPRowId As String) As Int16
            CommonFxn = Session("CommonFxn")

            If String.IsNullOrEmpty(strTxtDt) Then : strTxtDt = "NULL" : Else : strTxtDt = "'" & strTxtDt & "'" : End If

            Dim strQry As String
            strQry = " Update " & strDBTable & " set " & _
                               sDBFieldName & " = " & strTxtDt & "," & _
                               " recDirty = 1, recEnable = 1, recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                               " Where pRowID = '" & strPRowId & "' "
            If CommonFxn.ExecuteQuery(strQry, strPRowId, "Updation", strDBTable) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return 0
            End If


            Return 1
        End Function
#End Region

#Region " Make File "
        Private Function MakeFile() As String
            If intReportMode = 10 Then      ' Make XML File
                Return MakeXMLFile()
            ElseIf intReportMode = 8 And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~12")) <> 1 Then           ' Make Excel File
                If blnFieldPickerApplicable Then Return MakeExcelFile()
            End If

            Dim strPath, strFile As String
            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            '' strFile = Replace(Replace(strReportName, "\", "_"), "/", "_") & "_" & Format(Now, "yyyyMMddhhmmss")
            strFile = Trim(strRepoID) & "_" & Trim(CommonFxn.User.ID) & "_" & Format(Now, "yyyyMMddhhmmss")
            If intReportMode = 6 Or intReportMode = 9 Or intReportMode = 8 Then
                strFile &= IIf(intReportMode = 9, ".doc", ".xls")
                ''  If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strFile &= "x"
            Else : strFile &= ".html"
            End If

            '  Open a File Stream
            fw = System.IO.File.CreateText(strPath & strFile)

            If intReportMode <> 6 Then
                PutValue(intReportMode, "<html><title>" & strReportName & "</title><HEAD>")
                WriteStyles()
                PutValue(intReportMode, "</head><body style='margin-left:0;margin-right:0;margin-top:0;margin-bottom:0'>")

                PutValue(intReportMode, "<table cellSpacing='0' cellPadding='1' border='0' width='100%'>")
                PutValue(intReportMode, "<tr class='GroupHead' height='22'>")
                PutValue(intReportMode, "<td colspan='2' valign='bottom' align='left' nowrap>&nbsp;" & strReportName & "&nbsp;</td>")
                PutValue(intReportMode, "</table>")
            End If

            FormatReport(intReportMode)
            If intReportMode <> 6 Then PutValue(intReportMode, "</body></html>")
            fw.Close()
            Return strFile
        End Function
        Private Sub WriteStyles()

            fw.WriteLine("<style>")

            fw.WriteLine("BODY {")
            fw.WriteLine("BACKGROUND-COLOR: white;")
            fw.WriteLine("FONT-FAMILY: Verdana, Helvetica, sans-serif;")
            fw.WriteLine("FONT-SIZE: 11px;")
            fw.WriteLine("FONT-WEIGHT: normal;")
            fw.WriteLine("LETTER-SPACING: normal;")
            fw.WriteLine("TEXT-TRANSFORM: none;")
            fw.WriteLine("WORD-SPACING) : normal;")
            fw.WriteLine("}")

            fw.WriteLine("TD {")
            fw.WriteLine("font-size: x-small; ")
            fw.WriteLine("font-family: Verdana, Arial; ")
            fw.WriteLine("text-decoration: none; ")
            fw.WriteLine("}")

            fw.WriteLine(" .GroupHead {")
            fw.WriteLine("background-color:#26966c;")
            fw.WriteLine("color:white;")
            fw.WriteLine("font-family: Verdana, Arial, Helvetica, sans-serif;")
            fw.WriteLine("font-size: 11px;")
            fw.WriteLine("font-weight: bold;")
            fw.WriteLine("}")

            fw.WriteLine(".questions {")
            fw.WriteLine("color:#333333;")
            fw.WriteLine("text-decoration:none;")
            fw.WriteLine("font-size:11px;")
            fw.WriteLine("}")

            fw.WriteLine(" .silver {")
            fw.WriteLine("background-color:#e2e2e2;")
            fw.WriteLine("}")

            fw.WriteLine(" .Bold {")
            fw.WriteLine("font-weight:bold;")
            fw.WriteLine("}")
            '    XXSmall
            fw.WriteLine(".XXSmall {")
            fw.WriteLine("font-size:xx-small;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderLeftWhite {")
            fw.WriteLine("border-left: white 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderLeft {")
            fw.WriteLine("border-left: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderRightWhite {")
            fw.WriteLine("border-right: white 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderRight {")
            fw.WriteLine("border-right: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderTop {")
            fw.WriteLine("border-Top: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine(".BorderBottom {")
            fw.WriteLine("border-Bottom: #e2e2e2 1px solid;")
            fw.WriteLine("}")

            fw.WriteLine("</style>")

        End Sub
        Private Function MakeXMLFile() As String
            Dim strFilePath, strFileName As String

            ' -- Generate File Path & Name -------------------------------------------
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strFileName = Replace(Replace(Replace(strReportName, "\", "_"), "/", "_"), " ", "_") _
                & "_" & Format(Now, "yyyyMMddhhmmss") & ".xml"
            ' ------------------------------------------------------------------------
            If strRepoID = "MIS081" Then
                dsTemp1.WriteXml(strFilePath & strFileName, XmlWriteMode.WriteSchema)
            Else
                dtReport.WriteXml(strFilePath & strFileName, XmlWriteMode.WriteSchema)
            End If


            Return strFileName
        End Function
#End Region

#Region " Make Excel File "
        Private Function MakeExcelFileV1() As String
            Dim strExcelFilePath, strExcelFileName As String

            ' -- Generate File Path & Name -------------------------------------------
            strExcelFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strExcelFileName = Replace(Replace(Replace(strReportName, "\", "_"), "/", "_"), " ", "_") _
                & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            ''If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strExcelFileName &= "x"
            ' ------------------------------------------------------------------------
            Dim sFile As New SaveFile(CommonFxn)
            Dim LogingToken As IntPtr = sFile.JustLogMein(CommonFxn.DBValues("ServerUserName"), CommonFxn.DBValues("ServerPassword"), CommonFxn.DBValues("ServerDomain"))
            ' -- Create a blank Excel File -------------------------------------------
            Dim ExcelObj As New Excel.Application
            Dim xVal As String

            Dim wb, ws As Object
            wb = ExcelObj.Workbooks.Open(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\template.xls")
            '' wb = ExcelObj.Workbooks.Add
            ws = wb.Worksheets(1)
            '
            'sFile.SaveFile(wb, strExcelFileName)
            xVal = sFile.SaveExcelFile(wb, CommonFxn.DBValues("ServerUserName"), CommonFxn.DBValues("ServerPassword"), CommonFxn.DBValues("ServerDomain"), strExcelFileName)
            'If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~11")) < 1 Then
            '    wb.SaveAs(strExcelFilePath & strExcelFileName)   ' Excel.XlFileFormat.xlExcel8()
            'Else
            '    wb.SaveAs(strExcelFilePath & strExcelFileName, 56)   ' Excel.XlFileFormat.xlExcel8()
            'End If
            ' ------------------------------------------------------------------------
            Response.Write(xVal)

            '' -- Generate Excel File -------------------------------------------------
            Dim wbook As Excel.Workbook
            wbook = ExcelObj.Workbooks.Open(strExcelFilePath & strExcelFileName)
            If blnFieldPickerApplicable Then
                MakeExcelWorkFileWithFieldPicker(wbook)
            Else
                MakeExcelWorkFileNoFieldPicker(wbook)
            End If

            '' ------------------------------------------------------------------------
            Try
                ' -- Set Page ------------------------------------------------------------
                With wbook.Application.ActiveSheet.PageSetup
                    .PrintTitleRows = "$1:$1"
                    .PrintTitleColumns = ""
                End With

                wbook.Application.ActiveSheet.PageSetup.PrintArea = ""
                With wbook.Application.ActiveSheet.PageSetup
                    .LeftHeader = "&""Arial""&12" & strReportName
                    .CenterHeader = ""
                    .RightHeader = ""
                    .LeftFooter = "Prepared by: " & Trim(CommonFxn.User.Name)
                    .CenterFooter = "Page: &P of &N"
                    .RightFooter = "Date: &D"
                    .LeftMargin = wbook.Application.InchesToPoints(0.25)
                    .RightMargin = wbook.Application.InchesToPoints(0.25)
                    .TopMargin = wbook.Application.InchesToPoints(0.75)
                    .BottomMargin = wbook.Application.InchesToPoints(0.75)
                    .HeaderMargin = wbook.Application.InchesToPoints(0.5)
                    .FooterMargin = wbook.Application.InchesToPoints(0.5)
                    .PrintHeadings = False
                    .PrintGridlines = True
                    '.PrintComments = wbook.xlPrintNoComments
                    '.PrintQuality = 96
                    '.CenterHorizontally = False
                    '.CenterVertically = False
                    .Orientation = 2        ' xlLandscape
                    '.Draft = False

                    '   Error - 2, 4, 6
                    '.PaperSize = 3      ' wbook.Application.xlPaperTabloid
                    '.PaperSize = 5      ' wbook.Application.xlPaperLegal
                    '.PaperSize = 7      ' wbook.Application.xlPaperExecutive
                    '.PaperSize = 9      ' wbook.Application.xlPaperA4
                    '.PaperSize = 8      ' wbook.Application.xlPaperA3

                    '.FirstPageNumber = xlAutomatic
                    '.Order = xlDownThenOver
                    '.BlackAndWhite = False
                    '.Zoom = 100
                    '.PrintErrors = xlPrintErrorsDisplayed
                End With
                ' ------------------------------------------------------------------------
            Catch ex As Exception
                Response.Write(ex.Message)
            End Try
            wbook.Save()
            wbook.Close()
            sFile.JustLogMeOut(LogingToken)
            Return strExcelFileName
            'Return strExcelFileName
        End Function
        Private Function MakeExcelFile() As String
            Dim strExcelFilePath, strExcelFileName As String

            ' -- Generate File Path & Name -------------------------------------------
            strExcelFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strExcelFileName = Trim(strRepoID) & "_" & Trim(CommonFxn.User.ID) & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            'strExcelFileName = Replace(Replace(Replace(strReportName, "\", "_"), "/", "_"), " ", "_") _
            '    & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            ''If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strExcelFileName &= "x"
            ' ------------------------------------------------------------------------

            ' -- Generate Excel File using XML ---------------------------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~12")) = 2 Then
                If blnFieldPickerApplicable Then
                    Dim dt2XL As DtToHTML_Excel
                    dt2XL = New DtToHTML_Excel(CommonFxn, strRepoID, strUReportName, strFullSetText, strReportFooter, dtReport.Select("", strOrderByString), MakeDT(), dtUserColumnHdr)
                    dt2XL.MakeOpenXMLExcelFileWithFieldPicker(strExcelFilePath, strExcelFileName)
                    '' MakeXMLExcelFileWithFieldPicker(strExcelFilePath, strExcelFileName)
                Else
                    MakeXMLExcelFileNoFieldPicker(strExcelFilePath, strExcelFileName)
                End If
                Return strExcelFileName
            End If
            ' ------------------------------------------------------------------------

            ' -- Generate Excel File using Excel Object ------------------------------
            Dim sFile As New SaveFile(CommonFxn)
            Dim LogingToken As IntPtr = sFile.JustLogMein(CommonFxn.DBValues("ServerUserName"), CommonFxn.DBValues("ServerPassword"), CommonFxn.DBValues("ServerDomain"))

            ' -- Create a blank Excel File -------------------------------------------
            Dim ExcelObj As New Excel.Application
            Dim xVal As String
            Dim wb, ws As Object
            wb = ExcelObj.Workbooks.Open(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\template.xls")
            '' wb = ExcelObj.Workbooks.Add
            ws = wb.Worksheets(1)
            '
            'sFile.SaveFile(wb, strExcelFileName)
            xVal = sFile.SaveExcelFile(wb, CommonFxn.DBValues("ServerUserName"), CommonFxn.DBValues("ServerPassword"), CommonFxn.DBValues("ServerDomain"), strExcelFileName)
            'If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~11")) < 1 Then
            '    wb.SaveAs(strExcelFilePath & strExcelFileName)   ' Excel.XlFileFormat.xlExcel8()
            'Else
            '    wb.SaveAs(strExcelFilePath & strExcelFileName, 56)   ' Excel.XlFileFormat.xlExcel8()
            'End If
            '' ------------------------------------------------------------------------
            Response.Write(xVal)

            ' '' -- Generate Excel File -------------------------------------------------
            Dim wbook As Excel.Workbook
            wbook = ExcelObj.Workbooks.Open(strExcelFilePath & strExcelFileName)
            If blnFieldPickerApplicable Then
                MakeExcelWorkFileWithFieldPicker(wbook)
            Else
                MakeExcelWorkFileNoFieldPicker(wbook)
            End If
            wbook.CheckCompatibility = False
            wbook.Save()
            wbook.Close()
            sFile.JustLogMeOut(LogingToken)
            ' ------------------------------------------------------------------------

            'Try
            '    ' -- Set Page ------------------------------------------------------------
            '    With wbook.Application.ActiveSheet.PageSetup
            '        .PrintTitleRows = "$1:$1"
            '        .PrintTitleColumns = ""
            '    End With

            '    wbook.Application.ActiveSheet.PageSetup.PrintArea = ""
            '    With wbook.Application.ActiveSheet.PageSetup
            '        .LeftHeader = "&""Arial""&12" & strReportName
            '        .CenterHeader = ""
            '        .RightHeader = ""
            '        .LeftFooter = "Prepared by: " & Trim(CommonFxn.User.Name)
            '        .CenterFooter = "Page: &P of &N"
            '        .RightFooter = "Date: &D"
            '        .LeftMargin = wbook.Application.InchesToPoints(0.25)
            '        .RightMargin = wbook.Application.InchesToPoints(0.25)
            '        .TopMargin = wbook.Application.InchesToPoints(0.75)
            '        .BottomMargin = wbook.Application.InchesToPoints(0.75)
            '        .HeaderMargin = wbook.Application.InchesToPoints(0.5)
            '        .FooterMargin = wbook.Application.InchesToPoints(0.5)
            '        .PrintHeadings = False
            '        .PrintGridlines = True
            '        '.PrintComments = wbook.xlPrintNoComments
            '        '.PrintQuality = 96
            '        '.CenterHorizontally = False
            '        '.CenterVertically = False
            '        .Orientation = 2        ' xlLandscape
            '        '.Draft = False

            '        '   Error - 2, 4, 6
            '        '.PaperSize = 3      ' wbook.Application.xlPaperTabloid
            '        '.PaperSize = 5      ' wbook.Application.xlPaperLegal
            '        '.PaperSize = 7      ' wbook.Application.xlPaperExecutive
            '        '.PaperSize = 9      ' wbook.Application.xlPaperA4
            '        '.PaperSize = 8      ' wbook.Application.xlPaperA3

            '        '.FirstPageNumber = xlAutomatic
            '        '.Order = xlDownThenOver
            '        '.BlackAndWhite = False
            '        '.Zoom = 100
            '        '.PrintErrors = xlPrintErrorsDisplayed
            '    End With
            '    ' ------------------------------------------------------------------------
            'Catch ex As Exception
            '    Response.Write(ex.Message)
            'End Try

            Return strExcelFileName
            'Return strExcelFileName
        End Function

        Private Sub MakeXMLExcelFileWithFieldPicker(ByVal strExcelFilePath As String, ByVal strExcelFileName As String)
            Dim sFileContent, strFileContentTemp As New StringBuilder
            Dim iRowLoop, iColLoop, intSno, iCanSetVisibility As Integer
            Dim strLastRowString, strRowString, strLastColumnValue() As String
            Dim vColindex As Integer = 1
            Dim dr(), dRow As DataRow
            Dim dblGTotal(), dblDTotal() As Double
            ReDim dblGTotal(dtUserColumnHdr.Rows.Count - 1)

            Dim strBGColor As String

            Dim blnIsAlreadyAdded, blnNoWrap As Boolean
            Dim dtSkip As DataTable
            strRowString = ""
            strLastRowString = ""
            dtSkip = MakeDT()
            iCanSetVisibility = -1
            If strRepoID <> "MIS081" Then
                dr = dtReport.Select("", strOrderByString)
            Else
                dr = dsTemp1.Tables(0).Select("", strOrderByString)
            End If

            ' -- Populate Column Headings --------------------------------------------
            Dim CommonXML As New XMLCommon
            sFileContent = CommonXML.StartWorkbook(sFileContent, "", CommonFxn.User.Name)
            sFileContent = CommonXML.BuildFormatDictionary(sFileContent, 1, 0)
            sFileContent = CommonXML.StartWorksheet(sFileContent, "", "")
            sFileContent = CommonXML.SetColumnsWidth(sFileContent, True, "25.2576", "1")


            sFileContent = CommonXML.StartRows(sFileContent, 78.75)
            If Val(arrParamString(61)) Or intSkipSelSetting = 1 Then
                sFileContent = CommonXML.AddCell(sFileContent, vColindex, "Sr. No.", "", "", "H1", 0)
                vColindex += 1
            End If
            For iColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                sFileContent = CommonXML.AddCell(sFileContent, vColindex, dtUserColumnHdr.Rows(iColLoop).Item("ColumnName").ToString().Trim(), "", "", "H1", 0)
                vColindex += 1
            Next
            sFileContent = CommonXML.EndRow(sFileContent)

            ' ------------------------------------------------------------------------
            strFileContentTemp = sFileContent

            While iRowLoop < dr.Length
                dRow = dr(iRowLoop)
                vColindex = 1
                ReDim dblDTotal(dtUserColumnHdr.Rows.Count - 1), strLastColumnValue(dtUserColumnHdr.Rows.Count - 1)

                ' Supress Repeated Values
                strRowString = "" : strLastRowString = ""
                Do While iRowLoop < dr.Length
                    ' Build Row String
                    strRowString = ""
                    For iColLoop = 0 To dtUserColumnHdr.Rows.Count - 1

                        If dtUserColumnHdr.Rows(iColLoop).Item("TotalFormula") > 0 Then       ' 1 - Count; 2 - Sum
                            blnIsAlreadyAdded = IsAlreadyAdded(dtSkip, dtUserColumnHdr.Rows(iColLoop).Item("ColumnNo"), dr(iRowLoop).Item(dtUserColumnHdr.Rows(iColLoop).Item("FormulaField")))
                            If Not blnIsAlreadyAdded Then
                                If dtUserColumnHdr.Rows(iColLoop).Item("TotalFormula") = 1 Then         ' Count
                                    dblGTotal(iColLoop) += 1
                                ElseIf dtUserColumnHdr.Rows(iColLoop).Item("TotalFormula") = 2 Then         ' Sum
                                    dblGTotal(iColLoop) += dr(iRowLoop).Item(dtUserColumnHdr.Rows(iColLoop).Item("FieldName"))
                                End If
                            End If
                        End If

                        If dtUserColumnHdr.Rows(iColLoop).Item("FieldFormula") < 1 Then
                            strRowString &= "|" & GetCellValueString(dr(iRowLoop), dtUserColumnHdr.Rows(iColLoop)) & "|"
                        End If
                    Next
                    If Trim(strLastRowString) <> "" And strRowString <> strLastRowString Then Exit Do
                    For iColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                        If dtUserColumnHdr.Rows(iColLoop).Item("FieldFormula") = 1 Then
                            dblDTotal(iColLoop) += dr(iRowLoop).Item(dtUserColumnHdr.Rows(iColLoop).Item("FieldName"))
                        ElseIf dtUserColumnHdr.Rows(iColLoop).Item("FieldFormula") = 2 Then
                            If Trim(dr(iRowLoop).Item(dtUserColumnHdr.Rows(iColLoop).Item("FieldName"))) <> Trim(strLastColumnValue(iColLoop)) Then
                                dblDTotal(iColLoop) += 1
                            End If
                            strLastColumnValue(iColLoop) = Trim(dr(iRowLoop).Item(dtUserColumnHdr.Rows(iColLoop).Item("FieldName")))
                        End If
                    Next
                    iRowLoop += 1
                    strLastRowString = strRowString
                Loop

                ' Print Row 
                strFileContentTemp = CommonXML.StartRows(strFileContentTemp, 78.75)

                If Val(arrParamString(61)) = 1 Or intSkipSelSetting = 1 Then
                    intSno = intSno + 1
                    strValue = intSno

                    strFileContentTemp = CommonXML.AddCell(strFileContentTemp, vColindex, strValue, "", "", "W1", 0)
                    vColindex += 1
                End If

                For iColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                    If UCase(Trim(dtUserColumnHdr.Rows(iColLoop).Item("FieldName"))).StartsWith("_IMG_") Then
                        If iCanSetVisibility < 0 Then iCanSetVisibility = IIf(CommonFxn.GetOption("301015011"), 1, 0)

                        strBGColor = Trim(dtUserColumnHdr.Rows(iColLoop).Item("FieldName"))

                        strValue = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~" & (51 + Val(dRow.Item(strBGColor))).ToString("00")))
                        strFileContentTemp = CommonXML.AddCell(strFileContentTemp, vColindex, IIf(iColLoop > 0, vbTab, "") & Replace(Replace(Replace(strValue, Chr(10), ""), Chr(13), " "), vbTab, " "), dtUserColumnHdr.Rows(iColLoop).Item("FieldType").ToString().Trim(), "", "W1", 0)

                    ElseIf Not UCase(Trim(dtUserColumnHdr.Rows(iColLoop).Item("FieldName"))).StartsWith("_H_") Then
                        If dtUserColumnHdr.Rows(iColLoop).Item("FieldFormula") > 0 Then
                            strValue = Format(dblDTotal(iColLoop), "##,##0.##")
                            strFileContentTemp = CommonXML.AddCell(strFileContentTemp, vColindex, Format(dblDTotal(iColLoop), "##,##0.##"), dtUserColumnHdr.Rows(iColLoop).Item("FieldType").ToString().Trim(), "", "W1", 0)
                        Else
                            strFileContentTemp = CommonXML.AddCell(strFileContentTemp, vColindex, dRow.Item(dtUserColumnHdr.Rows(iColLoop).Item("FieldName")).ToString(), dtUserColumnHdr.Rows(iColLoop).Item("FieldType").ToString().Trim(), "", "W1", 0)
                        End If

                        vColindex += 1
                    End If
                Next

                strFileContentTemp = CommonXML.EndRow(strFileContentTemp)
                vColindex = 1
            End While

            sFileContent = strFileContentTemp
            ' -- Populate Data -------------------------------------------------------

            'vColindex = 1

            'If strRepoID = "MIS081" Then
            '    For iRowLoop = 0 To dsTemp1.Tables(0).Rows.Count - 1
            '        sFileContent = CommonXML.StartRows(sFileContent, 78.75)
            '        sFileContent = CommonXML.AddCell(sFileContent, vColindex, iRowLoop + 1, "", "", "W1", 0)
            '        vColindex += 1

            '        For iColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
            '            sFileContent = CommonXML.AddCell(sFileContent, vColindex, dsTemp1.Tables(0).Rows(iRowLoop)(dtUserColumnHdr.Rows(iColLoop).Item("FieldName").ToString()), dtUserColumnHdr.Rows(iColLoop).Item("FieldType").ToString(), "", "W1", 0)
            '            vColindex += 1
            '        Next
            '        sFileContent = CommonXML.EndRow(sFileContent)
            '    Next

            '    ' -- Populate Footer --------------------------------------------

            '    Dim iColumnloopCount As Integer = 1
            '    sFileContent = CommonXML.StartRows(sFileContent, 78.75)
            '    sFileContent = CommonXML.AddCell(sFileContent, iColumnloopCount, "Criteria: " & Trim(strFullSetText), "", "", "W1", dtUserColumnHdr.Rows.Count)
            '    sFileContent = CommonXML.EndRow(sFileContent)

            '    sFileContent = CommonXML.StartRows(sFileContent, 0)
            '    sFileContent = CommonXML.AddCell(sFileContent, iColumnloopCount, "Prepared by " & Trim(CommonFxn.User.Name), "", "", "W1", dtUserColumnHdr.Rows.Count)
            '    sFileContent = CommonXML.EndRow(sFileContent)
            '    ' ------------------------------------------------------------------------------------
            'Else
            '    For iRowLoop = 0 To dtReport.Rows.Count - 1
            '        vColindex = 1
            '        sRowContent = ""
            '        For iColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
            '            sRowContent &= dtReport.Rows(iRowLoop)(dtUserColumnHdr.Rows(iColLoop).Item("FieldName")).ToString() & "|"

            '            If dtUserColumnHdr.Rows(iColLoop).Item("TotalFormula") > 0 Then       ' 1 - Count; 2 - Sum

            '                blnIsAlreadyAdded = IsAlreadyAdded(dtSkip, dtUserColumnHdr.Rows(iColLoop).Item("ColumnNo"), dr(iRowLoop).Item(dtUserColumnHdr.Rows(iColLoop).Item("FormulaField")))
            '                If Not blnIsAlreadyAdded Then
            '                    If dtUserColumnHdr.Rows(iColLoop).Item("TotalFormula") = 1 Then         ' Count
            '                        dblGTotal(iColLoop) += 1
            '                    ElseIf dtUserColumnHdr.Rows(iColLoop).Item("TotalFormula") = 2 Then         ' Sum
            '                        dblGTotal(iColLoop) += dr(iRowLoop).Item(dtUserColumnHdr.Rows(iColLoop).Item("FieldName"))
            '                    End If
            '                End If
            '            End If
            '        Next

            '        If sRowContentOld <> sRowContent Then
            '            sFileContent = CommonXML.StartRows(sFileContent, 78.75)
            '            sFileContent = CommonXML.AddCell(sFileContent, vColindex, iRowLoop + 1, "", "", "W1", 0)
            '            vColindex += 1
            '            For iColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
            '                sFileContent = CommonXML.AddCell(sFileContent, vColindex, dtReport.Rows(iRowLoop)(dtUserColumnHdr.Rows(iColLoop).Item("FieldName")).ToString(), dtUserColumnHdr.Rows(iColLoop).Item("FieldType").ToString().Trim(), "", "W1", 0)
            '                vColindex += 1
            '            Next
            '            sRowContentOld = sRowContent
            '            sFileContent = CommonXML.EndRow(sFileContent)
            '        End If
            '    Next


            ' -- Populate Footer --------------------------------------------

            Dim iColumnloopCount As Integer = 1
            sFileContent = CommonXML.StartRows(sFileContent, 0)
            sFileContent = CommonXML.AddCell(sFileContent, iColumnloopCount, "Criteria: " & Trim(strFullSetText), "", "", "W1", dtUserColumnHdr.Rows.Count)
            sFileContent = CommonXML.EndRow(sFileContent)


            sFileContent = CommonXML.StartRows(sFileContent, 0)
            sFileContent = CommonXML.AddCell(sFileContent, iColumnloopCount, "Prepared by " & Trim(CommonFxn.User.Name), "", "", "W1", dtUserColumnHdr.Rows.Count)
            sFileContent = CommonXML.EndRow(sFileContent)
            ' ------------------------------------------------------------------------------------

            sFileContent = CommonXML.EndWorkSheet(sFileContent, True, 1, 1)
            sFileContent = CommonXML.EndWorkbook(sFileContent)

            CommonXML.CreateXMLFile(strExcelFileName, strExcelFilePath, sFileContent.ToString())

        End Sub

        Private Sub MakeXMLExcelFileNoFieldPicker(ByVal strExcelFilePath As String, ByVal strExcelFileName As String)
            Dim strValue As String
            Dim intColLoop, intRowLoop, intRowLoopCount, intColLoopCount As Integer
            Dim sFileContent As New StringBuilder
            Dim sRowContent, sRowContentOld As String
            Dim vColindex As Integer = 1
            sRowContent = ""
            sRowContentOld = ""

            Dim CommonXML As New XMLCommon

            sFileContent = CommonXML.StartWorkbook(sFileContent, "", CommonFxn.User.Name)
            sFileContent = CommonXML.BuildFormatDictionary(sFileContent, 1, 0)
            sFileContent = CommonXML.StartWorksheet(sFileContent, "", "")
            sFileContent = CommonXML.SetColumnsWidth(sFileContent, True, "25.2576", "1")

            sFileContent = CommonXML.StartRows(sFileContent, 78.75)

            ' -- Populate Column Headings --------------------------------------------
            intColLoopCount = 0
            For intColLoop = 0 To dtReport.Columns.Count - 1
                If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                    'wbook.Application.Cells(1, intColLoopCount + 1) = Replace(dtReport.Columns(intColLoop).Caption, "_", " ")
                    sFileContent = CommonXML.AddCell(sFileContent, vColindex, Replace(dtReport.Columns(intColLoop).Caption, "_", " "), "", "", "W1", 0)
                    vColindex += 1
                End If
            Next

            sFileContent = CommonXML.EndRow(sFileContent)
            ' ------------------------------------------------------------------------

            ' -- Populate Data -------------------------------------------------------

            vColindex = 1

            For intRowLoop = 0 To dtReport.Rows.Count - 1
                vColindex = 1
                sFileContent = CommonXML.StartRows(sFileContent, 78.75)
                'sFileContent = CommonXML.AddCell(sFileContent, vColindex, intRowLoop + 1, "", "", "W1", 0)
                vColindex += 1

                For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                    sRowContent &= dtReport.Rows(intRowLoop)(dtUserColumnHdr.Rows(intColLoop).Item("FieldName")).ToString() & "|"
                Next


                If sRowContentOld <> sRowContent Then
                    For intColLoop = 0 To dtReport.Columns.Count - 1

                        If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                            If IsDBNull(dtReport.Rows(intRowLoop).Item(intColLoop)) Then
                                strValue = ""
                            ElseIf UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) = "SNO" Then
                                strValue = Format(intRowLoopCount - 1, "0")
                            ElseIf InStr(CommonFxn.dateDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                                strValue = CommonFxn.DateCheck.DateToString(dtReport.Rows(intRowLoop).Item(intColLoop))
                            ElseIf InStr(CommonFxn.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                                strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0")
                            ElseIf InStr(CommonFxn.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                                strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0.00")
                            Else
                                strValue = dtReport.Rows(intRowLoop).Item(intColLoop)
                            End If

                            sFileContent = CommonXML.AddCell(sFileContent, vColindex, Replace(Replace(strValue, Chr(10), ""), Chr(13), " "), "", "", "W1", 0)
                            vColindex += 1
                        End If
                    Next
                    sRowContentOld = sRowContent
                    sFileContent = CommonXML.EndRow(sFileContent)
                End If
            Next
            ' -- Populate Footer --------------------------------------------

            Dim iColumnloopCount As Integer = 1
            sFileContent = CommonXML.StartRows(sFileContent, 78.75)
            sFileContent = CommonXML.AddCell(sFileContent, iColumnloopCount, "Criteria: " & Trim(strFullSetText), "", "", "W1", dtUserColumnHdr.Rows.Count)
            sFileContent = CommonXML.EndRow(sFileContent)

            sFileContent = CommonXML.StartRows(sFileContent, 0)
            sFileContent = CommonXML.AddCell(sFileContent, iColumnloopCount, "Prepared by " & Trim(CommonFxn.User.Name), "", "", "W1", dtUserColumnHdr.Rows.Count)
            sFileContent = CommonXML.EndRow(sFileContent)
            ' ------------------------------------------------------------------------------------
            sFileContent = CommonXML.EndWorkSheet(sFileContent, True, 1, 1)
            sFileContent = CommonXML.EndWorkbook(sFileContent)

            CommonXML.CreateXMLFile(strExcelFileName, strExcelFilePath, sFileContent.ToString())

            ' ------------------------------------------------------------------------


            'wbook.Application.Range("A1:" & FrontObject.GetCharSequence(intColLoopCount) & "1").Select()
            'With wbook.Application.Selection
            '    .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
            '    .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
            '    .WrapText = True
            'End With
            'With wbook.Application.Selection.Font
            '    .Name = "Arial" : .FontStyle = "Bold" : .Size = 9
            '    .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
            'End With
            ' ------------------------------------------------------------------------

            '' -- Populate Data -------------------------------------------------------
            'intRowLoopCount = 2
            'For intRowLoop = 0 To dtReport.Rows.Count - 1
            '    intColLoopCount = 0 : strValue = ""
            '    For intColLoop = 0 To dtReport.Columns.Count - 1
            '        If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
            '            If IsDBNull(dtReport.Rows(intRowLoop).Item(intColLoop)) Then
            '                strValue = ""
            '            ElseIf UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) = "SNO" Then
            '                strValue = Format(intRowLoopCount - 1, "0")
            '            ElseIf InStr(Common.dateDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
            '                strValue = Common.DateCheck.Date2String(dtReport.Rows(intRowLoop).Item(intColLoop))
            '            ElseIf InStr(Common.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
            '                strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0")
            '            ElseIf InStr(Common.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
            '                strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0.00")
            '            Else
            '                strValue = dtReport.Rows(intRowLoop).Item(intColLoop)
            '            End If

            '            wbook.Application.Cells(intRowLoopCount, intColLoopCount + 1) = Replace(Replace(strValue, Chr(10), ""), Chr(13), " ")
            '            intColLoopCount += 1
            '        End If
            '    Next

            '    intRowLoopCount += 1
            'Next

            'wbook.Application.Range("A2:" & FrontObject.GetCharSequence(intColLoopCount) & intRowLoopCount).Select()
            'With wbook.Application.Selection.Font
            '    .Name = "Arial" : .Size = 9
            '    .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
            'End With

            'With wbook.Application.Selection
            '    .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
            '    .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
            '    .WrapText = True
            'End With
            'wbook.Application.Range("A1:A1").Select()
            ' ------------------------------------------------------------------------

        End Sub

        Private Sub MakeExcelWorkFileWithFieldPicker(ByRef wbook As Excel.Workbook)
            Dim strValue, strBGColor As String
            Dim ws1 As Excel.Worksheet


            Dim intColLoop, intRowLoop, intRowLoopCount, intColLoopCount As Integer
            Dim str As String

            Dim blnIsAlreadyAdded As Boolean
            Dim dtSkip As DataTable
            Dim dblGTotal() As Double
            ReDim dblGTotal(dtUserColumnHdr.Rows.Count - 1)
            dtSkip = MakeDT()
            Dim dr() As DataRow

            ' -- Populate Column Headings --------------------------------------------
            intColLoopCount = 0
            For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                wbook.Application.Cells(1, intColLoopCount + 1) = Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                intColLoopCount += 1
            Next

            wbook.Application.Range("A1:" & FrontObject.GetCharSequence(intColLoopCount) & "1").Select()
            With wbook.Application.Selection
                .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
                .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
                .WrapText = True
            End With
            With wbook.Application.Selection.Font
                .Name = "Arial" : .FontStyle = "Bold" : .Size = 9
                .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
            End With
            ' ------------------------------------------------------------------------

            ' -- Populate Data -------------------------------------------------------
            intRowLoopCount = 2
            dr = dtReport.Select("", strOrderByString)


            For intRowLoop = 0 To dr.Length - 1
                intColLoopCount = 0 : strValue = ""
                For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                    If dtUserColumnHdr.Rows(intColLoop).Item("FieldType") = "I" Then
                        strValue = GetCellValueString(dr(intRowLoop), dtUserColumnHdr.Rows(intColLoop))
                        If strValue <> "" Then
                            ws1 = wbook.Worksheets(1)
                            ws1.Activate()
                            ws1.Cells(intRowLoopCount, intColLoopCount + 1).select()

                            Try
                                str = FrontObject.GetCharSequence(intColLoopCount + 1) & intRowLoopCount
                                With ws1
                                    .Shapes.AddPicture(strValue, Office.MsoTriState.msoCTrue, Office.MsoTriState.msoCTrue, .Range(str).Left, .Range(str).Top, .Range(str).Width, 50)
                                End With
                                'ws1.Pictures.Insert(strValue).Select()
                                'ws1.Cells.CopyPicture(Excel.XlPictureAppearance.xlPrinter, Excel.XlCopyPictureFormat.xlPicture)
                                'ws1.Pictures.SetPosition(1, 10, 5, 25 + i)
                                'ws1.Application.Selection.ShapeRange.ScaleWidth(0.35, 0, 0)
                                'ws1.Application.Selection.ShapeRange.ScaleHeight(0.35, 0, 0)

                            Catch ex As Exception
                                strValue = "Error: " & ex.Message
                                wbook.Application.Cells(intRowLoopCount, intColLoopCount + 1) = Replace(Replace(strValue, Chr(10), ""), Chr(13), " ")
                            End Try
                        Else
                            wbook.Application.Cells(intRowLoopCount, intColLoopCount + 1) = ""
                        End If
                    Else
                        strValue = GetCellValueString(dr(intRowLoop), dtUserColumnHdr.Rows(intColLoop))
                        wbook.Application.Cells(intRowLoopCount, intColLoopCount + 1) = Replace(Replace(strValue, Chr(10), ""), Chr(13), " ")

                        strBGColor = GetColorCode(dr(intRowLoop), dtUserColumnHdr.Rows(intColLoop), False)
                        If Trim(strBGColor) <> "" Then
                            wbook.Application.Range(FrontObject.GetCharSequence(intColLoopCount + 1) & intRowLoopCount & ":" & FrontObject.GetCharSequence(intColLoopCount + 1) & intRowLoopCount).Select()
                            With wbook.Application.Selection.Interior
                                .Color = Val(strBGColor)
                                ' .Pattern = xlSolid
                            End With
                        End If
                    End If
                    'Ashish(To calculate Sub Total)
                    If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") > 0 Then       ' 1 - Count; 2 - Sum
                        blnIsAlreadyAdded = IsAlreadyAdded(dtSkip, dtUserColumnHdr.Rows(intColLoop).Item("ColumnNo"), dr(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FormulaField")))
                        If Not blnIsAlreadyAdded Then
                            If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 1 Then         ' Count
                                dblGTotal(intColLoop) += 1
                            ElseIf dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 2 Then         ' Sum
                                dblGTotal(intColLoop) += dr(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))
                            End If
                        End If
                    End If

                    'End Ashish
                    intColLoopCount += 1
                Next

                intRowLoopCount += 1
            Next

            '   intRowLoopCount += 1

            wbook.Application.Range("A2:" & FrontObject.GetCharSequence(intColLoopCount) & intRowLoopCount).Select()
            With wbook.Application.Selection.Font
                .Name = "Arial" : .Size = 9
                .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
            End With

            'With wbook.Application.Selection
            '    .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
            '    .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
            '    .WrapText = True
            'End With
            For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                wbook.Application.Range(FrontObject.GetCharSequence(intColLoop + 1) & "2:" & FrontObject.GetCharSequence(intColLoop + 1) & intRowLoopCount).Select()
                With wbook.Application.Selection
                    .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
                    .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
                    .WrapText = dtUserColumnHdr.Rows(intColLoop).Item("FieldWrap") = 1
                    If dtUserColumnHdr.Rows(intColLoop).Item("FieldWidth") > 0 Then .ColumnWidth = dtUserColumnHdr.Rows(intColLoop).Item("FieldWidth")
                End With
            Next

            ' -------------- Print Grand Total ----------------------------------
            strValue = "" : blnIsAlreadyAdded = False
            If dtUserColumnHdr.Select("TotalFormula > 0").Length > 0 Then
                For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                    If UCase(Mid(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"), 1, 3)) <> "_H_" Then
                        If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 2 Then
                            strValue = Format(dblGTotal(intColLoop), "##,##0.##")
                        ElseIf dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 1 Then
                            strValue = Format(dblGTotal(intColLoop), "##,##0")
                        Else
                            strValue = ""
                        End If
                        If Not blnIsAlreadyAdded And Trim(strValue) = "" Then strValue = "Total" : blnIsAlreadyAdded = True

                        wbook.Application.Cells(intRowLoopCount, intColLoop + 1) = Replace(Replace(strValue, Chr(10), ""), Chr(13), " ")
                    End If
                Next
                wbook.Application.Range("A" & intRowLoopCount & ":" & FrontObject.GetCharSequence(intColLoopCount) & intRowLoopCount).Select()
                With wbook.Application.Selection.Font
                    .Name = "Arial" : .Size = 9 : .FontStyle = "Bold"
                    .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
                End With
                intRowLoopCount += 1
            End If
            ' -------------------------------------------------------------------

            '' ------------------------------------------------------------------------
            If Trim(strFullSetText) <> "" Then
                wbook.Application.Cells(intRowLoopCount, 1) = "Criteria: " & Trim(strFullSetText)
                wbook.Application.Range("A" & intRowLoopCount & ":" & FrontObject.GetCharSequence(dtUserColumnHdr.Rows.Count) & intRowLoopCount & "").Select()
                With wbook.Application.Selection
                    .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
                    .AddIndent = False : .ShrinkToFit = False : .MergeCells = True
                    .WrapText = 1
                End With
                With wbook.Application.Selection.Font
                    .Name = "Arial" : .Size = 8
                    .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
                End With
                intRowLoopCount += 1
            End If
            If Trim(strReportFooter) <> "" Then
                wbook.Application.Cells(intRowLoopCount, 1) = strReportFooter
                wbook.Application.Range("A" & intRowLoopCount & ":" & FrontObject.GetCharSequence(dtUserColumnHdr.Rows.Count) & intRowLoopCount & "").Select()
                With wbook.Application.Selection
                    .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
                    .AddIndent = False : .ShrinkToFit = False : .MergeCells = True
                    .WrapText = 1
                End With
                With wbook.Application.Selection.Font
                    .Name = "Arial" : .Size = 8
                    .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
                End With
                intRowLoopCount += 1
            End If
            ' ------------------------------------------------------------------------

            wbook.Application.Range("A1:A1").Select()
            ' ------------------------------------------------------------------------

        End Sub

        Private Sub MakeExcelWorkFileNoFieldPicker(ByRef wbook As Excel.Workbook)
            Dim strValue As String
            Dim intColLoop, intRowLoop, intRowLoopCount, intColLoopCount As Integer

            ' -- Populate Column Headings --------------------------------------------
            intColLoopCount = 0
            For intColLoop = 0 To dtReport.Columns.Count - 1
                If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                    wbook.Application.Cells(1, intColLoopCount + 1) = Replace(dtReport.Columns(intColLoop).Caption, "_", " ")
                    intColLoopCount += 1
                End If
            Next

            wbook.Application.Range("A1:" & FrontObject.GetCharSequence(intColLoopCount) & "1").Select()
            With wbook.Application.Selection
                .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
                .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
                .WrapText = True
            End With
            With wbook.Application.Selection.Font
                .Name = "Arial" : .FontStyle = "Bold" : .Size = 9
                .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
            End With
            ' ------------------------------------------------------------------------

            ' -- Populate Data -------------------------------------------------------
            intRowLoopCount = 2
            For intRowLoop = 0 To dtReport.Rows.Count - 1
                intColLoopCount = 0 : strValue = ""
                For intColLoop = 0 To dtReport.Columns.Count - 1
                    If UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) <> "_H_" Then
                        If IsDBNull(dtReport.Rows(intRowLoop).Item(intColLoop)) Then
                            strValue = ""
                        ElseIf UCase(Mid(dtReport.Columns(intColLoop).ColumnName, 1, 3)) = "SNO" Then
                            strValue = Format(intRowLoopCount - 1, "0")
                        ElseIf InStr(CommonFxn.dateDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                            strValue = CommonFxn.DateCheck.DateToString(dtReport.Rows(intRowLoop).Item(intColLoop))
                        ElseIf InStr(CommonFxn.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                            strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0")
                        ElseIf InStr(CommonFxn.intDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                            strValue = Format(dtReport.Rows(intRowLoop).Item(intColLoop), "##,##0.00")
                        Else
                            strValue = dtReport.Rows(intRowLoop).Item(intColLoop)
                        End If

                        wbook.Application.Cells(intRowLoopCount, intColLoopCount + 1) = Replace(Replace(strValue, Chr(10), ""), Chr(13), " ")
                        intColLoopCount += 1
                    End If
                Next

                intRowLoopCount += 1
            Next

            wbook.Application.Range("A2:" & FrontObject.GetCharSequence(intColLoopCount) & intRowLoopCount).Select()
            With wbook.Application.Selection.Font
                .Name = "Arial" : .Size = 9
                .Strikethrough = False : .Superscript = False : .Subscript = False : .OutlineFont = False : .Shadow = False
            End With

            With wbook.Application.Selection
                .HorizontalAlignment = 1 : .VerticalAlignment = 1 : .Orientation = 0
                .AddIndent = False : .ShrinkToFit = False : .MergeCells = False
                .WrapText = True
            End With
            wbook.Application.Range("A1:A1").Select()
            ' ------------------------------------------------------------------------

        End Sub

#End Region

#Region " Special Cases - Report Generation "
        'Private Sub MakeExcelFile212()      ' All Alerts & Exceptions for PO / SR
        '    Dim strExcelFiles As String

        '    strExcelFiles = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "/Temp/" _
        '        & MakeExcelFile()

        '    Dim MailObj As New SendingMails(CommonFxn)
        '    If Trim(strMoreCriteria) = "" Then
        '        strEmailError = "Error in sending the mail!<br />Please define in Group Email Address in Company Master"
        '        Exit Sub
        '    End If

        '    If Not MailObj.SendMail("", CommonFxn.User.Name, Trim(strMoreCriteria), strReportName, "", strExcelFiles, True) Then
        '        strEmailError = "Error in sending the mail!<br />" & CommonFxn.ErrObj.ErrorMessage
        '    Else
        '        strEmailError = "Mail has being sent"
        '    End If
        'End Sub
        Private Sub MakeExcelFile218()          ' Pre Production Report

            Dim intColLoop, intRowLoop, intRowLoopcount As Integer
            Dim arrSelectDescr() As String
            'Dim NewFile As System.IO.File
            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            '' strFile = Replace(Replace(strReportName, "\", "_"), "/", "_") & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            strFile = Trim(strRepoID) & "_" & Trim(CommonFxn.User.ID) & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            'NewFile.Create(strPath & strFile)

            Dim ExcelObj As New Excel.Application
            Dim wb As Object

            Dim ws As Object
            wb = ExcelObj.Workbooks.Open(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\template.xls")
            '' wb = ExcelObj.Workbooks.Add
            ws = wb.Worksheets(1)
            ws.SaveAs(strPath & strFile, 56)

            Dim wbook As Excel.Workbook
            wbook = ExcelObj.Workbooks.Open(strPath & strFile)
            For intColLoop = 0 To dtReport.Columns.Count - 4
                wbook.Application.Cells(1, intColLoop + 1) = Replace(dtReport.Columns(intColLoop).Caption, "_", " ")
                wbook.Application.Columns(Chr(65 + intColLoop) & ":" & Chr(65 + intColLoop)).Select()
                If intColLoop = 0 Then
                    wbook.Application.Selection.ColumnWidth = 2.14
                ElseIf intColLoop = 1 Then
                    wbook.Application.Selection.ColumnWidth = 8.57
                ElseIf intColLoop = 2 Then
                    wbook.Application.Selection.ColumnWidth = 5.29
                ElseIf intColLoop = 3 Then
                    wbook.Application.Selection.ColumnWidth = 7.29
                ElseIf intColLoop = 4 Then
                    wbook.Application.Selection.ColumnWidth = 3.71
                ElseIf intColLoop = 5 Then
                    wbook.Application.Selection.ColumnWidth = 4.86
                ElseIf intColLoop = 6 Then
                    wbook.Application.Selection.ColumnWidth = 5.86
                ElseIf intColLoop = 8 Then
                    wbook.Application.Selection.ColumnWidth = 6
                ElseIf intColLoop = 9 Or intColLoop = 10 Then
                    wbook.Application.Selection.ColumnWidth = 4
                ElseIf intColLoop = 23 Then
                    wbook.Application.Selection.ColumnWidth = 33
                Else
                    wbook.Application.Selection.ColumnWidth = 8
                End If

                With wbook.Application.Selection
                    .HorizontalAlignment = 1
                    .VerticalAlignment = 1
                    .Orientation = 0
                    .AddIndent = False
                    .ShrinkToFit = False
                    .MergeCells = False
                    .WrapText = True
                End With
            Next

            wbook.Application.Range("A1:W1").Select()
            With wbook.Application.Selection.Font
                .Name = "Arial"
                .FontStyle = "Bold"
                .Size = 9
                .Strikethrough = False
                .Superscript = False
                .Subscript = False
                .OutlineFont = False
                .Shadow = False
            End With
            For intRowLoop = 0 To dtReport.Rows.Count - 1
                For intColLoop = 0 To dtReport.Columns.Count - 4
                    If intColLoop = 0 Then
                        wbook.Application.Cells(intRowLoop + 2, intColLoop + 1) = intRowLoop + 1
                    ElseIf InStr(CommonFxn.dateDataTypes, "--" & LCase(dtReport.Columns(intColLoop).DataType.Name) & "--") > 0 Then
                        'dtReport.Columns(intColLoop).DataType.Name Then
                        'intColLoop = 11 Or intColLoop = 12 Or intColLoop = 13 Or intColLoop = 14 Or intColLoop = 15 
                        'Or intColLoop = 16 Or intColLoop = 18 Or intColLoop = 19 Or intColLoop = 20 
                        'Or intColLoop = 21 Then
                        If IsDBNull(dtReport.Rows(intRowLoop).Item(intColLoop)) Then
                            wbook.Application.Cells(intRowLoop + 2, intColLoop + 1) = ""
                        Else
                            wbook.Application.Cells(intRowLoop + 2, intColLoop + 1) = Replace(Format(dtReport.Rows(intRowLoop).Item(intColLoop), "dd-MMM-yy"), "_", " ")
                        End If
                        'wbook.Application.Cells(intRowLoop + 2, intColLoop + 1) = Replace(IIf(dtReport.Rows(intRowLoop).Item(intColLoop) Is DBNull.Value, "", Format(dtReport.Rows(intRowLoop).Item(intColLoop), "dd-MMM-yy")), "_", " ")
                    Else
                        If IsDBNull(dtReport.Rows(intRowLoop).Item(intColLoop)) Then
                            wbook.Application.Cells(intRowLoop + 2, intColLoop + 1) = ""
                        Else
                            wbook.Application.Cells(intRowLoop + 2, intColLoop + 1) = Replace(Replace(dtReport.Rows(intRowLoop).Item(intColLoop), Chr(10), ""), Chr(13), " ")
                        End If
                        'wbook.Application.Cells(intRowLoop + 2, intColLoop + 1) = Replace(Replace(Replace(IIf(dtReport.Rows(intRowLoop).Item(intColLoop) Is DBNull.Value, "", dtReport.Rows(intRowLoop).Item(intColLoop)), "_", " "), Chr(13), " "), Chr(9), "")
                    End If
                Next
                intRowLoopcount = intRowLoop + 1
                wbook.Application.Range("A" & (intRowLoopcount + 1) & ":" & "X" & (intRowLoopcount + 1)).Select()
                With wbook.Application.Selection.Font
                    .Name = "Arial"
                    .Size = 8
                    .Strikethrough = False
                    .Superscript = False
                    .Subscript = False
                    .OutlineFont = False
                    .Shadow = False
                End With

                With wbook.Application.ActiveSheet.PageSetup
                    '.PrintGridlines = True
                    .PrintTitleRows = "$1:$1"
                    .PrintTitleColumns = ""
                End With

                wbook.Application.ActiveSheet.PageSetup.PrintArea = ""
                With wbook.Application.ActiveSheet.PageSetup

                    arrSelectDescr = strSetText.Split("|")
                    If arrSelectDescr.Length < 10 Then ReDim Preserve arrSelectDescr(9)

                    .LeftHeader = IIf(Trim(arrSelectDescr(0)) = "", "", "&""Arial""&12Customer: &""Arial,Bold""&12" & Trim(arrSelectDescr(0)))
                    .CenterHeader = IIf(Trim(arrSelectDescr(2)) = "", "", "&""Arial""&12Buyer: &""Arial,Bold""&12" & Trim(arrSelectDescr(2)))
                    .RightHeader = IIf(Trim(arrSelectDescr(3)) = "", "", "&""Arial""&12Department: &""Arial,Bold""&12" & Trim(arrSelectDescr(3)))
                    .LeftFooter = "Prepared by: " & Trim(CommonFxn.User.Name)
                    .CenterFooter = "Page: &P of &N"
                    .RightFooter = "Date: &D"
                    .LeftMargin = wbook.Application.InchesToPoints(0.25)
                    .RightMargin = wbook.Application.InchesToPoints(0.25)
                    .TopMargin = wbook.Application.InchesToPoints(0.75)
                    .BottomMargin = wbook.Application.InchesToPoints(0.75)
                    .HeaderMargin = wbook.Application.InchesToPoints(0.5)
                    .FooterMargin = wbook.Application.InchesToPoints(0.5)
                    .PrintHeadings = False
                    .PrintGridlines = True
                    '.PrintComments = wbook.xlPrintNoComments
                    '.PrintQuality = 96
                    '.CenterHorizontally = False
                    '.CenterVertically = False
                    .Orientation = 2        ' xlLandscape
                    '.Draft = False

                    '   Error - 2, 4, 6
                    '.PaperSize = 3      ' wbook.Application.xlPaperTabloid
                    '.PaperSize = 5      ' wbook.Application.xlPaperLegal
                    '.PaperSize = 7      ' wbook.Application.xlPaperExecutive
                    '.PaperSize = 9      ' wbook.Application.xlPaperA4
                    On Error Resume Next
                    .PaperSize = 8      ' wbook.Application.xlPaperA3
                    On Error GoTo 0
                    '.FirstPageNumber = xlAutomatic
                    '.Order = xlDownThenOver
                    '.BlackAndWhite = False
                    '.Zoom = 100
                    '.PrintErrors = xlPrintErrorsDisplayed
                End With

            Next
            wbook.Save()
            wbook.Close()
        End Sub
#End Region

#Region " Un-used - Commented - DataTable to Text file "
        'Private Sub btnDownLoad_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDownLoad.ServerClick
        '    Dim strPath, strFile As String
        '    strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
        '    'strFile = FrontObject.MakeHashFile(ds.Tables(0), strReportName, strPath, , ".xls", True)

        '    If blnFieldPickerApplicable <> True Then
        '        strFile = FrontObject.MakeHashFile(dtReport, strReportName, strPath, , ".xls", True)
        '    Else
        '        strFile = MakeUserHashFile(dtUserColumnHdr, dtReport, strReportName, strPath, strOrderByString, , ".xls", True)
        '    End If

        '    strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/"
        '    Response.Redirect(strPath & strFile)
        'End Sub
        'Public Function MakeUserHashFile(ByVal dtUserTemp As DataTable, ByVal dtTemp As DataTable, ByVal FileName As String, ByVal TgtFolder As String, ByVal strSortBy As String, Optional ByVal FieldDelimiter As String = vbTab, Optional ByVal FileExtention As String = ".txt", Optional ByVal PutFieldName As Boolean = False) As String
        '    Dim EdiFile As String, strLine, intRemoveZero As String
        '    Dim fw As System.IO.StreamWriter, i, j As Integer
        '    Dim strText As String
        '    Dim dr() As DataRow

        '    dr = dtTemp.Select("", strSortBy)

        '    EdiFile = FileName & FileExtention
        '    fw = System.IO.File.CreateText(TgtFolder & EdiFile)

        '    If PutFieldName Then
        '        strLine = ""
        '        For i = 0 To dtUserTemp.Rows.Count - 1
        '            strText = Replace(Trim(dtUserTemp.Rows(i).Item("columnName")), "_", " ")

        '            strText = Replace(strText, Chr(10), "")
        '            strText = Replace(strText, Chr(13), "\n")

        '            If UCase(Left(dtUserTemp.Rows(i).Item("columnName"), 3)) <> "_H_" Then
        '                strLine &= IIf(strLine = "", "", FieldDelimiter) & strText
        '            End If
        '        Next
        '        fw.WriteLine(strLine)
        '    End If

        '    For j = 0 To dtTemp.Rows.Count - 1
        '        strLine = ""
        '        For i = 0 To dtUserTemp.Rows.Count - 1


        '            If UCase(Left(dtUserTemp.Rows(i).Item("fieldName"), 3)) <> "_H_" Then
        '                If IsDBNull(dr(j).Item(dtUserTemp.Rows(i).Item("fieldName"))) Then
        '                    strLine &= IIf(strLine = "", "", FieldDelimiter) & " "

        '                Else
        '                    strText = Replace(Trim(dr(j).Item(dtUserTemp.Rows(i).Item("fieldName"))), Chr(10), " ")
        '                    strText = Replace(strText, Chr(13), " ")
        '                    strText = Trim(strText)

        '                    If InStr(dtUserTemp.Rows(i).Item("fieldName"), "removeZeros_") > 0 Then
        '                        '//For removing zeros// 
        '                        intRemoveZero = Val((dtUserTemp.Rows(i).Item("fieldName")).Substring((dtUserTemp.Rows(i).Item("fieldName")).IndexOf("_") + 1, 1))
        '                        If intRemoveZero = 0 Then
        '                            strText = FrontObject.removeZeros(strText)
        '                        Else
        '                            strText = FrontObject.removeZeros(strText, intRemoveZero)
        '                        End If

        '                    ElseIf InStr(dtUserTemp.Rows(i).Item("fieldName"), "formatDouble_") > 0 Then
        '                        intRemoveZero = Val((dtUserTemp.Rows(i).Item("fieldName")).Substring((dtUserTemp.Rows(i).Item("fieldName")).IndexOf("_") + 1, 1))
        '                        If intRemoveZero = 0 Then
        '                            strText = Val(strText)
        '                        ElseIf intRemoveZero = 3 Then
        '                            strText = IIf(Val(strText) > 0, Format(Val(strText), "#,##0.000"), Val(strText))
        '                        Else
        '                            strText = IIf(Val(strText) > 0, Format(Val(strText), "#,##0.00"), Val(strText))
        '                        End If


        '                    End If


        '                    strLine &= IIf(strLine = "", "", FieldDelimiter) & IIf(Trim(dr(j).Item(dtUserTemp.Rows(i).Item("fieldName"))) = "", " ", strText)
        '                End If
        '            End If
        '        Next
        '        fw.WriteLine(strLine)
        '    Next
        '    fw.Close()
        '    MakeUserHashFile = EdiFile
        'End Function
#End Region

#Region " ORDER ANALYSIS CODING, FORMATS & BUTTON CLICK "

#Region " Formats Of Order Analysis New Report "
        Private Sub FormatOrderAnalysis(ByVal intReportMode As Integer)
            Dim strtemp, strForm, strAnchorstring As String
            Dim intColLoop, intDisplayColLoop As Integer
            Dim blnOpening, blnBacklock As Boolean
            Dim dbOpening, dbOrderAdd, dbOrders, dbBacklock, dbTarget, dbShipped, dbCancel, dbBalance, DBPending As Double
            Dim dbNOTotal, dbSTTotal, dbOSTotal, dbCSTotal As Double
            Dim dRow, dr() As DataRow


            strtemp = "" : strForm = ""
            blnOpening = False : blnBacklock = False
            dbOpening = 0.0 : dbOrderAdd = 0.0 : dbBacklock = 0.0 : dbTarget = 0.0 : dbShipped = 0.0 : dbCancel = 0.0 : dbBalance = 0.0 : DBPending = 0.0 : dbOrders = 0.0
            dbNOTotal = 0.0 : dbSTTotal = 0.0 : dbOSTotal = 0.0 : dbCSTotal = 0.0

            '---------------------- Checking for No Records in DataSet ----------------------
            If dsNewPOA.Tables(0).Rows.Count = 0 Or dsNewPOA.Tables(1).Rows.Count = 0 Then
                strtemp = "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>" _
                                   & "<tr class='Question  Bold Large' align=center valign=middle> No Records </tr></table>"
                PutValue(intReportMode, strtemp)
                Exit Sub
            End If

            '---------------------- Column Headings ---------------------------------------
            For intColLoop = 0 To 4
                If intReportMode = 6 Then 'For CSV
                    strtemp &= IIf(intColLoop > 0, vbTab, "") _
                        & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                Else
                    If Trim(dtUserColumnHdr.Rows(intColLoop).Item("ColumnNo")).Equals("002") Then
                        strtemp &= "<td colspan='3' align='center' valign='middle' class='questions Bold XXSmall BorderBottomWhite " & IIf(intColLoop > 0, "BorderRightWhite", "BorderRight") & " BorderTop " & IIf(intColLoop < dsNewPOA.Tables(1).Rows.Count - 1, "BorderLeft", "BorderLeftWhite") & "' width='10%'>" _
                                      & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</td>"
                    ElseIf Trim(dtUserColumnHdr.Rows(intColLoop).Item("ColumnNo")).Equals("003") Then
                        strtemp &= "<td colspan='4' align='center' valign='middle' class='questions Bold XXSmall BorderBottomWhite BorderLeft " & IIf(intColLoop > 0, "BorderRightWhite", "BorderRight") & " BorderTop " & IIf(intColLoop < dsNewPOA.Tables(1).Rows.Count - 1, "", "BorderLeft") & "' width='10%'>" _
                              & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</td>"
                    Else
                        strtemp &= "<td align='center' valign='bottom' class='questions Bold XXSmall BorderTop " & IIf(intColLoop > 0, "BorderRight", "BorderRightWhite") & "  " & IIf(intColLoop < dsNewPOA.Tables(1).Rows.Count - 1, "BorderTop", "BorderLeft") & "' width='10%'>" _
                                 & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</td>"
                    End If
                End If
            Next
            If intReportMode <> 6 Then 'For CSV
                strtemp = "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>" _
                                    & "<tr rowspan='4' class='silver' align=center valign=middle>" & strtemp & "</tr><tr class='silver' align=center valign=middle>"
                'PutValue(intReportMode, strtemp)
            End If

            For intColLoop = 5 To 14
                If intReportMode = 6 Then 'For CSV
                    strtemp &= IIf(intColLoop > 0, vbTab, "") _
                        & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                Else
                    strtemp &= "<td align='center' valign='middle' class='questions Bold XSmall " & IIf(intColLoop > 0, "BorderRightWhite", "BorderRight") & " BorderBottom  " & IIf(intColLoop < dsNewPOA.Tables(1).Rows.Count - 1, "BorderLeftWhite", "BorderLeft") & " BorderRight' width='10%'>" _
                        & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</td>"
                End If
            Next
            strtemp &= "</tr><tr class='silver' align=center valign=middle>"
            'PutValue(intReportMode, strtemp)

            strtemp &= "<td align='center' valign='middle' class='questions Bold Small " & IIf(intColLoop > 0, "BorderRightWhite", "BorderRight") & "  " & IIf(intColLoop < dsNewPOA.Tables(1).Rows.Count - 1, "Borderleft", "Borderleft") & "' width='10%'>&nbsp;</td>"
            For intColLoop = 15 To 23
                If intReportMode = 6 Then 'For CSV
                    strtemp &= IIf(intColLoop > 0, vbTab, "") _
                        & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                Else
                    strtemp &= "<td align='center' valign='middle' class='questions " & IIf(intColLoop > 0, "BorderRightWhite", "BorderRight") & " BorderTopWhite BorderBottom " & IIf(intColLoop < dsNewPOA.Tables(1).Rows.Count - 1, "BorderLeftWhite", "BorderLeft") & "' style=' width:10%; Font-Size:9px'>" _
                        & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</td>"
                End If
            Next
            'strtemp &= "<td align='center' valign='middle' class='questions Bold Small " & IIf(intColLoop > 0, "BorderRightWhite", "BorderRight") & " BorderTop BorderBottom " & IIf(intColLoop < dsNewPOA.Tables(1).Rows.Count - 1, "BorderRightWhite", "BorderRight") & "' width='10%'>&nbsp;</td>"
            strtemp &= "</tr><tr class='silver' align=center valign=middle>"
            'PutValue(intReportMode, strtemp)
            'strtemp &= "<td align='center' valign='middle' class='questions Bold Small " & IIf(intColLoop > 0, "BorderRightWhite", "BorderRight") & " BorderTop BorderBottom " & IIf(intColLoop < dsNewPOA.Tables(1).Rows.Count - 1, "BorderRightWhite", "BorderRight") & "' width='10%'>A</td>"
            For intColLoop = 24 To dtUserColumnHdr.Rows.Count - 1
                If intReportMode = 6 Then 'For CSV
                    strtemp &= IIf(intColLoop > 0, vbTab, "") _
                        & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                Else
                    strtemp &= "<td align='center' valign='middle' class='questions  " & IIf(intColLoop > 0, "BorderRightWhite", "BorderRight") & " BorderBottom BorderTopWhite " & IIf(intColLoop < dsNewPOA.Tables(1).Rows.Count - 1, "BorderLeftWhite", "BorderLeft") & "' Style='width:10%; Font-Size:9px;'>" _
                        & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</td>"
                End If
            Next
            strtemp &= "</tr>"

            PutValue(intReportMode, strtemp)

            strtemp = ""
            dr = dsNewPOA.Tables(1).Select

            '  -----  Print Row ---------------------------------------------------

            For intColLoop = 0 To dsNewPOA.Tables(1).Rows.Count - 1
                dRow = dr(intColLoop)
                intDisplayColLoop = 0
                strtemp = "<tr>"
                '-------------------- Months ---------------------------------------
                strForm = Trim(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"))
                strtemp &= "<td align=left valign=bottom'" & "' class='questions XXSmall BorderRight BorderLeft BorderBottom" & IIf(intColLoop = 0, " ", "") & "'><b>" & strForm & "</b></td>"

                '-------------------------- Open Order ---------------------------------
                intDisplayColLoop += 1
                strAnchorstring = GetAnchorStringMIS(dRow, "MIS088", intDisplayColLoop)
                If DBPending = 0.0 And blnOpening = False Then
                    'If Trim(dsNewPOA.Tables(0).Rows(0).Item(0) & "") = "" Or Trim(dsNewPOA.Tables(0).Rows(0).Item(2) & "") = "" Or Trim(dsNewPOA.Tables(0).Rows(0).Item(3) & "") = "" Then
                    '    dbOpening = 0.0
                    'Else
                    dbOpening = IIf(dbOpening <> 0.0, dbOpening, 0.0) + Val(dsNewPOA.Tables(0).Rows(0).Item(0)) - Val(dsNewPOA.Tables(0).Rows(0).Item(2)) - Val(dsNewPOA.Tables(0).Rows(0).Item(3))
                    blnOpening = True
                    'End If
                Else
                    dbOpening = DBPending
                End If
                'If (intColLoop = 0) Then
                '    dbOpening = 686073.04
                'End If
                strtemp &= "<td align=right valign=bottom'" & "' class='questions XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " ", "") & "'>" _
                                & IIf(intReportMode > 0, "", strAnchorstring) _
                                & IIf(dbOpening = 0.0, "&nbsp;", Format(dbOpening, "##,##0.00")) & "</td>"

                '------------------------ New Orders Received ----------------------------
                intDisplayColLoop += 1
                strAnchorstring = GetAnchorStringMIS(dRow, "MIS088", intDisplayColLoop)
                dbOrderAdd = IIf(Trim(dsNewPOA.Tables(1).Rows(intColLoop).Item("OrdersAdded")) <> ".000", Val(Trim(dsNewPOA.Tables(1).Rows(intColLoop).Item("OrdersAdded"))), 0.0)
                dbNOTotal += dbOrderAdd
                strtemp &= "<td align=right valign=bottom'" & "' class='questions XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " ", "") & "'>" _
                             & IIf(intReportMode > 0, "", strAnchorstring) _
                             & IIf(dbOrderAdd <= 0.0, "&nbsp;", Format(dbOrderAdd, "##,##0.00")) & "</a></td>"

                '------------------------ Orders To Execute ----------------------------
                intDisplayColLoop += 1
                strAnchorstring = ""
                dbOrders = dbOpening + dbOrderAdd
                strtemp &= "<td align=right valign=bottom'" & "' class='questions XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " ", "") & "'>" _
                             & IIf(intReportMode > 0, "", strAnchorstring) _
                             & IIf(dbOrders <= 0.0, "&nbsp;", Format(dbOrders, "##,##0.00")) & "</td>"

                '--------------------- Shipment Backlock -------------------------------
                intDisplayColLoop += 1
                strAnchorstring = GetAnchorStringMIS(dRow, "MIS088", intDisplayColLoop)
                If dbBalance = 0.0 And blnBacklock = False Then
                    'If Trim(dsNewPOA.Tables(0).Rows(0).Item(1) & "") = "" Or Trim(dsNewPOA.Tables(0).Rows(0).Item(2) & "") = "" Or Trim(dsNewPOA.Tables(0).Rows(0).Item(3) & "") = "" Then
                    '    dbBacklock = 0.0
                    'Else
                    dbBacklock = IIf(dbBacklock <> 0.0, dbBacklock, 0.0) + Val(dsNewPOA.Tables(0).Rows(0).Item(1)) - Val(dsNewPOA.Tables(0).Rows(0).Item(2)) - Val(dsNewPOA.Tables(0).Rows(0).Item(3))
                    blnBacklock = True
                    'End If

                Else
                    dbBacklock = dbBalance
                End If
                strtemp &= "<td align=right valign=bottom'" & "' class='questions XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " ", "") & "'>" _
                             & IIf(intReportMode > 0, "", strAnchorstring) _
                             & IIf(dbBacklock <= 0.0, "&nbsp;", Format(dbBacklock, "##,##0.00")) & "</td>"

                '--------------------- Shipment Targeted -------------------------------
                intDisplayColLoop += 1
                strAnchorstring = GetAnchorStringMIS(dRow, "MIS088", intDisplayColLoop)
                dbTarget = IIf(Trim(dsNewPOA.Tables(1).Rows(intColLoop).Item("ShipmentTargeted")) <> ".000", Val(Trim(dsNewPOA.Tables(1).Rows(intColLoop).Item("ShipmentTargeted"))), 0.0)
                dbSTTotal += dbTarget
                strtemp &= "<td align=right valign=bottom'" & "' class='questions XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " ", "") & "'>" _
                            & IIf(intReportMode > 0, "", strAnchorstring) _
                            & IIf(dbTarget <= 0.0, "&nbsp;", Format(dbTarget, "##,##0.00")) & "</a></td>"

                '--------------------- Order Shipped -------------------------------
                intDisplayColLoop += 1
                strAnchorstring = GetAnchorStringMIS(dRow, "MIS088", intDisplayColLoop)
                dbShipped = IIf(Trim(dsNewPOA.Tables(1).Rows(intColLoop).Item("OrdersShipped")) <> ".000", Val(Trim(dsNewPOA.Tables(1).Rows(intColLoop).Item("OrdersShipped"))), 0.0)
                dbOSTotal += dbShipped
                strtemp &= "<td align=right valign=bottom'" & "' class='questions XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " ", "") & "'>" _
                             & IIf(intReportMode > 0, "", strAnchorstring) _
                              & IIf(dbShipped <= 0.0, "&nbsp;", Format(dbShipped, "##,##0.00")) & "</a></td>"

                '--------------------- Cancelled Shipment -------------------------------
                intDisplayColLoop += 1
                strAnchorstring = GetAnchorStringMIS(dRow, "MIS088", intDisplayColLoop)
                dbCancel = IIf(Trim(dsNewPOA.Tables(1).Rows(intColLoop).Item("OrdersCancelled")) <> ".000", Val(Trim(dsNewPOA.Tables(1).Rows(intColLoop).Item("OrdersCancelled"))), 0.0)
                dbCSTotal += dbCancel
                strtemp &= "<td align=right valign=bottom'" & "' class='questions XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " ", "") & "'>" _
                             & IIf(intReportMode > 0, "", strAnchorstring) _
                            & IIf(dbCancel <= 0.0, "&nbsp;", Format(dbCancel, "##,##0.00")) & "</a></td>"

                '--------------------- Balance -------------------------------
                intDisplayColLoop += 1
                strAnchorstring = GetAnchorStringMIS(dRow, "MIS088", intDisplayColLoop)
                dbBalance = IIf(dbBacklock <> 0.0, dbBacklock, 0.0) + IIf(dbTarget <> 0.0, dbTarget, 0.0) - IIf(dbShipped <> 0.0, dbShipped, 0.0) - IIf(dbCancel <> 0.0, dbCancel, 0.0)
                strtemp &= "<td align=right valign=bottom'" & "' class='questions XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " ", "") & "'>" _
                             & IIf(intReportMode > 0, "", strAnchorstring) _
                             & IIf(dbBalance <= 0.0, "&nbsp;", Format(dbBalance, "##,##0.00")) & "</td>"

                '--------------------- Pending Orders to Execute -------------------------------
                intDisplayColLoop += 1
                strAnchorstring = GetAnchorStringMIS(dRow, "MIS088", intDisplayColLoop)
                DBPending = IIf(dbOpening <> 0.0, dbOpening, 0.0) + IIf(dbOrderAdd <> 0.0, dbOrderAdd, 0.0) - IIf(dbShipped <> 0.0, dbShipped, 0.0) - IIf(dbCancel <> 0.0, dbCancel, 0.0)
                strtemp &= "<td align=right valign=bottom'" & "' class='questions XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " ", "") & "'>" _
                             & IIf(intReportMode > 0, "", strAnchorstring) _
                             & IIf(DBPending <= 0.0, "&nbsp;", Format(DBPending, "##,##0.00")) & "</td></tr>"

                PutValue(intReportMode, strtemp)
                strtemp = ""
                dbOpening = 0.0 : dbOrders = 0.0 : dbOrderAdd = 0.0 : dbBacklock = 0.0 : dbTarget = 0.0 : dbShipped = 0.0 : dbCancel = 0.0
            Next

            'ds = CommonFxn.GetData("Select 0 As C1, Space(255) As C2, Space(255) As C3, Space(255) As C4 " & _
            '  " Space(255) As C5, Space(255) As C6, Space(255) As C7, Space(255) As C8, Space(255) As C9, Space(255) As C10 Where 1=1 ")

            'dRow = ds.Tables(0).NewRow

            intDisplayColLoop = 22

            strAnchorstring = GetAnchorStringMIS(dRow, "MIS088", intDisplayColLoop)

            strtemp &= "<tr><td align=Left valign=bottom'" & "' class='questions BOLD XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'> Total </td>"
            strtemp &= "<td align=right valign=bottom'" & "' class='questions BOLD XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td>"
            strtemp &= "<td align=right valign=bottom'" & "' class='questions BOLD XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                                & IIf(intReportMode > 0, "", strAnchorstring) _
                              & IIf(dbNOTotal <= 0.0, "&nbsp;", Format(dbNOTotal, "##,##0.00")) & "</td>"
            intDisplayColLoop += 3
            strAnchorstring = GetAnchorStringMIS(dRow, "MIS088", intDisplayColLoop)
            strtemp &= "<td align=right valign=bottom'" & "' class='questions BOLD XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td>"
            strtemp &= "<td align=right valign=bottom'" & "' class='questions BOLD XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td>"
            strtemp &= "<td align=right valign=bottom'" & "' class='questions BOLD XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                                 & IIf(intReportMode > 0, "", strAnchorstring) _
                                & IIf(dbSTTotal <= 0.0, "&nbsp;", Format(dbSTTotal, "##,##0.00")) & "</td>"
            intDisplayColLoop += 1
            'strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
            strtemp &= "<td align=right valign=bottom'" & "' class='questions BOLD XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                                & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDER" & Chr(34) & ", " & Chr(34) & dsNewPOA.Tables(2).Rows(0).Item("FromDate") & Chr(34) & ", " & Chr(34) & dsNewPOA.Tables(2).Rows(0).Item("ToDate") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & IIf(dbOSTotal <= 0.0, "&nbsp;", Format(dbOSTotal, "##,##0.00")) & "</td>"
            intDisplayColLoop += 1
            'strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
            strtemp &= "<td align=right valign=bottom'" & "' class='questions BOLD XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                                & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDER" & Chr(34) & ", " & Chr(34) & dsNewPOA.Tables(2).Rows(0).Item("FromDate") & Chr(34) & ", " & Chr(34) & dsNewPOA.Tables(2).Rows(0).Item("ToDate") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & IIf(dbCSTotal <= 0.0, "&nbsp;", Format(dbCSTotal, "##,##0.00")) & "</td>"
            strtemp &= "<td align=right valign=bottom'" & "' class='questions BOLD XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td>"
            strtemp &= "<td align=right valign=bottom'" & "' class='questions BOLD XXSmall BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td></tr>"
            strtemp &= "</Table>"
            PutValue(intReportMode, strtemp)

            Dim Sysstr, Usrstr As String
            Dim syscount As Integer


            CommonFxn.ExecuteQuery("DELETE  FROM SysRepConfigPO")
            CommonFxn.ExecuteQuery("DELETE  FROM UserRepConfigPO")
            Dim strdate As Date
            Dim str As String

            str = CommonFxn.DateCheck.DateToString(Now.Date)
            strdate = RepFxn.GetDate(str, 1)
            syscount = 1
            For intColLoop = 0 To 2

                Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
                " Values('MIS082','00" & syscount & "', " & _
                " ' ', '" & Replace(dsNewPOA.Tables(1).Rows(0).Item(1), "_", " ") & "" & intColLoop & "', " & _
                " 'C', 0,0,0,1)"
                CommonFxn.ExecuteQuery(Sysstr)

                Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                     " Values('DEL0MIS082 ','MIS082','00" & syscount & "'," & syscount & ",0)"
                CommonFxn.ExecuteQuery(Usrstr)

                '--------------------------- MIS083 ----------------------------------
                Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
               " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
               " Values('MIS083','00" & syscount & "', " & _
               " ' ', '" & Replace(dsNewPOA.Tables(1).Rows(0).Item(1), "_", " ") & "" & intColLoop & "', " & _
               " 'C', 0,0,0,1)"
                CommonFxn.ExecuteQuery(Sysstr)

                Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                     " Values('DEL0MIS082 ','MIS083','00" & syscount & "'," & syscount & ",0)"
                CommonFxn.ExecuteQuery(Usrstr)
                '--------------------------------------------------------------------
                syscount += 1

            Next
            '-------------------------------------------------------------------------

            'Sysstr = ""
            'Usrstr = ""
            'syscount += 1
            'For intColLoop = 0 To dsNewPOA.Tables(1).Rows.Count - 1
            '    Sysstr = ""
            '    Usrstr = ""
            '    Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
            '    " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
            '    " Values('MIS082','00" & syscount & "', " & _
            '    " '" & Replace(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"), "_", " ") & "', '" & Replace(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"), "_", " ") & "', " & _
            '    " 'C', 0,0,0,1)"
            '    CommonFxn.ExecuteQuery(Sysstr)

            '    Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
            '         " Values('DEL0MIS082 ','MIS082','00" & syscount & "'," & syscount & ",0)"
            '    CommonFxn.ExecuteQuery(Usrstr)
            '    syscount += 1
            'Next

            'Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
            '    " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
            '    " Values('MIS082','00" & syscount & "', " & _
            '    " 'Total', 'Total', " & _
            '    " 'C', 0,0,0,1)"
            'CommonFxn.ExecuteQuery(Sysstr)

            'Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
            '     " Values('DEL0MIS082 ','MIS082','00" & syscount & "'," & syscount & ",0)"
            'CommonFxn.ExecuteQuery(Usrstr)

            'CommonFxn.ExecuteQuery("DELETE  FROM SysRepConfigPO")
            'CommonFxn.ExecuteQuery("DELETE  FROM UserRepConfigPO")


            'Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
            '    " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
            '    " Values('MIS082','00" & syscount & "', " & _
            '    " '', '" & Replace(dsNewPOA.Tables(1).Rows(0).Item(1), "_", " ") & "', " & _
            '    " 'C', 0,0,0,1)"
            'CommonFxn.ExecuteQuery(Sysstr)
            'Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
            '         " Values('DEL0MIS082 ','MIS082','00" & syscount & "'," & syscount & ",0)"
            'CommonFxn.ExecuteQuery(Usrstr)
            '-------------------------------------------------------------------------
            'Dim dtcount As Integer
            Sysstr = ""
            Usrstr = ""

            For intColLoop = 0 To dsNewPOA.Tables(1).Rows.Count - 1
                Sysstr = ""
                Usrstr = ""
                If syscount > 9 Then
                    Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                             " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
                             " Values('MIS082','0" & syscount & "', " & _
                             " '" & Replace(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"), "_", " ") & "', '" & Replace(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"), "_", " ") & "', " & _
                             " 'C', 0,0,0,1)"
                    CommonFxn.ExecuteQuery(Sysstr)

                    Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                         " Values('DEL0MIS082 ','MIS082','0" & syscount & "'," & syscount & ",0)"
                    CommonFxn.ExecuteQuery(Usrstr)
                    '--------------------------- MIS083 ----------------------------------
                    Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                             " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
                             " Values('MIS083','0" & syscount & "', " & _
                             " '" & Replace(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"), "_", " ") & "', '" & Replace(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"), "_", " ") & "', " & _
                             " 'C', 0,0,0,1)"
                    CommonFxn.ExecuteQuery(Sysstr)

                    Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                         " Values('DEL0MIS082 ','MIS083','0" & syscount & "'," & syscount & ",0)"
                    CommonFxn.ExecuteQuery(Usrstr)
                    '------------------------------------------------------------------------
                Else
                    Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                             " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
                             " Values('MIS082','00" & syscount & "', " & _
                             " '" & Replace(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"), "_", " ") & "', '" & Replace(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"), "_", " ") & "', " & _
                             " 'C', 0,0,0,1)"
                    CommonFxn.ExecuteQuery(Sysstr)

                    Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                         " Values('DEL0MIS082 ','MIS082','00" & syscount & "'," & syscount & ",0)"
                    CommonFxn.ExecuteQuery(Usrstr)
                    '--------------------------- MIS083 ----------------------------------
                    Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                             " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
                             " Values('MIS083','00" & syscount & "', " & _
                             " '" & Replace(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"), "_", " ") & "', '" & Replace(dsNewPOA.Tables(1).Rows(intColLoop).Item("Months"), "_", " ") & "', " & _
                             " 'C', 0,0,0,1)"
                    CommonFxn.ExecuteQuery(Sysstr)

                    Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                         " Values('DEL0MIS082 ','MIS083','00" & syscount & "'," & syscount & ",0)"
                    CommonFxn.ExecuteQuery(Usrstr)
                    '------------------------------------------------------------------------

                End If
                syscount += 1
            Next
            If syscount > 9 Then
                Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                    " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
                    " Values('MIS082','0" & syscount & "', " & _
                    " 'Total', 'Total', " & _
                    " 'C', 0,0,0,1)"
                CommonFxn.ExecuteQuery(Sysstr)

                Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                     " Values('DEL0MIS082 ','MIS082','0" & syscount & "'," & syscount & ",0)"
                CommonFxn.ExecuteQuery(Usrstr)

                '----------------------MIS083---------------------------------------------
                Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                    " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
                    " Values('MIS083','0" & syscount & "', " & _
                    " 'Total', 'Total', " & _
                    " 'C', 0,0,0,1)"
                CommonFxn.ExecuteQuery(Sysstr)

                Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                     " Values('DEL0MIS082 ','MIS083','0" & syscount & "'," & syscount & ",0)"
                CommonFxn.ExecuteQuery(Usrstr)
                '-------------------------------------------------------------------------
            Else
                Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                    " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
                    " Values('MIS082','00" & syscount & "', " & _
                    " 'Total', 'Total', " & _
                    " 'C', 0,0,0,1)"
                CommonFxn.ExecuteQuery(Sysstr)

                Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                     " Values('DEL0MIS082 ','MIS082','00" & syscount & "'," & syscount & ",0)"
                CommonFxn.ExecuteQuery(Usrstr)

                '----------------------MIS083---------------------------------------------
                Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                    " FieldPrecision, FieldFormula, FieldWidth, FieldWrap) " & _
                    " Values('MIS083','00" & syscount & "', " & _
                    " 'Total', 'Total', " & _
                    " 'C', 0,0,0,1)"
                CommonFxn.ExecuteQuery(Sysstr)

                Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                     " Values('DEL0MIS082 ','MIS083','00" & syscount & "'," & syscount & ",0)"
                CommonFxn.ExecuteQuery(Usrstr)
                '-------------------------------------------------------------------------
            End If



        End Sub
        Public Sub FormatOrderDrillDownReport(ByVal intReportMode As Integer)
            Dim strtemp As String

            '---------------------- Checking for No Records in DataSet ----------------------
            If dsReport1.Tables(0).Rows.Count = 0 Then
                strtemp = "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>" _
                                   & "<tr class='Question  Bold Large' align=center valign=middle> No Records </tr></table>"
                PutValue(intReportMode, strtemp)
                Exit Sub
            End If
            '--------------------------------------------------------------------------------
            If Trim(dsReport1.Tables(1).Rows(0).Item("F1")) <> "" Then
                FormatOrderDrillDownReport1(intReportMode)
                Exit Sub
            End If

            Dim strcheck1, strcheck2, strcheck3, strAnchorstring As String
            Dim arr() As String
            Dim intColLoop, intRowLoop, intDisplayRowLoop, intcolInnerLoop1, intcolInnerLoop2 As Integer
            Dim strRowString, strLastRowString, lasthdr, temp, strtemp1 As String
            Dim dr(), dRow As DataRow
            Dim dblDTotal1, tp, dbTotal, dbSum, dbGrandTotal(), dbSubTotal1(), dbSubTotal2() As Double
            ReDim arr(dtUserColumnHdr.Rows.Count + 1)
            ReDim dbGrandTotal(dtUserColumnHdr.Rows.Count + 1)
            ReDim dbSubTotal1(dtUserColumnHdr.Rows.Count + 1)
            ReDim dbSubTotal2(dtUserColumnHdr.Rows.Count + 1)
            'Dim strSelCriteria As String
            'dr = dsReport1.Tables(0).Select("", strOrderByString)
            dr = dsReport1.Tables(0).Select()
            temp = "" : strtemp1 = ""
            dblDTotal1 = 0.0
            PutValue(intReportMode, "<table cellSpacing='0' cellPadding='0' border='0' width='100%'>")
            PutValue(intReportMode, "<tr>")
            If RepFxn.strSummary = "" Then
                PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & Replace(SummarySel, "|", ",") & "&nbsp;</td>")
            Else
                PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & RepFxn.strSummary & "&nbsp;</td>")
            End If
            PutValue(intReportMode, "</tr>")
            PutValue(intReportMode, "<tr>")
            If RepFxn.strShipStatus = "" Then
                PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & Replace(ShipSel, "|", " ") & "&nbsp;</td>")
            Else
                PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & RepFxn.strShipStatus & "&nbsp;</td>")

            End If
            PutValue(intReportMode, "</tr>")
            PutValue(intReportMode, "</table>")

            ' -- Put Column Heading ---------------------------------------------
            strtemp = ""
            intColLoop = 0
            For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                If intReportMode = 6 Then 'For CSV
                    strtemp &= IIf(intColLoop > 0, vbTab, "") _
                        & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                Else
                    'If intColLoop < 3 Then
                    '    strTemp &= "<td align='right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "", "BorderRight") & "'><b>" _
                    '            & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</b></td>"

                    'Else
                    strtemp &= "<td align='right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dsReport1.Tables(0).Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'><b>" _
                              & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</b></td>"
                    'End If
                    arr(intColLoop) = dtUserColumnHdr.Rows(intColLoop).Item("ColumnName")
                End If
            Next
            lasthdr = dtUserColumnHdr.Rows(intColLoop - 1).Item("ColumnName")
            'strTemp &= "<td align='Right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'> Total </td>"
            If intReportMode <> 6 Then
                strtemp1 = "<TABLE cellSpacing='0' cellPadding='0' border='0' width='100%'>" _
                    & "<tr class='Silver' align=center valign=middle>" & strtemp & "</tr>"
            End If
            Dim str1 As String
            Dim dtUserlen As Integer
            intColLoop = 0 : intcolInnerLoop1 = 0 : intcolInnerLoop2 = 0

            '--------------------------------------------------------------------------
            dtUserlen = dtUserColumnHdr.Rows.Count - 4
            intDisplayRowLoop = 0
            Dim intRowLoop1, intDisplayColLoop As Integer
            Dim form, strtp As String
            strcheck1 = "" : strcheck2 = "" : strcheck3 = "" : strtemp = "" : form = ""
            intRowLoop = 0

            Dim intcolloop1, count As Integer
            Dim icount As Integer

            strcheck1 = dsReport1.Tables(0).Rows(0).Item("Particulars1")
            strcheck2 = dsReport1.Tables(0).Rows(0).Item("particulars2")
            strcheck3 = dsReport1.Tables(0).Rows(0).Item("particulars3")

            intcolloop1 = 3

            count = 0
            intDisplayColLoop = 1
            While intColLoop < dr.Length
                dRow = dr(intColLoop)

                intcolloop1 = 3

                count = 0
                dbTotal = 0
                Do While intRowLoop < dr.Length

                    '------------ Build Row String ----------------------------------

                    strRowString = ""
                    intRowLoop += 1
                    strLastRowString = strRowString
                Loop
                form = ""

                strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
                '------------------------ Print Row ---------------------------------
                'If strcheck2 = "" Then form = "<td align=left colspan='3' valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck1 & "</td>"
                'If strcheck3 = "" And strcheck2 <> "" Then form = "<td align=left colspan='2' valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck1 & "</td>"
                form = "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                       & IIf(intReportMode > 0, "", "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                       & strcheck1 & "</a></td>"

                'form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck2 & "</td>"
                'form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck3 & "</td>"

                While (intColLoop < dsReport1.Tables(0).Rows.Count And strcheck1 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars1"))
                    Do While strcheck1 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars1")
                        dRow = dr(intColLoop)
                        strcheck2 = dsReport1.Tables(0).Rows(intColLoop).Item("particulars2")
                        'If form = "" Then
                        '    'form = "<td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td>"
                        'Else
                        'End If
                        ' If strcheck2 <> "" Then
                        intDisplayColLoop = 2
                        strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
                        If form = "" Then
                            '    form = "<td>&nbsp;&nbsp;</td>"
                            'Else
                            form &= "<td>&nbsp;&nbsp;</td><td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                              & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & strcheck2 & "</a></td>"
                        Else
                            form &= "<td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                               & IIf(intReportMode > 0, "", "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & strcheck2 & "</a></td>"
                        End If
                        ' End If
                        Do While strcheck2 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars2") And (intColLoop < dsReport1.Tables(0).Rows.Count) And strcheck1 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars1")
                            strcheck3 = dsReport1.Tables(0).Rows(intColLoop).Item("particulars3")
                            dRow = dr(intColLoop)
                            'If strcheck3 = "" And strcheck2 <> "" Then
                            intDisplayColLoop = 3
                            strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
                            If form = "" Then
                                form = "<td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td><td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                              & IIf(intReportMode > 0, "", "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & strcheck3 & "</a></td>"
                            Else
                                form &= "<td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                             & IIf(intReportMode > 0, "", "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & strcheck3 & "</a></td>"
                            End If
                            ' End If
                            Do While strcheck3 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars3") And (intColLoop < dsReport1.Tables(0).Rows.Count) And strcheck1 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars1") And strcheck2 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars2")
                                If strcheck3 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars3") And dsReport1.Tables(0).Rows(intColLoop).Item("Months") = arr(intcolloop1) Then
                                    dRow = dr(intColLoop)
                                    tp = Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
                                    dbTotal += Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
                                    If tp < 0 Then
                                        strtp = "(" + Format(IIf(tp < 0, Convert(tp), tp), "##,##0.00") + ")"
                                    Else
                                        strtp = Format(tp, "##,##0.00")
                                    End If

                                    form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                                    dbSubTotal1(intcolloop1) += Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00")
                                    dbSubTotal2(intcolloop1) += Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00")
                                    dbGrandTotal(intcolloop1) += Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
                                    intColLoop += 1
                                    intcolloop1 += 1
                                    count += 1
                                    If intColLoop = dsReport1.Tables(0).Rows.Count Then
                                        If count <> dtUserlen Then
                                            Do While count < dtUserlen
                                                form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                                count += 1
                                                intcolloop1 += 1
                                            Loop
                                        End If
                                        form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(Format(dbTotal, "##,##0.00") = 0.0, "&nbsp;&nbsp;", Format(dbTotal, "##,##0.00")) & "</td>"
                                        dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.##")
                                        dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.##")
                                        strtemp &= "<tr align=center valign=middle>" & form & "</tr>"

                                        If strcheck3 <> "" Then
                                            strtemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td>"
                                            For icount = 3 To dtUserColumnHdr.Rows.Count - 1
                                                If dbSubTotal2(icount) = 0.0 Then
                                                    strtemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                                                Else
                                                    strtemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbSubTotal2(icount), "##,##0.00") & "</b></td>"
                                                End If
                                            Next
                                        End If

                                        If strcheck2 <> "" Then
                                            strtemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td><td>&nbsp;&nbsp;</td>"
                                            For icount = 3 To dtUserColumnHdr.Rows.Count - 1
                                                If dbSubTotal1(icount) = 0.0 Then
                                                    strtemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                                                Else
                                                    strtemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbSubTotal1(icount), "##,##0.00") & "</b></td>"
                                                End If
                                            Next
                                        End If

                                        Exit While
                                    End If
                                ElseIf strcheck3 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars3") And dsReport1.Tables(0).Rows(intColLoop).Item("Months") <> arr(intcolloop1) Then ' Changes Done YCaption1-->Months
                                    dbTotal += Format(0.0, "##,##0.##")
                                    dbSubTotal1(intcolloop1) += Format(0.0, "##,##0.##")
                                    dbSubTotal2(intcolloop1) += Format(0.0, "##,##0.##")
                                    dbGrandTotal(intcolloop1) += Format(0.0, "##,##0.##")
                                    form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'> &nbsp;&nbsp; </td>"
                                    'intColLoop += 1
                                    intcolloop1 += 1
                                    count += 1
                                    If intColLoop = dsReport1.Tables(0).Rows.Count Then
                                        If count <> dtUserlen Then
                                            Do While count < dtUserlen
                                                form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                                count += 1
                                                'intcolloop1 += 1
                                            Loop
                                        End If

                                        form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & Format(dbTotal, "##,##0.00") & "</td></tr>"

                                        Exit While
                                    End If
                                End If
                            Loop
                            If count <> dtUserlen Then
                                Do While count < dtUserlen
                                    form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                    count += 1
                                    intcolloop1 += 1
                                Loop
                            End If
                            If tp < 0 Then
                                strtp = "(" + Format(IIf(dbTotal < 0, Convert(dbTotal), dbTotal), "##,##0.00") + ")"
                            Else
                                strtp = Format(dbTotal, "##,##0.00")
                            End If
                            form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td></tr><tr>"
                            dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                            dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                            dbTotal = 0.0
                            If intColLoop < dsReport1.Tables(0).Rows.Count Then
                                strcheck3 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars3")
                                'If strcheck2 = "" Then
                                '    intcolloop1 = 1 '-----> Changed 3 
                                'ElseIf strcheck3 = "" And strcheck2 <> "" Then
                                '    intcolloop1 = 2
                                'Else
                                intcolloop1 = 3
                                'End If
                                count = 0
                                'form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck3 & "</td>"
                            End If
                            If intColLoop = dsReport1.Tables(0).Rows.Count Then
                                If count <> dtUserlen Then
                                    Do While count < dtUserlen
                                        form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                        count += 1
                                        'intcolloop1 += 1
                                    Loop
                                End If
                                strtemp &= "<tr align=center valign=middle>" & form & "</tr>"
                                Exit While
                            End If
                            strtemp &= "<tr align=center valign=middle>" & form & "</tr>"
                            form = ""
                        Loop

                        If intColLoop < dsReport1.Tables(0).Rows.Count Then
                            strcheck2 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars2")
                            form = ""
                            intcolloop1 = 3
                        End If

                        If strcheck3 <> "" Then
                            strtemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td>"
                            For icount = 3 To dtUserColumnHdr.Rows.Count - 1
                                If dbSubTotal2(icount) = 0.0 Then
                                    strtemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                                Else
                                    If dbSubTotal2(icount) < 0 Then
                                        strtp = "(" + Format(IIf(dbSubTotal2(icount) < 0, Convert(dbSubTotal2(icount)), dbSubTotal2(icount)), "##,##0.00") + ")"
                                    Else
                                        strtp = Format(dbSubTotal2(icount), "##,##0.00")
                                    End If
                                    strtemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & strtp & "</b></td>"
                                End If
                            Next
                            For icount = 0 To dtUserColumnHdr.Rows.Count - 1
                                dbSubTotal2(icount) = 0.0
                            Next
                        End If


                        strtemp &= "</tr>"
                        If intColLoop = dsReport1.Tables(0).Rows.Count Then
                            If count <> dtUserlen Then
                                Do While count < dtUserlen
                                    form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                    count += 1
                                    'intcolloop1 += 1
                                Loop
                            End If
                            strtemp &= "<tr align=center valign=middle>" & form & "</tr>"
                            Exit While
                        End If
                    Loop
                    If intColLoop < dsReport1.Tables(0).Rows.Count Then
                        strcheck1 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars1")
                        form = ""
                        intDisplayColLoop = 1
                        strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
                        intcolloop1 = 3
                        'If strcheck2 = "" Then form = "<td align=left colspan='3' valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck1 & "</td>"
                        'If strcheck3 = "" And strcheck2 <> "" Then form = "<td align=left colspan='2' valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck1 & "</td>"
                        form = "<td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                               & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & strcheck1 & "</A></td>"
                    End If

                    If strcheck2 <> "" Then
                        strtemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td><td>&nbsp;&nbsp;</td>"
                        For icount = 3 To dtUserColumnHdr.Rows.Count - 1
                            If dbSubTotal1(icount) = 0.0 Then
                                strtemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                            Else
                                If dbSubTotal1(icount) < 0 Then
                                    strtp = "(" + Format(IIf(dbSubTotal1(icount) < 0, Convert(dbSubTotal1(icount)), dbSubTotal1(icount)), "##,##0.00") + ")"
                                Else
                                    strtp = Format(dbSubTotal1(icount), "##,##0.00")
                                End If
                                strtemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & strtp & "</b></td>"
                            End If
                        Next
                        For icount = 0 To dtUserColumnHdr.Rows.Count - 1
                            dbSubTotal1(icount) = 0.0
                        Next
                    End If

                    strtemp &= "</tr>"
                    If intColLoop = dsReport1.Tables(0).Rows.Count Then
                        If count <> dtUserlen Then
                            Do While count < dtUserlen
                                form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                count += 1
                                'intcolloop1 += 1
                            Loop
                        End If
                        strtemp &= "<tr align=center valign=middle>" & form & "</tr>"
                        Exit While
                    End If
                    'strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                End While
            End While
            'strTemp &= "<tr class='silver' align=center valign=middle>" & form & "</tr>"
            strtemp1 &= strtemp
            PutValue(intReportMode, strtemp1)
            intDisplayRowLoop += 1
            strtemp = ""
            strtemp = "<tr><td align=left valign=top class='questions Bold Small  BorderBottom BorderLeft'><b>Total</b></td>"


            If intReportMode <> 6 Then
                For icount = 1 To dtUserColumnHdr.Rows.Count - 2
                    If dbGrandTotal(icount) = 0.0 Then
                        strtemp &= "<td align=right valign=top class='questions Bold Small BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                    Else
                        strtemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbGrandTotal(icount), "##,##0.00") & "</b></td>"
                    End If

                Next
            End If
            For icount = 1 To dbGrandTotal.Length - 1
                dbSum += dbGrandTotal(icount)
            Next
            strtemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbSum, "##,##0.00") & "</b></td>"
            strtemp &= "</tr></Table>"
            PutValue(intReportMode, strtemp)
            intcolloop1 = 0

            ''Dim strcheck1, strcheck2, strcheck3, strAnchorstring As String
            ''Dim arr() As String
            ''Dim intColLoop, intRowLoop, intDisplayRowLoop, intcolInnerLoop1, intcolInnerLoop2 As Integer
            ''Dim strRowString, strLastRowString, strTemp, lasthdr, temp, strtemp1 As String
            ''Dim dr(), dRow As DataRow
            ''Dim dblDTotal1, tp, dbTotal, dbSum, dbGrandTotal(), dbSubTotal1(), dbSubTotal2() As Double
            ''ReDim arr(dtUserColumnHdr.Rows.Count + 1)
            ''ReDim dbGrandTotal(dtUserColumnHdr.Rows.Count + 1)
            ''ReDim dbSubTotal1(dtUserColumnHdr.Rows.Count + 1)
            ''ReDim dbSubTotal2(dtUserColumnHdr.Rows.Count + 1)
            ''Dim strSelCriteria As String
            ''dr = dtReport.Select("", strOrderByString)
            ''temp = "" : strtemp1 = ""
            ''dblDTotal1 = 0.0
            ''PutValue(intReportMode, "<table cellSpacing='0' cellPadding='0' border='0' width='100%'>")
            ''PutValue(intReportMode, "<tr>")
            ''PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & RepFxn.strSummary & "&nbsp;</td>")
            ''PutValue(intReportMode, "</tr>")
            ' ''If RepFxn.strShipStatus <> "" Then
            ' ''    PutValue(intReportMode, "<tr>")
            ' ''    PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & RepFxn.strShipStatus & "&nbsp;</td>")
            ' ''    PutValue(intReportMode, "</tr>")
            ' ''End If
            ''PutValue(intReportMode, "</table>")

            ' '' -- Put Column Heading ---------------------------------------------
            ''strTemp = ""
            ''intColLoop = 0
            ' ''strTemp &= "<td align='Left' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'><b>" _
            ' ''              & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</b></td>"
            ' ''arr(intColLoop) = dtUserColumnHdr.Rows(intColLoop).Item("ColumnName")
            ''For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
            ''    If intReportMode = 6 Then 'For CSV
            ''        strTemp &= IIf(intColLoop > 0, vbTab, "") _
            ''            & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
            ''    Else
            ''        'If intColLoop < 3 Then
            ''        '    strTemp &= "<td align='right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "", "BorderRight") & "'><b>" _
            ''        '            & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</b></td>"

            ''        'Else
            ''        strTemp &= "<td align='right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'><b>" _
            ''                  & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</b></td>"
            ''        'End If
            ''        arr(intColLoop) = dtUserColumnHdr.Rows(intColLoop).Item("ColumnName")
            ''    End If
            ''Next
            ''lasthdr = dtUserColumnHdr.Rows(intColLoop - 1).Item("ColumnName")
            ' ''strTemp &= "<td align='Right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'> Total </td>"
            ''If intReportMode <> 6 Then
            ''    strtemp1 = "<TABLE cellSpacing='0' cellPadding='0' border='0' width='100%'>" _
            ''        & "<tr class='Silver' align=center valign=middle>" & strTemp & "</tr>"
            ''End If
            ''Dim str1 As String
            ''Dim dtUserlen As Integer
            ''intColLoop = 0 : intcolInnerLoop1 = 0 : intcolInnerLoop2 = 0

            ' ''--------------------------------------------------------------------------
            ''dtUserlen = dtUserColumnHdr.Rows.Count - 4
            ''intDisplayRowLoop = 0
            ''Dim intRowLoop1, intDisplayColLoop As Integer
            ''Dim form, strtp As String
            ''strcheck1 = "" : strcheck2 = "" : strcheck3 = "" : strTemp = "" : form = ""
            ''intRowLoop = 0

            ''Dim i, intcolloop1, count As Integer
            ''Dim icount As Integer

            ''strcheck1 = dtReport.Rows(0).Item("Particulars1")
            ''strcheck2 = dtReport.Rows(0).Item("particulars2")
            ''strcheck3 = dtReport.Rows(0).Item("particulars3")

            ''intcolloop1 = 3

            ''count = 0
            ''intDisplayColLoop = 1
            ''While intColLoop < dr.Length
            ''    dRow = dr(intColLoop)

            ''    intcolloop1 = 3

            ''    count = 0
            ''    dbTotal = 0
            ''    Do While intRowLoop < dr.Length

            ''        '------------ Build Row String ----------------------------------

            ''        strRowString = ""
            ''        intRowLoop += 1
            ''        strLastRowString = strRowString
            ''    Loop
            ''    form = ""

            ''    strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
            ''    '------------------------ Print Row ---------------------------------
            ''    'If strcheck2 = "" Then form = "<td align=left colspan='3' valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck1 & "</td>"
            ''    'If strcheck3 = "" And strcheck2 <> "" Then form = "<td align=left colspan='2' valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck1 & "</td>"
            ''    form = "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
            ''           & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
            ''           & strcheck1 & "</td>"

            ''    'form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck2 & "</td>"
            ''    'form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck3 & "</td>"

            ''    While (intColLoop < dtReport.Rows.Count And strcheck1 = dtReport.Rows(intColLoop).Item("Particulars1"))
            ''        Do While strcheck1 = dtReport.Rows(intColLoop).Item("Particulars1")
            ''            dRow = dr(intColLoop)
            ''            strcheck2 = dtReport.Rows(intColLoop).Item("particulars2")
            ''            'If form = "" Then
            ''            '    'form = "<td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td>"
            ''            'Else
            ''            'End If
            ''            ' If strcheck2 <> "" Then
            ''            intDisplayColLoop = 2
            ''            strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
            ''            If form = "" Then
            ''                '    form = "<td>&nbsp;&nbsp;</td>"
            ''                'Else
            ''                form &= "<td>&nbsp;&nbsp;</td><td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
            ''                  & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
            ''                    & strcheck2 & "</td>"
            ''            Else
            ''                form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
            ''                   & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
            ''                    & strcheck2 & "</td>"
            ''            End If
            ''            ' End If
            ''            Do While strcheck2 = dtReport.Rows(intColLoop).Item("Particulars2") And (intColLoop < dtReport.Rows.Count) And strcheck1 = dtReport.Rows(intColLoop).Item("Particulars1")
            ''                strcheck3 = dtReport.Rows(intColLoop).Item("particulars3")
            ''                dRow = dr(intColLoop)
            ''                'If strcheck3 = "" And strcheck2 <> "" Then
            ''                intDisplayColLoop = 3
            ''                strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
            ''                If form = "" Then
            ''                    form = "<td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td><td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
            ''                  & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
            ''                    & strcheck3 & "</td>"
            ''                Else
            ''                    form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
            ''                 & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
            ''                    & strcheck3 & "</td>"
            ''                End If
            ''                ' End If
            ''                Do While strcheck3 = dtReport.Rows(intColLoop).Item("Particulars3") And (intColLoop < dtReport.Rows.Count) And strcheck1 = dtReport.Rows(intColLoop).Item("Particulars1") And strcheck2 = dtReport.Rows(intColLoop).Item("Particulars2")
            ''                    If strcheck3 = dtReport.Rows(intColLoop).Item("Particulars3") And dtReport.Rows(intColLoop).Item("Months") = arr(intcolloop1) Then
            ''                        dRow = dr(intColLoop)
            ''                        tp = Format(Val(dtReport.Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
            ''                        dbTotal += Format(Val(dtReport.Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
            ''                        If tp < 0 Then
            ''                            strtp = "(" + Format(IIf(tp < 0, Convert(tp), tp), "##,##0.00") + ")"
            ''                        Else
            ''                            strtp = Format(tp, "##,##0.00")
            ''                        End If

            ''                        form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
            ''                        dbSubTotal1(intcolloop1) += Format(Val(dtReport.Rows(intColLoop).Item("Value")), "##,##0.00")
            ''                        dbSubTotal2(intcolloop1) += Format(Val(dtReport.Rows(intColLoop).Item("Value")), "##,##0.00")
            ''                        dbGrandTotal(intcolloop1) += Format(Val(dtReport.Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
            ''                        intColLoop += 1
            ''                        intcolloop1 += 1
            ''                        count += 1
            ''                        If intColLoop = dtReport.Rows.Count Then
            ''                            If count <> dtUserlen Then
            ''                                Do While count < dtUserlen
            ''                                    form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
            ''                                    count += 1
            ''                                    intcolloop1 += 1
            ''                                Loop
            ''                            End If
            ''                            form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(Format(dbTotal, "##,##0.00") = 0.0, "&nbsp;&nbsp;", Format(dbTotal, "##,##0.00")) & "</td>"
            ''                            dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.##")
            ''                            dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.##")
            ''                            strTemp &= "<tr align=center valign=middle>" & form & "</tr>"

            ''                            If strcheck3 <> "" Then
            ''                                strTemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td>"
            ''                                For icount = 3 To dtUserColumnHdr.Rows.Count - 1
            ''                                    If dbSubTotal2(icount) = 0.0 Then
            ''                                        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
            ''                                    Else
            ''                                        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbSubTotal2(icount), "##,##0.00") & "</b></td>"
            ''                                    End If
            ''                                Next
            ''                            End If

            ''                            If strcheck2 <> "" Then
            ''                                strTemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td><td>&nbsp;&nbsp;</td>"
            ''                                For icount = 3 To dtUserColumnHdr.Rows.Count - 1
            ''                                    If dbSubTotal1(icount) = 0.0 Then
            ''                                        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
            ''                                    Else
            ''                                        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbSubTotal1(icount), "##,##0.00") & "</b></td>"
            ''                                    End If
            ''                                Next
            ''                            End If

            ''                            Exit While
            ''                        End If
            ''                    ElseIf strcheck3 = dtReport.Rows(intColLoop).Item("Particulars3") And dtReport.Rows(intColLoop).Item("Months") <> arr(intcolloop1) Then ' Changes Done YCaption1-->Months
            ''                        dbTotal += Format(0.0, "##,##0.##")
            ''                        dbSubTotal1(intcolloop1) += Format(0.0, "##,##0.##")
            ''                        dbSubTotal2(intcolloop1) += Format(0.0, "##,##0.##")
            ''                        dbGrandTotal(intcolloop1) += Format(0.0, "##,##0.##")
            ''                        form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'> &nbsp;&nbsp; </td>"
            ''                        'intColLoop += 1
            ''                        intcolloop1 += 1
            ''                        count += 1
            ''                        If intColLoop = dtReport.Rows.Count Then
            ''                            If count <> dtUserlen Then
            ''                                Do While count < dtUserlen
            ''                                    form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
            ''                                    count += 1
            ''                                    'intcolloop1 += 1
            ''                                Loop
            ''                            End If

            ''                            form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & Format(dbTotal, "##,##0.00") & "</td></tr>"

            ''                            Exit While
            ''                        End If
            ''                    End If
            ''                Loop
            ''                If count <> dtUserlen Then
            ''                    Do While count < dtUserlen
            ''                        form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
            ''                        count += 1
            ''                        intcolloop1 += 1
            ''                    Loop
            ''                End If
            ''                If tp < 0 Then
            ''                    strtp = "(" + Format(IIf(dbTotal < 0, Convert(dbTotal), dbTotal), "##,##0.00") + ")"
            ''                Else
            ''                    strtp = Format(dbTotal, "##,##0.00")
            ''                End If
            ''                form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td></tr><tr>"
            ''                dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
            ''                dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
            ''                dbTotal = 0.0
            ''                If intColLoop < dtReport.Rows.Count Then
            ''                    strcheck3 = dtReport.Rows(intColLoop).Item("Particulars3")
            ''                    'If strcheck2 = "" Then
            ''                    '    intcolloop1 = 1 '-----> Changed 3 
            ''                    'ElseIf strcheck3 = "" And strcheck2 <> "" Then
            ''                    '    intcolloop1 = 2
            ''                    'Else
            ''                    intcolloop1 = 3
            ''                    'End If
            ''                    count = 0
            ''                    'form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck3 & "</td>"
            ''                End If
            ''                If intColLoop = dtReport.Rows.Count Then
            ''                    If count <> dtUserlen Then
            ''                        Do While count < dtUserlen
            ''                            form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
            ''                            count += 1
            ''                            'intcolloop1 += 1
            ''                        Loop
            ''                    End If
            ''                    strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
            ''                    Exit While
            ''                End If
            ''                strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
            ''                form = ""
            ''            Loop

            ''            If intColLoop < dtReport.Rows.Count Then
            ''                strcheck2 = dtReport.Rows(intColLoop).Item("Particulars2")
            ''                form = ""
            ''            End If

            ''            If strcheck3 <> "" Then
            ''                strTemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td>"
            ''                For icount = 3 To dtUserColumnHdr.Rows.Count - 1
            ''                    If dbSubTotal2(icount) = 0.0 Then
            ''                        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
            ''                    Else
            ''                        If dbSubTotal2(icount) < 0 Then
            ''                            strtp = "(" + Format(IIf(dbSubTotal2(icount) < 0, Convert(dbSubTotal2(icount)), dbSubTotal2(icount)), "##,##0.00") + ")"
            ''                        Else
            ''                            strtp = Format(dbSubTotal2(icount), "##,##0.00")
            ''                        End If
            ''                        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & strtp & "</b></td>"
            ''                    End If
            ''                Next
            ''                For icount = 0 To dtUserColumnHdr.Rows.Count - 1
            ''                    dbSubTotal2(icount) = 0.0
            ''                Next
            ''            End If


            ''            strTemp &= "</tr>"
            ''            If intColLoop = dtReport.Rows.Count Then
            ''                If count <> dtUserlen Then
            ''                    Do While count < dtUserlen
            ''                        form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
            ''                        count += 1
            ''                        'intcolloop1 += 1
            ''                    Loop
            ''                End If
            ''                strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
            ''                Exit While
            ''            End If
            ''        Loop
            ''        If intColLoop < dtReport.Rows.Count Then
            ''            strcheck1 = dtReport.Rows(intColLoop).Item("Particulars1")
            ''            form = ""
            ''            intDisplayColLoop = 1
            ''            strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
            ''            'If strcheck2 = "" Then form = "<td align=left colspan='3' valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck1 & "</td>"
            ''            'If strcheck3 = "" And strcheck2 <> "" Then form = "<td align=left colspan='2' valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck1 & "</td>"
            ''            form = "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
            ''                   & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dtReport.Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
            ''                    & strcheck1 & "</td>"
            ''        End If

            ''        If strcheck2 <> "" Then
            ''            strTemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td><td>&nbsp;&nbsp;</td>"
            ''            For icount = 3 To dtUserColumnHdr.Rows.Count - 1
            ''                If dbSubTotal1(icount) = 0.0 Then
            ''                    strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
            ''                Else
            ''                    If dbSubTotal1(icount) < 0 Then
            ''                        strtp = "(" + Format(IIf(dbSubTotal1(icount) < 0, Convert(dbSubTotal1(icount)), dbSubTotal1(icount)), "##,##0.00") + ")"
            ''                    Else
            ''                        strtp = Format(dbSubTotal1(icount), "##,##0.00")
            ''                    End If
            ''                    strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & strtp & "</b></td>"
            ''                End If
            ''            Next
            ''            For icount = 0 To dtUserColumnHdr.Rows.Count - 1
            ''                dbSubTotal1(icount) = 0.0
            ''            Next
            ''        End If

            ''        strTemp &= "</tr>"
            ''        If intColLoop = dtReport.Rows.Count Then
            ''            If count <> dtUserlen Then
            ''                Do While count < dtUserlen
            ''                    form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
            ''                    count += 1
            ''                    'intcolloop1 += 1
            ''                Loop
            ''            End If
            ''            strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
            ''            Exit While
            ''        End If
            ''        'strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
            ''    End While
            ''End While
            ' ''strTemp &= "<tr class='silver' align=center valign=middle>" & form & "</tr>"
            ''strtemp1 &= strTemp
            ''PutValue(intReportMode, strtemp1)
            ''intDisplayRowLoop += 1
            ''strTemp = ""
            ''strTemp = "<tr><td align=left valign=top class='questions Bold Small  BorderBottom BorderLeft'><b>Total</b></td>"


            ''If intReportMode <> 6 Then
            ''    For icount = 1 To dtUserColumnHdr.Rows.Count - 2
            ''        If dbGrandTotal(icount) = 0.0 Then
            ''            strTemp &= "<td align=right valign=top class='questions Bold Small BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
            ''        Else
            ''            strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbGrandTotal(icount), "##,##0.00") & "</b></td>"
            ''        End If

            ''    Next
            ''End If
            ''For icount = 1 To dbGrandTotal.Length - 1
            ''    dbSum += dbGrandTotal(icount)
            ''Next
            ''strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbSum, "##,##0.00") & "</b></td>"
            ''strTemp &= "</tr></Table>"
            ''PutValue(intReportMode, strTemp)
            ''intcolloop1 = 0
        End Sub
        Public Sub FormatOrderDrillDownReport1(ByVal intReportMode As Integer)
            Dim strcheck1, strcheck2, strcheck3, strAnchorstring As String
            Dim arr() As String
            Dim intColLoop, intRowLoop, intDisplayRowLoop, intcolInnerLoop1, intcolInnerLoop2 As Integer
            Dim strRowString, strLastRowString, strTemp, lasthdr, temp, strtemp1 As String
            Dim dr(), dRow As DataRow
            Dim dblDTotal1, tp, dbTotal, dbSum, dbGrandTotal(), dbSubTotal1(), dbSubTotal2() As Double
            ReDim arr(dtUserColumnHdr.Rows.Count + 1)
            ReDim dbGrandTotal(dtUserColumnHdr.Rows.Count + 1)
            ReDim dbSubTotal1(dtUserColumnHdr.Rows.Count + 1)
            ReDim dbSubTotal2(dtUserColumnHdr.Rows.Count + 1)
            'Dim strSelCriteria As String
            'dr = dsReport1.Tables(0).Select("", strOrderByString)
            dr = dsReport1.Tables(0).Select()
            temp = "" : strtemp1 = ""
            dblDTotal1 = 0.0



            PutValue(intReportMode, "<table cellSpacing='0' cellPadding='0' border='0' width='100%'>")
            PutValue(intReportMode, "<tr>")
            If RepFxn.strSummary = "" Then
                PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & Replace(SummarySel, "|", ",") & "&nbsp;</td>")
            Else
                PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & RepFxn.strSummary & "&nbsp;</td>")
            End If
            PutValue(intReportMode, "</tr>")
            PutValue(intReportMode, "<tr>")
            If RepFxn.strShipStatus = "" Then
                PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & Replace(ShipSel, "|", " ") & "&nbsp;</td>")
            Else
                PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & RepFxn.strShipStatus & "&nbsp;</td>")

            End If
            PutValue(intReportMode, "</tr>")
            PutValue(intReportMode, "</table>")

            ' -- Put Column Heading ---------------------------------------------
            strTemp = ""
            intColLoop = 0
            'strTemp &= "<td align='Left' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'><b>" _
            '              & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</b></td>"
            'arr(intColLoop) = dtUserColumnHdr.Rows(intColLoop).Item("ColumnName")
            For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                If intReportMode = 6 Then 'For CSV
                    strTemp &= IIf(intColLoop > 0, vbTab, "") _
                        & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                Else
                    'If intColLoop < 3 Then
                    '    strTemp &= "<td align='right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "", "BorderRight") & "'><b>" _
                    '            & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</b></td>"

                    'Else
                    strTemp &= "<td align='right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dsReport1.Tables(0).Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'><b>" _
                              & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</b></td>"
                    'End If
                    arr(intColLoop) = dtUserColumnHdr.Rows(intColLoop).Item("ColumnName")
                End If
            Next
            lasthdr = dtUserColumnHdr.Rows(intColLoop - 1).Item("ColumnName")
            'strTemp &= "<td align='Right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'> Total </td>"
            If intReportMode <> 6 Then
                strtemp1 = "<TABLE cellSpacing='0' cellPadding='0' border='0' width='100%'>" _
                    & "<tr class='Silver' align=center valign=middle>" & strTemp & "</tr>"
            End If
            Dim str1 As String
            Dim dtUserlen As Integer
            intColLoop = 0 : intcolInnerLoop1 = 0 : intcolInnerLoop2 = 0

            '--------------------------------------------------------------------------
            dtUserlen = dtUserColumnHdr.Rows.Count - 4
            intDisplayRowLoop = 0
            Dim intRowLoop1, intDisplayColLoop As Integer
            Dim form, strtp As String
            strcheck1 = "" : strcheck2 = "" : strcheck3 = "" : strTemp = "" : form = "" : strtp = ""
            intRowLoop = 0

            Dim i, intcolloop1, count As Integer
            Dim icount As Integer

            strcheck1 = dsReport1.Tables(0).Rows(0).Item("Particulars1")
            strcheck2 = dsReport1.Tables(0).Rows(0).Item("particulars2")
            strcheck3 = dsReport1.Tables(0).Rows(0).Item("particulars3")

            intcolloop1 = 3

            count = 0
            intDisplayColLoop = 1
            While intColLoop < dr.Length
                dRow = dr(intColLoop)

                intcolloop1 = 3

                count = 0
                dbTotal = 0
                Do While intRowLoop < dr.Length

                    '------------ Build Row String ----------------------------------

                    strRowString = ""
                    intRowLoop += 1
                    strLastRowString = strRowString
                Loop
                form = ""

                strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
                '------------------------ Print Row ---------------------------------
                'If strcheck2 = "" Then form = "<td align=left colspan='3' valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck1 & "</td>"
                'If strcheck3 = "" And strcheck2 <> "" Then form = "<td align=left colspan='2' valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck1 & "</td>"
                form = "<td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                       & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                       & strcheck1 & "</a></td>"

                'form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck2 & "</td>"
                'form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck3 & "</td>"

                While (intColLoop < dsReport1.Tables(0).Rows.Count And strcheck1 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars1"))
                    Do While strcheck1 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars1")
                        dRow = dr(intColLoop)
                        strcheck2 = dsReport1.Tables(0).Rows(intColLoop).Item("particulars2")
                        'If form = "" Then
                        '    'form = "<td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td>"
                        'Else
                        'End If
                        ' If strcheck2 <> "" Then
                        intDisplayColLoop = 2
                        strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
                        If form = "" Then
                            '    form = "<td>&nbsp;&nbsp;</td>"
                            'Else
                            form &= "<td>&nbsp;&nbsp;</td><td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                              & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & strcheck2 & "</a></td>"
                        Else
                            form &= "<td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                               & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & strcheck2 & "</a></td>"
                        End If
                        ' End If
                        Do While strcheck2 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars2") And (intColLoop < dsReport1.Tables(0).Rows.Count) And strcheck1 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars1")
                            strcheck3 = dsReport1.Tables(0).Rows(intColLoop).Item("particulars3")
                            dRow = dr(intColLoop)
                            'If strcheck3 = "" And strcheck2 <> "" Then
                            intDisplayColLoop = 3
                            strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
                            If form = "" Then
                                form = "<td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td><td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                              & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & strcheck3 & "</a></td>"
                            Else
                                form &= "<td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                             & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & strcheck3 & "</a></td>"
                            End If
                            ' End If
                            Do While strcheck3 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars3") And (intColLoop < dsReport1.Tables(0).Rows.Count) And strcheck1 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars1") And strcheck2 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars2")
                                If strcheck3 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars3") Then 'And dsReport1.Tables(0).Rows(intColLoop).Item("Months") = arr(intcolloop1) Then
                                    dRow = dr(intColLoop)
                                    tp += Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
                                    'dbTotal += Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
                                    If tp < 0 Then
                                        strtp = "(" + Format(IIf(tp < 0, Convert(tp), tp), "##,##0.00") + ")"
                                    Else
                                        strtp = Format(tp, "##,##0.00")
                                    End If

                                    'form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                                    'dbSubTotal1(intcolloop1) += Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00")
                                    'dbSubTotal2(intcolloop1) += Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00")
                                    'dbGrandTotal(intcolloop1) += Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
                                    intColLoop += 1
                                    'intcolloop1 += 1
                                    'count += 1
                                    If intColLoop = dsReport1.Tables(0).Rows.Count Then
                                        If strcheck3 <> "" Then
                                            i = 0
                                            While i < dtUserlen
                                                If Replace(dsReport1.Tables(1).Rows(0).Item("date1"), "-", " ") = arr(intcolloop1) Then
                                                    form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                                                    dbTotal += Format(tp, "##,##0.00")
                                                    dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                                                    dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                                                    dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                                                Else
                                                    form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                                End If
                                                i += 1
                                                intcolloop1 += 1
                                            End While

                                            If dbTotal < 0 Then
                                                strtp = "(" + Format(IIf(dbTotal < 0, Convert(dbTotal), dbTotal), "##,##0.00") + ")"
                                            Else
                                                strtp = Format(dbTotal, "##,##0.00")
                                            End If
                                            form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                                            strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                                            dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                                            dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                                            'dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                                            form = ""
                                            tp = 0.0
                                            intcolloop1 = 3
                                            dbTotal = 0.0
                                        End If
                                        Exit Do
                                    End If




                                    '    If count <> dtUserlen Then
                                    '        Do While count < dtUserlen
                                    '            form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                    '            count += 1
                                    '            intcolloop1 += 1
                                    '        Loop
                                    '    End If
                                    '    form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(Format(dbTotal, "##,##0.00") = 0.0, "&nbsp;&nbsp;", Format(dbTotal, "##,##0.00")) & "</td>"
                                    '    dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.##")
                                    '    dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.##")
                                    '    strTemp &= "<tr align=center valign=middle>" & form & "</tr>"

                                    '    If strcheck3 <> "" Then
                                    '        strTemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td>"
                                    '        For icount = 3 To dtUserColumnHdr.Rows.Count - 1
                                    '            If dbSubTotal2(icount) = 0.0 Then
                                    '                strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                                    '            Else
                                    '                strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbSubTotal2(icount), "##,##0.00") & "</b></td>"
                                    '            End If
                                    '        Next
                                    '    End If

                                    '    If strcheck2 <> "" Then
                                    '        strTemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td><td>&nbsp;&nbsp;</td>"
                                    '        For icount = 3 To dtUserColumnHdr.Rows.Count - 1
                                    '            If dbSubTotal1(icount) = 0.0 Then
                                    '                strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                                    '            Else
                                    '                strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbSubTotal1(icount), "##,##0.00") & "</b></td>"
                                    '            End If
                                    '        Next
                                    '    End If

                                    '    Exit While
                                    'End If
                                    'ElseIf strcheck3 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars3") te 'And dsReport1.Tables(0).Rows(intColLoop).Item("Months") <> arr(intcolloop1) Then ' Changes Done YCaption1-->Months
                                    '    dbTotal += Format(0.0, "##,##0.##")
                                    '    dbSubTotal1(intcolloop1) += Format(0.0, "##,##0.##")
                                    '    dbSubTotal2(intcolloop1) += Format(0.0, "##,##0.##")
                                    '    dbGrandTotal(intcolloop1) += Format(0.0, "##,##0.##")
                                    '    form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'> &nbsp;&nbsp; </td>"
                                    '    'intColLoop += 1
                                    '    intcolloop1 += 1
                                    '    count += 1
                                    '    If intColLoop = dtReport.Rows.Count Then
                                    '        If count <> dtUserlen Then
                                    '            Do While count < dtUserlen
                                    '                form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                    '                count += 1
                                    '                'intcolloop1 += 1
                                    '            Loop
                                    '        End If

                                    '        form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & Format(dbTotal, "##,##0.00") & "</td></tr>"

                                    '        Exit While
                                    '    End If
                                End If
                                If intColLoop = dsReport1.Tables(0).Rows.Count Then Exit Do
                            Loop
                            'If count <> dtUserlen Then
                            '    Do While count < dtUserlen
                            '        form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                            '        count += 1
                            '        intcolloop1 += 1
                            '    Loop
                            'End If
                            'If tp < 0 Then
                            '    strtp = "(" + Format(IIf(dbTotal < 0, Convert(dbTotal), dbTotal), "##,##0.00") + ")"
                            'Else
                            '    strtp = Format(dbTotal, "##,##0.00")
                            'End If
                            'form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td></tr><tr>"
                            'dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                            'dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                            'dbTotal = 0.0
                            If intColLoop < dsReport1.Tables(0).Rows.Count Then
                                strcheck3 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars3")
                                If dsReport1.Tables(0).Rows(intColLoop).Item("Particulars3") <> "" Then
                                    i = 0
                                    While i < dtUserlen
                                        If Replace(dsReport1.Tables(1).Rows(0).Item("date1"), "-", " ") = arr(intcolloop1) Then
                                            form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                                            dbTotal += Format(tp, "##,##0.00")
                                            dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                                            dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                                            dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                                        Else
                                            form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                        End If
                                        i += 1
                                        intcolloop1 += 1
                                    End While

                                    If dbTotal < 0 Then
                                        strtp = "(" + Format(IIf(dbTotal < 0, Convert(dbTotal), dbTotal), "##,##0.00") + ")"
                                    Else
                                        strtp = Format(dbTotal, "##,##0.00")
                                    End If
                                    form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                                    strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                                    dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                                    dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                                    'dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                                    form = ""
                                    tp = 0.0
                                    intcolloop1 = 3
                                    dbTotal = 0.0
                                End If
                                'If strcheck2 = "" Then
                                '    intcolloop1 = 1 '-----> Changed 3 
                                'ElseIf strcheck3 = "" And strcheck2 <> "" Then
                                '    intcolloop1 = 2
                                'Else
                                'intcolloop1 = 3
                                'End If
                                count = 0

                                'form &= "<td align=left valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck3 & "</td>"
                            Else
                                Exit Do
                            End If
                            'If intColLoop = dsReport1.Tables(0).Rows.Count Then
                            '    If count <> dtUserlen Then
                            '        Do While count < dtUserlen
                            '            form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                            '            count += 1
                            '            'intcolloop1 += 1
                            '        Loop
                            '    End If
                            '    strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                            '    Exit While
                            'End If
                            'strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                            'form = ""
                        Loop

                        If intColLoop < dsReport1.Tables(0).Rows.Count Then
                            strcheck2 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars2")
                            'form = ""
                        End If

                        If strcheck3 <> "" Then
                            'i = 0
                            'While i < dtUserlen
                            '    If dsReport1.Tables(1).Rows(0).Item("date1") = arr(intcolloop1) Then
                            '        form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                            '        dbTotal += Format(tp, "##,##0.00")
                            '        dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                            '        dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                            '        dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                            '    Else
                            '        form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                            '    End If
                            '    i += 1
                            '    intcolloop1 += 1
                            'End While

                            'If dbTotal < 0 Then
                            '    strtp = "(" + Format(IIf(dbTotal < 0, Convert(dbTotal), dbTotal), "##,##0.00") + ")"
                            'Else
                            '    strtp = Format(dbTotal, "##,##0.00")
                            'End If
                            'form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                            'strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                            'dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                            'dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                            'dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                            'form = ""
                            'tp = 0.0
                            'intcolloop1 = 3
                            strTemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td>"
                            'If dsReport1.Tables(0).Rows(intColLoop).Item("Particulars2") <> "" And strcheck3 = "" Then
                            '    While intcolloop1 < dtUserlen
                            '        If dsReport1.Tables(1).Rows(0).Item("date1") = arr(intcolloop1) Then
                            '            form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                            '        Else
                            '            form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td></tr><tr>"
                            '        End If
                            '    End While
                            '    dbTotal += Format(tp, "##,##0.00")
                            '    dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                            '    dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                            '    dbGrandTotal(intcolloop1) += Format(Val(dsReport1.Tables(0).Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
                            'End If
                            For icount = 3 To dtUserColumnHdr.Rows.Count - 1
                                If dbSubTotal2(icount) = 0.0 Then
                                    strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                                Else
                                    If dbSubTotal2(icount) < 0 Then
                                        strtp = "(" + Format(IIf(dbSubTotal2(icount) < 0, Convert(dbSubTotal2(icount)), dbSubTotal2(icount)), "##,##0.00") + ")"
                                    Else
                                        strtp = Format(dbSubTotal2(icount), "##,##0.00")
                                    End If
                                    strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & strtp & "</b></td>"
                                End If
                            Next
                            For icount = 0 To dtUserColumnHdr.Rows.Count - 1
                                dbSubTotal2(icount) = 0.0
                            Next
                            If intColLoop = dsReport1.Tables(0).Rows.Count Then Exit Do
                        ElseIf strcheck2 <> "" And strcheck3 = "" Then
                            i = 0
                            While i < dtUserlen
                                If Replace(dsReport1.Tables(1).Rows(0).Item("date1"), "-", " ") = arr(intcolloop1) Then
                                    form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                                    dbTotal += Format(tp, "##,##0.00")
                                    dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                                    dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                                    dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                                Else
                                    form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                End If
                                i += 1
                                intcolloop1 += 1
                            End While

                            If dbTotal < 0 Then
                                strtp = "(" + Format(IIf(dbTotal < 0, Convert(dbTotal), dbTotal), "##,##0.00") + ")"
                            Else
                                strtp = Format(dbTotal, "##,##0.00")
                            End If
                            form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                            strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                            dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                            dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                            'dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                            form = ""
                            tp = 0.0
                            intcolloop1 = 3
                            'For icount = 3 To dtUserColumnHdr.Rows.Count - 1
                            '    If dbSubTotal2(icount) = 0.0 Then
                            '        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                            '    Else
                            '        If dbSubTotal2(icount) < 0 Then
                            '            strtp = "(" + Format(IIf(dbSubTotal2(icount) < 0, Convert(dbSubTotal2(icount)), dbSubTotal2(icount)), "##,##0.00") + ")"
                            '        Else
                            '            strtp = Format(dbSubTotal2(icount), "##,##0.00")
                            '        End If
                            '        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & strtp & "</b></td>"
                            '    End If
                            'Next
                            'For icount = 0 To dtUserColumnHdr.Rows.Count - 1
                            '    dbSubTotal2(icount) = 0.0
                            'Next
                            'dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                            'dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")

                            dbTotal = 0.0
                            If intColLoop = dsReport1.Tables(0).Rows.Count Then Exit Do
                        Else
                            Exit Do
                        End If


                        'strTemp &= "</tr>"
                        'If intColLoop = dsReport1.Tables(0).Rows.Count Then
                        '    If count <> dtUserlen Then
                        '        Do While count < dtUserlen
                        '            form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                        '            count += 1
                        '            'intcolloop1 += 1
                        '        Loop
                        '    End If
                        '    strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                        '    Exit While
                        'End If
                    Loop
                    If intColLoop < dsReport1.Tables(0).Rows.Count Then
                        strcheck1 = dsReport1.Tables(0).Rows(intColLoop).Item("Particulars1")
                        'ElseIf strcheck2 = "" And strcheck3 = "" Then
                        '    i = 0
                        '    While i < dtUserlen
                        '        If dsReport1.Tables(1).Rows(0).Item("date1") = arr(intcolloop1) Then
                        '            form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                        '            dbTotal += Format(tp, "##,##0.00")
                        '            dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                        '        Else
                        '            form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                        '        End If
                        '        i += 1
                        '        intcolloop1 += 1
                        '    End While

                        '    If dbTotal < 0 Then
                        '        strtp = "(" + Format(IIf(dbTotal < 0, Convert(dbTotal), dbTotal), "##,##0.00") + ")"
                        '    Else
                        '        strtp = Format(dbTotal, "##,##0.00")
                        '    End If
                        '    form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                        '    strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                        '    dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                        '    dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                        '    'dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                        '    tp = 0.0
                        '    intcolloop1 = 3
                        '    dbTotal = 0.0
                        '    'Exit While
                        If intColLoop = dsReport1.Tables(0).Rows.Count Then Exit While
                    End If


                    If strcheck2 <> "" Then
                        strTemp &= "<tr align=center valign=middle><td>&nbsp;&nbsp;</td><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>Total</td><td>&nbsp;&nbsp;</td>"
                        For icount = 3 To dtUserColumnHdr.Rows.Count - 1
                            If dbSubTotal1(icount) = 0.0 Then
                                strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                            Else
                                If dbSubTotal1(icount) < 0 Then
                                    strtp = "(" + Format(IIf(dbSubTotal1(icount) < 0, Convert(dbSubTotal1(icount)), dbSubTotal1(icount)), "##,##0.00") + ")"
                                Else
                                    strtp = Format(dbSubTotal1(icount), "##,##0.00")
                                End If
                                strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & strtp & "</b></td>"
                            End If
                        Next
                        For icount = 0 To dtUserColumnHdr.Rows.Count - 1
                            dbSubTotal1(icount) = 0.0
                        Next
                    ElseIf strcheck1 <> "" And strcheck2 = "" Then
                        i = 0
                        While i < dtUserlen
                            If dsReport1.Tables(1).Rows(0).Item("date1") = arr(intcolloop1) Then
                                form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                                dbTotal += Format(tp, "##,##0.00")
                                dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                            Else
                                form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                            End If
                            i += 1
                            intcolloop1 += 1
                        End While

                        If dbTotal < 0 Then
                            strtp = "(" + Format(IIf(dbTotal < 0, Convert(dbTotal), dbTotal), "##,##0.00") + ")"
                        Else
                            strtp = Format(dbTotal, "##,##0.00")
                        End If
                        form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & IIf(strtp = 0.0, "&nbsp;&nbsp;", strtp) & "</td>"
                        strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                        dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                        dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                        'dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                        tp = 0.0
                        intcolloop1 = 3
                        dbTotal = 0.0
                        Exit While
                    ElseIf intColLoop = dsReport1.Tables(0).Rows.Count Then
                        Exit While
                        dbSubTotal2(intcolloop1) += Format(dbTotal, "##,##0.00")
                        dbSubTotal1(intcolloop1) += Format(dbTotal, "##,##0.00")
                        dbGrandTotal(intcolloop1) += Format(dbTotal, "##,##0.00")
                        dbTotal = 0.0
                    End If
                    If intColLoop < dsReport1.Tables(0).Rows.Count Then
                        form = ""
                        intDisplayColLoop = 1
                        strAnchorstring = GetAnchorString(dRow, intDisplayColLoop)
                        form = "<td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" _
                               & IIf(intReportMode > 0, "", "<A class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "ORDERDrill" & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue1") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue2") & Chr(34) & ", " & Chr(34) & dsReport1.Tables(0).Rows(intColLoop).Item("XValue3") & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & intDisplayColLoop & ")'>") _
                                & strcheck1 & "</a></td>"
                    End If
                    'strTemp &= "</tr>"
                    If intColLoop = dsReport1.Tables(0).Rows.Count Then
                        'If count <> dtUserlen Then
                        '    Do While count < dtUserlen
                        '        form &= "<td align=right valign=top'" & "' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                        '        count += 1
                        '        'intcolloop1 += 1
                        '    Loop
                        'End If
                        'strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                        Exit While
                    End If
                    'strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                End While
                If intColLoop = dsReport1.Tables(0).Rows.Count Then Exit While
            End While
            'strTemp &= "<tr class='silver' align=center valign=middle>" & form & "</tr>"
            strtemp1 &= strTemp
            PutValue(intReportMode, strtemp1)
            intDisplayRowLoop += 1
            strTemp = ""
            strTemp = "<tr><td align=left valign=top class='questions Bold Small  BorderBottom BorderLeft'><b>Total</b></td>"


            If intReportMode <> 6 Then
                For icount = 1 To dtUserColumnHdr.Rows.Count - 2
                    If dbGrandTotal(icount) = 0.0 Then
                        strTemp &= "<td align=right valign=top class='questions Bold Small BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                    Else
                        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbGrandTotal(icount), "##,##0.00") & "</b></td>"
                    End If

                Next
            End If
            For icount = 1 To dbGrandTotal.Length - 1
                dbSum += dbGrandTotal(icount)
            Next
            strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbSum, "##,##0.00") & "</b></td>"
            strTemp &= "</tr></Table>"
            PutValue(intReportMode, strTemp)
            intcolloop1 = 0
        End Sub

#Region " Query for Order Analysis Summary Drill Down"
        Public Sub OrderSelUpdate()
            Dim i(2) As Integer
            i(0) = Val(arrParamString(26))
            i(1) = Val(arrParamString(27))
            i(2) = Val(arrParamString(28))
            If intColCount = 1 Then
                OrderSelectionNew(i(0), strXValue1)
            ElseIf intColCount = 2 Then
                OrderSelectionNew(i(0), strXValue1)
                OrderSelectionNew(i(1), strXValue2)
            ElseIf intColCount = 3 Then
                OrderSelectionNew(i(0), strXValue1)
                OrderSelectionNew(i(1), strXValue2)
                OrderSelectionNew(i(2), strXValue3)
            End If
        End Sub
        Public Function OrderSummaryDrillDown() As DataSet
            Dim strJoinOn, strSql, strQuery, strCaption, strDateValue1, strDateValue2, strSql1, strShipStatus, strQry, Summary As String
            strSql = "" : strQuery = "" : strQry = "" : strJoinOn = "" : strSql1 = "" : strDateValue1 = "" : strShipStatus = ""
            strReportName = "Order Analysis Summary ( Drill Down ) -"

            '-------------------------------------------------------
            '==========================================================================

            Dim colXValue As Collection
            Dim strXCaption(2), strXValue(2), strXValueIdx(2), strXIDs(2), strSelCriteria(4) As String


            ' Check for duplicacy
            If Val(arrParamString(28)) = Val(arrParamString(27)) Then arrParamString(28) = 0
            If Val(arrParamString(27)) = Val(arrParamString(26)) Then arrParamString(27) = 0

            ' Shift None Value
            strXValueIdx(2) = Val(arrParamString(28))
            strXValueIdx(1) = Val(arrParamString(27))
            strXValueIdx(0) = Val(arrParamString(26))

            If Val(strXValueIdx(0)) = Val(strXValueIdx(1)) Then
                strXValueIdx(1) = 0
            ElseIf Val(strXValueIdx(0)) = Val(strXValueIdx(2)) Then
                strXValueIdx(2) = 0
            ElseIf Val(strXValueIdx(1)) = Val(strXValueIdx(2)) And Val(strXValueIdx(1)) <> Val(strXValueIdx(0)) Then
                strXValueIdx(1) = strXValueIdx(2)
                strXValueIdx(2) = 0
            End If

            If Val(strXValueIdx(1)) <= 0 And Val(strXValueIdx(2)) > 0 Then
                strXValueIdx(1) = Val(strXValueIdx(2))
                strXValueIdx(2) = 0
            End If
            ' Work on XValue 1
            colXValue = RepFxn.OrderSelectionSummary(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
            strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
            strXValue(0) = Trim(colXValue.Item("XValue"))
            strXIDs(0) = Trim(colXValue.Item("strID"))
            strJoinOn &= Trim(colXValue.Item("JoinON")) & " "

            ' Work on XValue 2
            colXValue = RepFxn.OrderSelectionSummary(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
            strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
            strXValue(1) = Trim(colXValue.Item("XValue"))
            strXIDs(1) = Trim(colXValue.Item("strID"))
            strJoinOn &= Trim(colXValue.Item("JoinON")) & " "

            ' Work on XValue 3
            colXValue = RepFxn.OrderSelectionSummary(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
            strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
            strXValue(2) = Trim(colXValue.Item("XValue"))
            strXIDs(2) = Trim(colXValue.Item("strID"))
            strJoinOn &= Trim(colXValue.Item("JoinON")) & " "
            strCaption = strXCaption(0) + IIf(strXCaption(1) <> "", "," + strXCaption(1), "") + IIf(strXCaption(2) <> "", "," + strXCaption(2), "")
            '======================================================================

            'strDateValue1 = "((DatePart(yy,'" & arrParamString(23) & "') * 100) + DatePart(mm,'" & arrParamString(23) & "'))"
            strDateValue2 = "((DatePart(yy,'" & arrParamString(24) & "') * 100) + DatePart(mm,'" & arrParamString(24) & "'))"

            '-------------------------------------------------------

            'strDateValue1 = "((DatePart(yy," & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(23), intDtFormat) & ") * 100) + DatePart(mm," & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & "))"
            'strDateValue2 = "((DatePart(yy," & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(24), intDtFormat) & ") * 100) + DatePart(mm," & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & "))"
            Summary = " Summary On: " + strCaption

            ' -- Selection Criteria --------------------------------------------
            ' Customer; Buyer; Department; Customer Country
            If Trim(arrParamString(81)) <> "" Then strSql &= " And POHdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            If Trim(arrParamString(83)) <> "" Then strSql &= " And POHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            If Trim(arrParamString(84)) <> "" Then strSql &= " And POHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            If Trim(arrParamString(85)) <> "" Then strSql &= " And POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

            ' Vendor; Vendor Contact; Vendor Country
            If Trim(arrParamString(82)) <> "" Then strSql &= " And POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(86)) <> "" Then strSql &= " And POHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
            If Trim(arrParamString(87)) <> "" Then strSql &= " And POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "

            ' Product Category
            If Trim(arrParamString(88)) <> "" Then strSql &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & " ) "

            ' Product
            If Trim(arrParamString(89)) <> "" Then strSql &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                "   And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & " ) "

            ' Team; MR; QR; LR; QPA
            If Trim(arrParamString(90)) <> "" Then strSql &= " And POHdr.TeamID  " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")")
            If Trim(arrParamString(91)) <> "" Then strSql &= " And POHdr.MRTeam " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")")
            If Trim(arrParamString(92)) <> "" Then strSql &= " And POHdr.QRID " & IIf(InStr(Trim(LCase(arrParamString(92))), "null") > 0, " is null ", "in(" & Trim(arrParamString(92)) & ")")
            If Trim(arrParamString(93)) <> "" Then strSql &= " And POHdr.LRID " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")")
            If Trim(arrParamString(94)) <> "" Then strSql &= " And POHdr.QPAID " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")")

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            If Trim(arrParamString(95)) <> "" Then strSql &= " And POHdr.SeasonID  " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")")
            If Trim(arrParamString(96)) <> "" Then strSql &= " And POHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")")
            If Trim(arrParamString(97)) <> "" Then strSql &= " And POHdr.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")")
            If Trim(arrParamString(98)) <> "" Then strSql &= " And POHdr.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(98))), "null") > 0, " is null ", "in(" & Trim(arrParamString(98)) & ")")
            If Trim(arrParamString(99)) <> "" Then strSql &= " And POHdr.ShipmentTerms " & IIf(InStr(Trim(LCase(arrParamString(99))), "null") > 0, " is null ", "in(" & Trim(arrParamString(99)) & ")")

            ' Ship Via
            If Trim(arrParamString(100)) <> "" Then strSql &= " And POItemHdr.ShipModeID  " & IIf(InStr(Trim(LCase(arrParamString(100))), "null") > 0, " is null ", "in(" & Trim(arrParamString(100)) & ")")
            If Trim(arrParamString(101)) <> "" Then strSql &= " And POItemHdr.PortOfLoadingID  " & IIf(InStr(Trim(LCase(arrParamString(101))), "null") > 0, " is null ", "in(" & Trim(arrParamString(101)) & ")")
            If Trim(arrParamString(102)) <> "" Then strSql &= " And POItemHdr.PortOfDischargeID  " & IIf(InStr(Trim(LCase(arrParamString(102))), "null") > 0, " is null ", "in(" & Trim(arrParamString(102)) & ")")
            ' -- End - Selection Criteria ----------------------------

            ' -- Shipped Status ------------------------------------------------------------
            strShipStatus = "Ship Status : "
            Select Case Val(arrParamString(30))

                Case 1                    ' 1 - Shipped With-In Time
                    strSql1 &= " And (Convert(int, POHdr.Status) <> 50 And POItemHdr.Status <> 50) And vHdr.ActETD is not null And POItemHdr.Qty > iItem.ShippedQty " & _
                               " And iItem.ShippedQty >= POItemHdr.Qty "
                    strShipStatus &= "Shipped With-In Time"
                Case 2                    ' 2 - Partially Shipped
                    strSql1 &= " And (Convert(int, POHdr.Status) <> 50 And POItemHdr.Status <> 50) And vHdr.ActETD is not null And POItemHdr.Qty > iItem.ShippedQty " & _
                               " And iItem.ShippedQty < POItemHdr.Qty "
                    strShipStatus &= "Partially Shipped"
                    ' DO Nothing
                    'End Select
                    ' -- End - Shipped Status ------------------------------------------------------


                    ' -- Not Shipped Status --------------------------------------------------------
                    'Select Case Val(arrParamString(31))
                    'Case 1                    ' 1 - All
                    '    strSql1 &= "  And (Convert(int, POHdr.Status) <> 50 And POItemHdr.Status <> 50) And vHdr.ActETD is not null And POItemHdr.Qty > iItem.ShippedQty " & _
                    '                " And POItemHdr.pRowID not in (Select InvItem.POItemHdrID " & _
                    '                "               From InvoicePODtl InvItem " & _
                    '                "               Inner Join InvoiceHdr InvHdr on iHdr.pRowID = InvItem.InvHdrID " & _
                    '                "               Inner Join VesselAWBDtl InvAWB on InvAWB.pRowID = InvHdr.AWBNo " & _
                    '                "               Inner Join VesselHeader VslHdr on VslHdr.pRowID = InvAWB.VesselHdrID And VslHdr.ActETD is not null " & _
                    '                "               Where InvItem.POItemHdrID = POItemHdr.pRowID " & _
                    '                "           ) "
                    '    strShipStatus &= "All(Pending,Not Yet Shipped)"

                Case 3                    ' 2 - Pending
                    strSql1 &= " And (Convert(int, POHdr.Status) <> 50 And POItemHdr.Status <> 50) And vHdr.ActETD is not null And POItemHdr.Qty > iItem.ShippedQty " & _
                               " And POItemHdr.Qty > iItem.ShippedQty"
                    strShipStatus &= "Pending"
                Case 4                    ' 3 - Not Yet Shipped
                    strSql1 &= " And (Convert(int, POHdr.Status) <> 50 And POItemHdr.Status <> 50) And POItemHdr.pRowID not in (Select InvItem.POItemHdrID " & _
                        "               From InvoicePODtl InvItem " & _
                        "               Inner Join InvoiceHdr InvHdr on iHdr.pRowID = InvItem.InvHdrID " & _
                        "               Inner Join VesselAWBDtl InvAWB on InvAWB.pRowID = InvHdr.AWBNo " & _
                        "               Inner Join VesselHeader VslHdr on VslHdr.pRowID = InvAWB.VesselHdrID And VslHdr.ActETD is not null " & _
                        "               Where InvItem.POItemHdrID = POItemHdr.pRowID " & _
                        "           ) "
                    strShipStatus &= "Not Yet Shipped"
                Case Else
                    strShipStatus &= "None"
                    'Do Nothing
            End Select
            ' -- End - Not Shipped Status -----------------------------------------------------------

            '-------------------- For Opening Balance -----------------------------------------------
            Select Case Val(arrParamString(25))
                Case 1
                    strReportName &= " (Open Orders)"
                    strQuery = " Select  trx.Particulars1,trx.XValue1,trx.Particulars2,trx.XValue2,trx.Particulars3,trx.XValue3,trx.dt,trx.Months, " & _
                               " Sum(trx.OrdersAdded) - SUM(trx.OrdersShipped)- SUM(trx.OrdersCancelled) as Value  " & _
                               " From ( " & _
                               " Select  " & _
                               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                               " (DatePart(yy, POHdr.ReciptDate) * 100) +  " & _
                               " DatePart(mm, POHdr.ReciptDate) as dt, Convert(varchar(3),  " & _
                               " POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4) as Months,  " & _
                               " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as OrdersAdded,  " & _
                               " 0 As ShipmentTargeted,0 as OrdersShipped, 0 as OrdersCancelled  " & _
                               " From POHdr Inner Join  " & _
                               " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                               " " & strJoinOn & " " & _
                               " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                               " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                               " Where " & _
                               " gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                               " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate),  " & _
                                " Convert(varchar(3), POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4)  " & _
                                  " UNION  " & _
                                " Select " & _
                                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) +  " & _
                                " DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) as dt,  " & _
                                " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+  " & _
                                " STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4) as Months,  " & _
                                " 0 as OrdersAdded, Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1)))  " & _
                                " As ShipmentTargeted, 0 as OrdersShipped, 0 as OrdersCancelled  " & _
                                " From POHdr Inner Join  " & _
                                " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                " " & strJoinOn & " " & _
                                " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                " Where  " & _
                                " gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                                " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) +  " & _
                                 " DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),  " & _
                                 " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+  " & _
                                 " STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4)  " & _
                                   " UNION  " & _
                                 " Select  " & _
                                 " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                    " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                    " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                    " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                    " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                    " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                 " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate) as dt,  " & _
                                 " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4) as Months, " & _
                                 " 0 as OrdersAdded, 0 As ShipmentTargeted, Sum(( (iItem.ShippedQty*iItem.NetPrice) *  " & _
                                 " ISNULL(gdCurr.ConvUS,1))) as OrdersShipped, 0 as OrdersCancelled  " & _
                                 " From POHdr Inner Join  " & _
                                 " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                 " " & strJoinOn & " " & _
                                 " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                 " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                 " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                                 " Inner Join InvoicePODtl iItem on iItem.POItemHdrID = POItemHdr.pRowID  " & _
                                 " Inner Join InvoiceHdr iHdr on iHdr.pRowID = iItem.InvHdrID Inner Join  " & _
                                 " VesselAWBDtl iAWB on iAWB.pRowID = iHdr.AWBNo Inner Join  " & _
                                 " VesselHeader vHdr on vHdr.pRowID = iAWB.VesselHdrID " & _
                                 " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate),  " & _
                                 " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4)  " & _
                                       " UNION  " & _
                                    " Select " & _
                                 " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                    " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                    " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                    " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                    " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                    " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                 " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                 " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End) ) * 100) +  " & _
                                 " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt  " & _
                                 " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) as dt, " & _
                                 " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50  " & _
                                 " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End), 109) " & _
                                 " +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                 " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) as Months, " & _
                                 " 0 as OrdersAdded, 0 As ShipmentTargeted, 0 as OrdersShipped,  " & _
                                 " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as OrdersCancelled  " & _
                                 " From POHdr Inner Join  " & _
                                 " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                 " " & strJoinOn & " " & _
                                 " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                 " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                 " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                                 " Where " & _
                                 " (Convert(Int, POHdr.Status) = 50 Or POItemHdr.Status = 50) "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) * 100) +  " & _
                                " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt " & _
                                " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),  " & _
                                " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50 " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt  " & _
                                " Else null End), 109) +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) )  " & _
                               " trx  " & _
                               " Where trx.dt <" & strDateValue2 & "" & _
                               " Group by trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.XValue1,trx.XValue2,trx.XValue3,trx.dt, trx.Months " & _
                               " Order by trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.dt,trx.XValue1,trx.XValue2,trx.XValue3 "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select   " & Val(arrParamString(25)) & " As F1, " & _
                                " '" & arrParamString(22) & "' As date1"

                Case 2
                    strReportName &= " (New Orders Received)"
                    strQuery = " Select  " & _
                               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                               " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate) as dt, " & _
                               " Convert(varchar(3), POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4) as Months, " & _
                               " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as Value  " & _
                               " From POHdr " & _
                               " Inner Join POItemHdr /*WItem As POItemHdr*/ on POItemHdr.POID = POHdr.pRowID " & _
                               " " & strJoinOn & " " & _
                               " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                               " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID " & _
                               " From GenCurrecyMst gdCurr1 Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                               " Where (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate) =" & strDateValue2 & ""
                    '" Left Join InvoicePODtl iItem on iItem.POItemHdrID = POItemHdr.pRowID " & _
                    '" Left Join InvoiceHdr iHdr on iHdr.pRowID = iItem.InvHdrID " & _
                    '" Left Join VesselAWBDtl iAWB on iAWB.pRowID = iHdr.AWBNo " & _
                    '" Left Join VesselHeader vHdr on vHdr.pRowID = iAWB.VesselHdrID " & _
                    '" POHdr.ReciptDate >= '" & arrParamString(23) & "' " & _
                    '" And POHdr.ReciptDate <= '" & arrParamString(24) & "'"

                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "

                    strQuery &= " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate), " & _
                                "  Convert(varchar(3), POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4)" & _
                                " Order by Particulars1, Particulars2, Particulars3,dt,XValue1,XValue2,XValue3 "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select   '' As F1, " & _
                                " '" & arrParamString(22) & "' As date1"
                Case 22
                    strReportName &= " (Total Of New Orders Received)"
                    strQuery = " Select  " & _
                               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                               " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate) as dt, " & _
                               " Convert(varchar(3), POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4) as Months, " & _
                               " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as Value  " & _
                               " From POHdr " & _
                               " Inner Join POItemHdr /*WItem As POItemHdr*/ on POItemHdr.POID = POHdr.pRowID " & _
                               " Left Join InvoicePODtl iItem on iItem.POItemHdrID = POItemHdr.pRowID " & _
                               " Left Join InvoiceHdr iHdr on iHdr.pRowID = iItem.InvHdrID " & _
                               " Left Join VesselAWBDtl iAWB on iAWB.pRowID = iHdr.AWBNo " & _
                               " Left Join VesselHeader vHdr on vHdr.pRowID = iAWB.VesselHdrID " & _
                               " " & strJoinOn & " " & _
                               " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                               " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID " & _
                               " From GenCurrecyMst gdCurr1 Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                               " Where POHdr.ReciptDate >= '" & arrParamString(23) & "' " & _
                               " And POHdr.ReciptDate <= '" & arrParamString(24) & "'"

                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate), " & _
                                "  Convert(varchar(3), POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4)" & _
                                " Order by Particulars1, Particulars2, Particulars3,dt,XValue1,XValue2,XValue3 "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select   '' As F1, " & _
                                " '" & arrParamString(22) & "' As date1"
                Case 3
                    strReportName &= " (Total Orders To Execute)"

                    strQuery = " SELECT sum(Value) As Value, Particulars1, XValue1, Particulars2, XValue2,  " & _
                            " Particulars3, XValue3 FROM " & _
                            " (Select trx.Particulars1,trx.XValue1,trx.Particulars2, " & _
                            " trx.XValue2,trx.Particulars3,trx.XValue3, " & _
                            " Sum(trx.OrdersAdded) - SUM(trx.OrdersShipped)- SUM(trx.OrdersCancelled) as Value  " & _
                            " From (  " & _
                            " Select  " & _
                            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                            " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate) as dt,  " & _
                            " Convert(varchar(3), POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4) as Months,  " & _
                            " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as OrdersAdded,  " & _
                            " 0 As ShipmentTargeted,0 as OrdersShipped, 0 as OrdersCancelled  " & _
                            " From POHdr Inner Join  " & _
                            " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                            " " & strJoinOn & " " & _
                            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                            " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                            " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                            " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate), " & _
                               " Convert(varchar(3), POHdr.ReciptDate, 109) +' '+  " & _
                               " STR(DatePart(yy, POHdr.ReciptDate),4)  " & _
                            " UNION  " & _
                               " Select  " & _
                               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                  " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                  " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                  " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                  " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                  " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                  " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) + " & _
                               " DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) as dt,  " & _
                               " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt,  " & _
                               " POItemHdr.DeliveryDt), 109) +' '+ STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4) as Months, " & _
                               " 0 as OrdersAdded,  " & _
                               " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) As ShipmentTargeted,  " & _
                               " 0 as OrdersShipped, 0 as OrdersCancelled  " & _
                               " From POHdr  " & _
                               " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                               " " & strJoinOn & " " & _
                               " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                               " And gdCurr.pRowID in  " & _
                               " (Select Top 1 gdCurr1.pRowID From GenCurrecyMst  " & _
                               " gdCurr1 Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                               " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) +  " & _
                               " DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),  " & _
                               " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109)  " & _
                               " +' '+ STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4)  " & _
                               " UNION  " & _
                               " Select  " & _
                               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                  " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                  " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                  " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                  " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                  " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                               " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate) as dt,  " & _
                               " Convert(varchar(3), iAWB.AWBDate, 109) +' '+  " & _
                               " STR(DatePart(yy, iAWB.AWBDate),4) as Months,  " & _
                               " 0 as OrdersAdded, 0 As ShipmentTargeted,  " & _
                               " Sum(( (iItem.ShippedQty*iItem.NetPrice) * ISNULL(gdCurr.ConvUS,1))) as OrdersShipped, " & _
                               " 0 as OrdersCancelled  " & _
                               " From POHdr  " & _
                               " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                               " " & strJoinOn & " " & _
                               " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID =  " & _
                               " ISNULL(POHdr.CurrencyID,'') And gdCurr.pRowID in  " & _
                               " (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                               " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                               " Inner Join InvoicePODtl iItem on iItem.POItemHdrID = POItemHdr.pRowID  " & _
                               " Inner Join InvoiceHdr iHdr on iHdr.pRowID = iItem.InvHdrID  " & _
                               " Inner Join VesselAWBDtl iAWB on iAWB.pRowID = iHdr.AWBNo  " & _
                               " Inner Join VesselHeader vHdr on vHdr.pRowID = iAWB.VesselHdrID  " & _
                               " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate),  " & _
                                " Convert(varchar(3),iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4)  " & _
                                " UNION  " & _
                                " Select  " & _
                                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50  " & _
                                " Then POItemHdr.recDt Else null End) ) * 100) +  " & _
                                " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) as dt, " & _
                                " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End), 109) " & _
                                " +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50  " & _
                                " Then POItemHdr.recDt Else null End)),4) as Months, " & _
                                " 0 as OrdersAdded, 0 As ShipmentTargeted,  " & _
                                " 0 as OrdersShipped,  " & _
                                " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as OrdersCancelled  " & _
                                " From POHdr  " & _
                                " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                " " & strJoinOn & " " & _
                                " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                " And gdCurr.pRowID in  " & _
                                " (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                                " Where (Convert(Int, POHdr.Status) = 50 Or POItemHdr.Status = 50) "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50  " & _
                                " Then POItemHdr.recDt Else null End)) * 100) +  " & _
                                " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)), " & _
                                " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50 " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt " & _
                                " Else null End), 109) +' '+ STR(DatePart(yy,   " & _
                                " (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt   " & _
                                " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) ) trx   " & _
                                " Where trx.dt < " & strDateValue2 & "" & _
                                " Group by   " & _
                                " trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.XValue1,trx.XValue2,  " & _
                                " trx.XValue3,trx.dt, trx.Months   " & _
                                " UNION ALL  " & _
                                " Select   " & _
                                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as Value   " & _
                                " From POHdr   " & _
                                " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID   " & _
                                " " & strJoinOn & " " & _
                                " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')   " & _
                                " And gdCurr.pRowID in   " & _
                                " (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1   " & _
                                " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)   " & _
                                " Where (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate) =" & strDateValue2 & " "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate),  " & _
                                " Convert(varchar(3), POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4)  " & _
                                " ) TBL  " & _
                                " Group by Particulars1, XValue1, Particulars2, XValue2, Particulars3, XValue3 "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select   " & Val(arrParamString(25)) & " As F1, " & _
                                " '" & arrParamString(22) & "' As date1"
                Case 4
                    strReportName &= " (Shipment Backlog)"
                    strQuery = " Select  trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.XValue1,trx.XValue2,trx.XValue3,trx.dt,trx.Months, " & _
                                " Sum(trx.ShipmentTargeted) - SUM(trx.OrdersShipped)- SUM(trx.OrdersCancelled) as Value  " & _
                                " From ( " & _
                                " Select  " & _
                                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy, POHdr.ReciptDate) * 100) +  " & _
                                " DatePart(mm, POHdr.ReciptDate) as dt, Convert(varchar(3),  " & _
                                " POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4) as Months,  " & _
                                " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as OrdersAdded,  " & _
                                " 0 As ShipmentTargeted,0 as OrdersShipped, 0 as OrdersCancelled  " & _
                                " From POHdr Inner Join  " & _
                                " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                " " & strJoinOn & " " & _
                                " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                                " Where " & _
                                " gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                                " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate),  " & _
                                " Convert(varchar(3), POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4)  " & _
                                  " UNION  " & _
                                " Select " & _
                                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) +  " & _
                                " DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) as dt,  " & _
                                " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+  " & _
                                " STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4) as Months,  " & _
                                " 0 as OrdersAdded, Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1)))  " & _
                                " As ShipmentTargeted, 0 as OrdersShipped, 0 as OrdersCancelled  " & _
                                " From POHdr Inner Join  " & _
                                " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                " " & strJoinOn & " " & _
                                " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                " Where  " & _
                                " gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                                " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) +  " & _
                                 " DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),  " & _
                                 " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+  " & _
                                 " STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4)  " & _
                                 " UNION  " & _
                                 " Select  " & _
                                 " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                 " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                 " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                 " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                 " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                 " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                 " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate) as dt,  " & _
                                 " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4) as Months, " & _
                                 " 0 as OrdersAdded, 0 As ShipmentTargeted, Sum(( (iItem.ShippedQty*iItem.NetPrice) *  " & _
                                 " ISNULL(gdCurr.ConvUS,1))) as OrdersShipped, 0 as OrdersCancelled  " & _
                                 " From POHdr Inner Join  " & _
                                 " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                 " " & strJoinOn & " " & _
                                 " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                 " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                 " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                                 " Inner Join InvoicePODtl iItem on iItem.POItemHdrID = POItemHdr.pRowID  " & _
                                 " Inner Join InvoiceHdr iHdr on iHdr.pRowID = iItem.InvHdrID Inner Join  " & _
                                 " VesselAWBDtl iAWB on iAWB.pRowID = iHdr.AWBNo Inner Join  " & _
                                 " VesselHeader vHdr on vHdr.pRowID = iAWB.VesselHdrID " & _
                                 " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate),  " & _
                                " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4)  " & _
                                       " UNION  " & _
                                " Select " & _
                                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                " " & IIf(Trim(strXIDs(0)) = "", " ''", Trim(strXIDs(0))) & " As XValue1, " & _
                                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End) ) * 100) +  " & _
                                " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt  " & _
                                " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) as dt, " & _
                                " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End), 109) " & _
                                " +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) as Months, " & _
                                " 0 as OrdersAdded, 0 As ShipmentTargeted, 0 as OrdersShipped,  " & _
                                " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as OrdersCancelled  " & _
                                " From POHdr Inner Join  " & _
                                " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                " " & strJoinOn & " " & _
                                " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                                " Where " & _
                                " (Convert(Int, POHdr.Status) = 50 Or POItemHdr.Status = 50) "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) * 100) +  " & _
                                " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt " & _
                                " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),  " & _
                                " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50 " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt  " & _
                                " Else null End), 109) +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) )  " & _
                                " trx  " & _
                                " Where trx.dt <" & strDateValue2 & "" & _
                                " Group by trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.XValue1,trx.XValue2,trx.XValue3,trx.dt, trx.Months " & _
                                " Order by trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.dt,trx.XValue1,trx.XValue2,trx.XValue3 "

                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select   " & Val(arrParamString(25)) & " As F1, " & _
                                " '" & arrParamString(22) & "' As date1"
                Case 5
                    strReportName &= " (Shipment Targeted)"
                    strQuery = " Select  " & _
                               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                               " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) + DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) as dt, " & _
                               " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+ STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4) as Months, " & _
                               "  Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1)))  As Value " & _
                               " From POHdr " & _
                               " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                               " " & strJoinOn & " " & _
                               " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                               " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID " & _
                               " From GenCurrecyMst gdCurr1 Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                               " Where (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) + DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) = " & strDateValue2 & ""
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= " " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= "(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) + DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)), " & _
                              " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+ STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4) " & _
                             " Order by Particulars1, Particulars2, Particulars3,dt "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select   '' As F1, " & _
                                " '" & arrParamString(22) & "' As date1"
                Case 25
                    strReportName &= " (Total Of Shipment Targeted)"
                    strQuery = "Select  " & _
                              " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) + DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) as dt, " & _
                              "Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+ STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4) as Months, " & _
                              "  Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1)))  As Value " & _
                              " From POHdr " & _
                              " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                                  " " & strJoinOn & " " & _
                                  " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                              " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID " & _
                              " From GenCurrecyMst gdCurr1 Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                              " Where ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt) >= '" & arrParamString(23) & "'" & _
                              " And ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt) <= '" & arrParamString(24) & "'"

                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= " " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= "(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) + DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)), " & _
                              " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+ STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4) " & _
                             " Order by Particulars1, Particulars2, Particulars3,dt "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select   '' As F1, " & _
                                " '" & arrParamString(22) & "' As date1"

                Case 6
                    strReportName &= " (Order Shipped)"
                    strQuery = "Select  " & _
                              " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate) as dt, " & _
                                " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4) as Months, " & _
                                 " Sum(( (iItem.ShippedQty*iItem.NetPrice) * ISNULL(gdCurr.ConvUS,1))) as Value " & _
                                 "From POHdr " & _
                                 "Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                                " " & strJoinOn & " " & _
                                "Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                                 "And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID " & _
                                 "From GenCurrecyMst gdCurr1 Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                                 "Inner Join InvoicePODtl iItem on iItem.POItemHdrID = POItemHdr.pRowID " & _
                                 "Inner Join InvoiceHdr iHdr on iHdr.pRowID = iItem.InvHdrID " & _
                                 "Inner Join VesselAWBDtl iAWB on iAWB.pRowID = iHdr.AWBNo " & _
                                 "Inner Join VesselHeader vHdr on vHdr.pRowID = iAWB.VesselHdrID " & _
                                " Where (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate)  = " & strDateValue2 & "" '& _
                    '" And  iAWB.AWBDate <= '" & arrParamString(24) & "' "

                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= " Where 1=1 " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate), " & _
                              " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4) " & _
                             " Order by Particulars1, Particulars2, Particulars3,dt "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select   '' As F1, " & _
                                " '" & arrParamString(22) & "' As date1"
                Case 26
                    strReportName &= " (Total Of Order Shipped)"
                    strQuery = "Select  " & _
                              " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate) as dt, " & _
                                " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4) as Months, " & _
                                 " Sum(( (iItem.ShippedQty*iItem.NetPrice) * ISNULL(gdCurr.ConvUS,1))) as Value " & _
                                 "From POHdr " & _
                                 "Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                                " " & strJoinOn & " " & _
                                "Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                                 "And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID " & _
                                 "From GenCurrecyMst gdCurr1 Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                                 "Inner Join InvoicePODtl iItem on iItem.POItemHdrID = POItemHdr.pRowID " & _
                                 "Inner Join InvoiceHdr iHdr on iHdr.pRowID = iItem.InvHdrID " & _
                                 "Inner Join VesselAWBDtl iAWB on iAWB.pRowID = iHdr.AWBNo " & _
                                 "Inner Join VesselHeader vHdr on vHdr.pRowID = iAWB.VesselHdrID " & _
                                " Where iAWB.AWBDate >= '" & arrParamString(23) & "'" & _
                                 " And  iAWB.AWBDate <= '" & arrParamString(24) & "' "

                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= " Where 1=1 " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate), " & _
                              " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4) " & _
                             " Order by Particulars1, Particulars2, Particulars3,dt "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select   '' As F1, " & _
                                " '" & arrParamString(22) & "' As date1"
                Case 7
                    strReportName &= " (Cancelled Shipment)"
                    strQuery = " Select " & _
                               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                               " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50 " & _
                               " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End) ) * 100) + " & _
                               " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt " & _
                               " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) as dt, " & _
                               " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50 " & _
                               " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End), 109) +' '+ " & _
                               " STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt " & _
                               " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) as Months, " & _
                               " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as Value  " & _
                               " From POHdr Inner Join  " & _
                               " POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                               " " & strJoinOn & " " & _
                               " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                               " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID  " & _
                               " From GenCurrecyMst gdCurr1 Where gdCurr1.GenRowID = gdCurr.GenRowID  " & _
                               " Order by ConvDate Desc)  " & _
                               " Where(Convert(Int, POHdr.Status) = 50 Or POItemHdr.Status = 50)  " & _
                               " AND  " & _
                               " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                               " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End) ) * 100) +  " & _
                               " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt  " & _
                               " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) =" & strDateValue2 & ""
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) * 100) +  " & _
                                " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),  " & _
                                " Convert(varchar(3),  " & _
                                " (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt  " & _
                                " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End), 109) +' '+  " & _
                                " STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt " & _
                                " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) " & _
                                " Order by Particulars1, Particulars2, Particulars3, " & _
                                " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End) ) * 100) +  " & _
                                " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt  " & _
                                " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select  '' As F1, " & _
                                " '" & arrParamString(22) & "' As date1"
                Case 27
                    strReportName &= " (Total Of Cancelled Shipment)"
                    strQuery = "Select  " & _
                               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                               " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End) ) * 100) + DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) as dt, " & _
                               " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End), 109) +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) as Months, " & _
                               " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as Value " & _
                               " From POHdr " & _
                               " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                               " " & strJoinOn & " " & _
                               " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                               " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID " & _
                               " 			From GenCurrecyMst gdCurr1 Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                               " Where 1=1 and (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) * 100) + DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) >= (DatePart(yy, '" & arrParamString(23) & "') * 100) + DatePart(mm, '" & arrParamString(23) & "') " & _
                               " And (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End) <= '" & arrParamString(24) & "'" & _
                               " And (Convert(Int, POHdr.Status) = 50 Or POItemHdr.Status = 50) "

                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= "(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) * 100) + DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)), " & _
                              " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End), 109) +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) " & _
                             " Order by Particulars1, Particulars2, Particulars3,dt "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select  '' As F1, " & _
                                " '" & arrParamString(22) & "' As date1"
                Case 8
                    strReportName &= " (Balance Shipment)"
                    strQuery = " Select  trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.XValue1,trx.XValue2,trx.XValue3,trx.dt,trx.Months, " & _
                                                " Sum(trx.ShipmentTargeted) - SUM(trx.OrdersShipped)- SUM(trx.OrdersCancelled) as Value  " & _
                                                " From ( " & _
                                                " Select  " & _
                                                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                                " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                                " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                                " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                                " (DatePart(yy, POHdr.ReciptDate) * 100) +  " & _
                                                " DatePart(mm, POHdr.ReciptDate) as dt, Convert(varchar(3),  " & _
                                                " POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4) as Months,  " & _
                                                " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as OrdersAdded,  " & _
                                                " 0 As ShipmentTargeted,0 as OrdersShipped, 0 as OrdersCancelled  " & _
                                                " From POHdr Inner Join  " & _
                                                " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                                " " & strJoinOn & " " & _
                                                " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                                " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                                                " Where " & _
                                                " gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                                                " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate),  " & _
                                " Convert(varchar(3), POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4)  " & _
                                  " UNION  " & _
                                " Select " & _
                                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) +  " & _
                                " DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) as dt,  " & _
                                " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+  " & _
                                " STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4) as Months,  " & _
                                " 0 as OrdersAdded, Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1)))  " & _
                                " As ShipmentTargeted, 0 as OrdersShipped, 0 as OrdersCancelled  " & _
                                " From POHdr Inner Join  " & _
                                " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                " " & strJoinOn & " " & _
                                " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                " Where  " & _
                                " gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                                " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) +  " & _
                                 " DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),  " & _
                                 " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+  " & _
                                 " STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4)  " & _
                                 " UNION  " & _
                                 " Select  " & _
                                 " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                 " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                 " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                 " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                 " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                 " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                 " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate) as dt,  " & _
                                 " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4) as Months, " & _
                                 " 0 as OrdersAdded, 0 As ShipmentTargeted, Sum(( (iItem.ShippedQty*iItem.NetPrice) * " & _
                                 " ISNULL(gdCurr.ConvUS,1))) as OrdersShipped, 0 as OrdersCancelled  " & _
                                 " From POHdr Inner Join  " & _
                                 " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                 " " & strJoinOn & " " & _
                                 " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                 " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                 " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                                 " Inner Join InvoicePODtl iItem on iItem.POItemHdrID = POItemHdr.pRowID  " & _
                                 " Inner Join InvoiceHdr iHdr on iHdr.pRowID = iItem.InvHdrID Inner Join  " & _
                                 " VesselAWBDtl iAWB on iAWB.pRowID = iHdr.AWBNo Inner Join  " & _
                                 " VesselHeader vHdr on vHdr.pRowID = iAWB.VesselHdrID " & _
                                 " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate),  " & _
                                " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4)  " & _
                                       " UNION  " & _
                                " Select " & _
                                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                " " & IIf(Trim(strXIDs(0)) = "", " ''", Trim(strXIDs(0))) & " As XValue1, " & _
                                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End) ) * 100) +  " & _
                                " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt  " & _
                                " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) as dt, " & _
                                " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End), 109) " & _
                                " +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) as Months, " & _
                                " 0 as OrdersAdded, 0 As ShipmentTargeted, 0 as OrdersShipped,  " & _
                                " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as OrdersCancelled  " & _
                                " From POHdr Inner Join  " & _
                                " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                " " & strJoinOn & " " & _
                                " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                                " Where " & _
                                " (Convert(Int, POHdr.Status) = 50 Or POItemHdr.Status = 50) "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) * 100) +  " & _
                                " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt " & _
                                " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),  " & _
                                " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50 " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt  " & _
                                " Else null End), 109) +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) )  " & _
                                " trx  " & _
                                " Where trx.dt <=" & strDateValue2 & "" & _
                                " Group by trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.XValue1,trx.XValue2,trx.XValue3,trx.dt, trx.Months " & _
                                " Order by trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.dt,trx.XValue1,trx.XValue2,trx.XValue3 "

                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select   " & Val(arrParamString(25)) & " As F1, " & _
                                " '" & arrParamString(22) & "' As date1"
                Case 9
                    strReportName &= " (Pending Orders To Excute)"
                    strQuery = " Select  trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.XValue1,trx.XValue2,trx.XValue3,trx.dt,trx.Months, " & _
                               " Sum(trx.OrdersAdded) - SUM(trx.OrdersShipped)- SUM(trx.OrdersCancelled) as Value  " & _
                               " From ( " & _
                               " Select  " & _
                               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                               " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                               " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                               " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                               " (DatePart(yy, POHdr.ReciptDate) * 100) +  " & _
                               " DatePart(mm, POHdr.ReciptDate) as dt, Convert(varchar(3),  " & _
                               " POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4) as Months,  " & _
                               " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as OrdersAdded,  " & _
                               " 0 As ShipmentTargeted,0 as OrdersShipped, 0 as OrdersCancelled  " & _
                               " From POHdr Inner Join  " & _
                               " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                               " " & strJoinOn & " " & _
                               " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                               " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                               " Where " & _
                               " gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                               " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, POHdr.ReciptDate) * 100) + DatePart(mm, POHdr.ReciptDate),  " & _
                                " Convert(varchar(3), POHdr.ReciptDate, 109) +' '+ STR(DatePart(yy, POHdr.ReciptDate),4)  " & _
                                  " UNION  " & _
                                " Select " & _
                                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) +  " & _
                                " DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) as dt,  " & _
                                " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+  " & _
                                " STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4) as Months,  " & _
                                " 0 as OrdersAdded, Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1)))  " & _
                                " As ShipmentTargeted, 0 as OrdersShipped, 0 as OrdersCancelled  " & _
                                " From POHdr Inner Join  " & _
                                " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                " " & strJoinOn & " " & _
                                " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                " Where  " & _
                                " gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc) " & _
                                " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)) * 100) +  " & _
                                 " DatePart(mm, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),  " & _
                                 " Convert(varchar(3), ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt), 109) +' '+  " & _
                                 " STR(DatePart(yy, ISNULL(POItemHdr.ConfirmDelDt, POItemHdr.DeliveryDt)),4)  " & _
                                   " UNION  " & _
                                 " Select  " & _
                                 " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                    " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                    " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                    " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                    " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                    " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                 " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate) as dt,  " & _
                                 " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4) as Months, " & _
                                 " 0 as OrdersAdded, 0 As ShipmentTargeted, Sum(( (iItem.ShippedQty*iItem.NetPrice) * " & _
                                 " ISNULL(gdCurr.ConvUS,1))) as OrdersShipped, 0 as OrdersCancelled  " & _
                                 " From POHdr Inner Join  " & _
                                 " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                 " " & strJoinOn & " " & _
                                 " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                 " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                 " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                                 " Inner Join InvoicePODtl iItem on iItem.POItemHdrID = POItemHdr.pRowID  " & _
                                 " Inner Join InvoiceHdr iHdr on iHdr.pRowID = iItem.InvHdrID Inner Join  " & _
                                 " VesselAWBDtl iAWB on iAWB.pRowID = iHdr.AWBNo Inner Join  " & _
                                 " VesselHeader vHdr on vHdr.pRowID = iAWB.VesselHdrID " & _
                                 " Where 1=1 "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy,iAWB.AWBDate) * 100) + DatePart(mm, iAWB.AWBDate),  " & _
                                 " Convert(varchar(3), iAWB.AWBDate, 109) +' '+ STR(DatePart(yy, iAWB.AWBDate),4)  " & _
                                       " UNION  " & _
                                    " Select " & _
                                 " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As Particulars1, " & _
                                    " " & IIf(Trim(strXIDs(0)) = "", "''", Trim(strXIDs(0))) & " As XValue1, " & _
                                    " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As Particulars2, " & _
                                    " " & IIf(Trim(strXIDs(1)) = "", "''", Trim(strXIDs(1))) & " As XValue2, " & _
                                    " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As Particulars3, " & _
                                    " " & IIf(Trim(strXIDs(2)) = "", "''", Trim(strXIDs(2))) & " As XValue3, " & _
                                 " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                 " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End) ) * 100) +  " & _
                                 " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt  " & _
                                 " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) as dt, " & _
                                 " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50  " & _
                                 " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End), 109) " & _
                                 " +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                 " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) as Months, " & _
                                 " 0 as OrdersAdded, 0 As ShipmentTargeted, 0 as OrdersShipped,  " & _
                                 " Sum(( (POItemHdr.Qty*POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1))) as OrdersCancelled  " & _
                                 " From POHdr Inner Join  " & _
                                 " POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
                                 " " & strJoinOn & " " & _
                                 " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'')  " & _
                                 " And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1  " & _
                                 " Where gdCurr1.GenRowID = gdCurr.GenRowID Order by ConvDate Desc)  " & _
                                 " Where " & _
                                 " (Convert(Int, POHdr.Status) = 50 Or POItemHdr.Status = 50) "
                    '------------------------ Selection Criteria --------------------------------
                    If strSql <> "" Then strQuery &= "  " & strSql
                    '-----------------------------------------------------------------------------
                    If Trim(strSql1) <> "" Then strQuery &= Trim(strSql1) + " "
                    strQuery &= " Group by "
                    If Trim(strXValue(0)) <> "" Then strQuery &= Trim(strXValue(0)) + ", "
                    If Trim(strXValue(1)) <> "" Then strQuery &= Trim(strXValue(1)) + ", "
                    If Trim(strXValue(2)) <> "" Then strQuery &= Trim(strXValue(2)) + ", "
                    If Trim(strXIDs(0)) <> "" Then strQuery &= Trim(strXIDs(0)) + ", "
                    If Trim(strXIDs(1)) <> "" Then strQuery &= Trim(strXIDs(1)) + ", "
                    If Trim(strXIDs(2)) <> "" Then strQuery &= Trim(strXIDs(2)) + ", "
                    strQuery &= " (DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)) * 100) +  " & _
                                " DatePart(mm, (Case When Convert(int, POHdr.Status) = 50 Then POHdr.recDt " & _
                                " When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),  " & _
                                " Convert(varchar(3), (Case When Convert(int, POHdr.Status) = 50 " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt  " & _
                                " Else null End), 109) +' '+ STR(DatePart(yy, (Case When Convert(int, POHdr.Status) = 50  " & _
                                " Then POHdr.recDt When POItemHdr.Status = 50 Then POItemHdr.recDt Else null End)),4) )  " & _
                               " trx  " & _
                               " Where trx.dt <=" & strDateValue2 & "" & _
                               " Group by trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.XValue1,trx.XValue2,trx.XValue3,trx.dt, trx.Months " & _
                               " Order by trx.Particulars1, trx.Particulars2, trx.Particulars3,trx.dt,trx.XValue1,trx.XValue2,trx.XValue3 "
                    strQuery &= "            " & Chr(253) & "            " & _
                                "Select  " & Val(arrParamString(25)) & " As F1, " & _
                                " '" & arrParamString(22) & "' As date1"


            End Select
            dsReport1 = CommonFxn.GetData(strQuery)
            SelectionCriteriaChange()
            Return (dsReport1)
        End Function
        Private Sub SelectionCriteriaChange()
            strSelectionCriteria1 = ""
            For i = 0 To arrParamString.Length - 1
                strSelectionCriteria1 &= arrParamString(i) + "|"
            Next
        End Sub
        Private Sub OrderSelectionNew(ByVal intIdx As Integer, ByVal Value As String)
            Select Case intIdx
                Case 1              ' Customer
                    arrParamString(81) = "'" + Value + "'"
                Case 2              ' Customer Department
                    arrParamString(84) = "'" + Value + "'"
                Case 3              ' Buyer
                    arrParamString(83) = "'" + Value + "'"
                Case 11             ' Vendor
                    arrParamString(82) = "'" + Value + "'"
                Case 12             ' Vendor Contact
                    arrParamString(86) = "'" + Value + "'"
                Case 21             ' Team
                    arrParamString(90) = "'" + Value + "'"
                Case 23             ' M R
                    arrParamString(91) = "'" + Value + "'"
                Case 24             ' Q R
                    arrParamString(92) = "'" + Value + "'"
                Case 25             ' L R
                    arrParamString(93) = "'" + Value + "'"
                Case 26             ' Q P A
                    arrParamString(94) = "'" + Value + "'"
                Case 31             ' Season
                    arrParamString(95) = "'" + Value + "'"
                Case 32             ' Price Term
                    arrParamString(97) = "'" + Value + "'"
                Case 33             ' Payment Term
                    arrParamString(98) = "'" + Value + "'"
                Case 34             ' Shipment Terms
                    arrParamString(99) = "'" + Value + "'"
                Case 36             ' Product Category
                    arrParamString(88) = "'" + Value + "'"
                Case 38             ' Product
                    arrParamString(89) = "'" + Value + "'"
                Case 41             ' Ship Via
                    arrParamString(100) = "'" + Value + "'"
                Case 42             ' Port of Loading
                    arrParamString(101) = "'" + Value + "'"
                Case 43             ' Port of Discharge
                    arrParamString(102) = "'" + Value + "'"
            End Select
        End Sub
#End Region

        Private Function Convert(ByVal temp As Double) As Double
            Return (Math.Abs(temp))
        End Function
#End Region

        Protected Sub btnGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnGo.ServerClick
            strFurtherSel = Request("hdSel")
            strSelectionCriteria1 = ""
            strmore = strSelectionCriteria.Split("|")
            If strmore(27) = "" Or strmore(27) = "0" Then
                strmore(27) = strFurtherSel
            Else
                strmore(28) = strFurtherSel
            End If

            For i = 0 To strmore.Length - 1
                strSelectionCriteria1 &= strmore(i) + "|"
            Next
            'Response.Write("<script>")
            'Response.Write("window.open(<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Reports/dttohtml.aspx?ParamInfo=MIS082&OptionID=401082000&&setDefValue=<%=strSelectionCriteria1%>&SetText=<%=strSetText%>&SearchID=<%=strSearchID%>&SearchText=<%=strSearchText%>&MoreCriteria=<%=strMoreCriteria%>)")
            'Response.Write("</script>")
            Response.Redirect("" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/dttohtml.aspx" _
                & "?ParamInfo=MIS082&OptionID=401082000&setDefValue=" & FrontObject.FixURL(strSelectionCriteria1, False) & "" _
                & "&SetText=" & FrontObject.FixURL(strSetText, False) & "&SearchID=" & strSearchID & "&SearchText=" & strSearchText & "&MoreCriteria=" & strMoreCriteria & "")
        End Sub
        Public Function FillFurtherSelection(ByVal strValue As String, Optional ByVal strStyleClass As String = "", Optional ByVal strCboChange As String = "") As String
            Dim intloop As Integer
            Dim arrtemp(), arrcboval() As String

            FillFurtherSelection = "<Select name='cboFutherSelection' id='cboFutherSelection'  style='width:150px; height:18' class='XXSmall " & strStyleClass & "' " & strCboChange & ">"
            arrcboval = strValue.Split("|")
            For intloop = 0 To arrcboval.Length - 1
                If Trim(arrcboval(intloop)) <> "" Then
                    arrtemp = arrcboval(intloop).Split("~")
                    If arrtemp.Length > 1 Then
                        FillFurtherSelection &= "<option value='" & arrtemp(1) & "' > " & _
                                            " " & arrtemp(0) & "</option>"
                    Else
                        FillFurtherSelection &= "<option value='" & intloop & "'>" & _
                                            " " & arrcboval(intloop) & "</option>"
                    End If
                End If
            Next
            FillFurtherSelection &= "</select>"
        End Function
#End Region

#Region " Formats Of PO Analysis & Order Execution [25-April-2007]"
        Private Sub MakeSpecialReport()
            dsTemp1 = RepFxn.POAnalysis()
            ''strFooter = RepFxn.strSelectionString
            strReportName = "PO Analysis"
        End Sub
        Private Sub FormatSpecialData(ByVal intReportMode As Integer)
            Dim intColLoop, intRowLoop, intDisplayRowLoop As Integer
            Dim strParamCriteria, strValue As String
            Dim filename, selCriteria(4) As String
            Dim strRowString, strLastRowString, strTemp As String
            Dim dr1(), dr2(), dr3(), dr4(), dRow As DataRow
            Dim dblDTotal(), dblDTotal1() As Double
            Dim dbTotal1, dbTotal2, dbTotal3, dbBalance As Double
            Dim dttable As DataTable
            Dim SysDs As New DataSet
            Dim Sysstr, Usrstr, Delstr As String
            Dim SysCount As Integer
            '------------------------------------------------------------------------
            Sysstr = "" : Usrstr = "" : Delstr = ""
            dttable = New DataTable()

            '-------------------------------------------------------------------
            If dsTemp1.Tables(0).Rows.Count = 0 Or dsTemp1.Tables(1).Rows.Count = 0 Or dsTemp1.Tables(2).Rows.Count = 0 Or dsTemp1.Tables(3).Rows.Count = 0 Or dsTemp1.Tables(4).Rows.Count = 0 Then
                strTemp = "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>" _
                                   & "<tr class='Question  Bold Large' align=center valign=middle> No Records </tr></table>"
                PutValue(intReportMode, strTemp)
                Exit Sub
            End If

            dr1 = dsTemp1.Tables(0).Select()
            dr2 = dsTemp1.Tables(1).Select()
            dr3 = dsTemp1.Tables(2).Select()
            dr4 = dsTemp1.Tables(4).Select()
            ReDim dblDTotal(dr2.Length + 2)
            ReDim dblDTotal1(dr2.Length + 2)
            Dim str, repid, form, strString As String
            Dim I, len As Integer
            str = "" : repid = "" : strParamCriteria = "" : form = "" : strString = ""
            I = 0 : len = 0

            Dim j As Integer
            Dim strRFooter(), strFilter() As String
            j = 2

            strFooter &= " Filter On : "
            strFilter = strSetText.Split("|")
            For I = 0 To strFilter.Length - 1
                If strFilter(I) <> "" Then
                    If I > 0 Then
                        strString &= ","
                    End If
                    strString &= strFilter(I)
                End If
            Next
            If strString = "" Then
                strString = "None"
            End If
            strFooter &= strString



            ' -- Put Column Heading ---------------------------------------------
            selCriteria(0) = ""
            selCriteria(1) = dsTemp1.Tables(3).Rows(0).Item("OrderReceivedPeriod")
            selCriteria(2) = dsTemp1.Tables(3).Rows(0).Item("ExecutionTargetPeriod")
            selCriteria(3) = dsTemp1.Tables(3).Rows(0).Item("ExecutedPeriod")

            filename = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/dttohtml.aspx"

            strTemp = ""
            For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                If intReportMode = 6 Then 'For CSV
                    strTemp &= IIf(intColLoop > 0, vbTab, "") _
                        & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                ElseIf intColLoop > 0 And intColLoop <= 3 Then
                    strTemp &= "<td align='center' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dsTemp1.Tables(4).Rows.Count - 1, "BorderRightWhite", "BorderRight") & "' width='10%'><b><a class='questions' href='" & filename & "?strParamCriteria=" & strSelectionCriteria & "&ParamInfo=MIS082&SelCriteria=" & selCriteria(intColLoop) & "&intReportMode=0'><b>" _
                        & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "<a></td>"
                Else
                    strTemp &= "<td align='center' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dsTemp1.Tables(4).Rows.Count - 1, "BorderRightWhite", "BorderRight") & "' width='10%'>" _
                        & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</td>"

                End If
            Next
            If intReportMode <> 6 Then
                strTemp = "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>" _
                    & "<tr class='silver' align=center valign=middle>" & strTemp & "</tr>"
            End If
            PutValue(intReportMode, strTemp)

            strTemp = ""
            SysCount = 1
            '--------------------------- New Creation ------------------------------

            Delstr = "DELETE  FROM SysRepConfigPO"
            CommonFxn.ExecuteQuery(Delstr)
            Delstr = "DELETE  FROM UserRepConfigPO"
            CommonFxn.ExecuteQuery(Delstr)

            Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                " FieldPrecision, FieldFormula, FieldWidth, FieldWrap, recDt) " & _
                " Values('MIS082','00" & SysCount & "', " & _
                " '" & Replace(dsTemp1.Tables(3).Rows(0).Item("Criteria"), "_", " ") & "', '" & Replace(dsTemp1.Tables(3).Rows(0).Item("Criteria"), "_", " ") & "', " & _
                " 'C', 0,0,0,1, " & _
                " '" & Now.Date & "')"
            CommonFxn.ExecuteQuery(Sysstr)
            Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                     " Values('4010MIS082 ','MIS082','00" & SysCount & "'," & SysCount & ",0)"
            CommonFxn.ExecuteQuery(Usrstr)
            '-------------------------------------------------------------------------
            'Dim dtcount As Integer
            Sysstr = ""
            Usrstr = ""
            SysCount += 1
            For intColLoop = 0 To dsTemp1.Tables(4).Columns.Count - 1
                Sysstr = ""
                Usrstr = ""
                Sysstr = "Insert into SysRepConfigPO ( RepID, Columnno, ColumnName, FieldName, FieldType, " & _
                " FieldPrecision, FieldFormula, FieldWidth, FieldWrap, recDt) " & _
                " Values('MIS082','00" & SysCount & "', " & _
                " '" & Replace(dsTemp1.Tables(4).Rows(0).Item(intColLoop), "_", " ") & "', '" & Replace(dsTemp1.Tables(4).Rows(0).Item(intColLoop), "_", " ") & "', " & _
                " 'C', 0,0,0,1, " & _
                " '" & Now.Date & "')"
                CommonFxn.ExecuteQuery(Sysstr)

                Usrstr = "Insert into UserRepConfigPO (UserID,RepID, ColumnNo,SeqNo,OrderBySeq) " & _
                     " Values('4010MIS082 ','MIS082','00" & SysCount & "'," & SysCount & ",0)"
                CommonFxn.ExecuteQuery(Usrstr)
                SysCount += 1
            Next

            intDisplayRowLoop = 0
            Dim Balance As Double
            Dim len1, rCount, c1, c2, c3 As Integer
            If dr1.Length >= dr2.Length And dr1.Length >= dr3.Length Then
                len1 = dr1.Length
            ElseIf dr2.Length >= dr1.Length And dr2.Length >= dr3.Length Then
                len1 = dr2.Length
            Else
                len1 = dr3.Length
            End If
            c1 = 0 : c2 = 0 : c3 = 0

            While intRowLoop < len1
                dRow = dr1(intRowLoop)
                'drow2=dr2(
                '  ------  Supress Repeated Values ---------------------
                strRowString = "" : strLastRowString = ""
                Do While intRowLoop < len1
                    ' ------  Build Row String -------------------------
                    strRowString = ""
                    intRowLoop += 1
                    strLastRowString = strRowString
                Loop
                '  -----  Print Row ---------------------------------------------------
                strTemp = ""
                'strTemp = "<tr>"
                For intColLoop = 0 To dsTemp1.Tables(4).Columns.Count - 1
                    strTemp = "<tr>"
                    strValue = dsTemp1.Tables(4).Rows(0).Item(intColLoop)
                    strTemp &= "<td align=left valign='top' class='questions Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'><b>" & strValue & "</b></td>"
                    'If rCount <= 4 Then

                    ' ---------------------------- Orders Received ---------------------------------------
                    If c1 < dr1.Length Then
                        If dsTemp1.Tables(0).Rows(c1).Item("YCaption") = dsTemp1.Tables(4).Rows(0).Item(intColLoop) Then
                            strValue = Format(dsTemp1.Tables(0).Rows(c1).Item("YValue1"), "##,##0.00")
                            dbTotal1 += Format(Val(dsTemp1.Tables(0).Rows(c1).Item("YValue1")), "##,##0.00")
                            strTemp &= "<td align=right valign='top' class='questions Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'><a class='questions' href='" & filename & "?strParamCriteria=" & strSelectionCriteria & "&ParamInfo=MIS083&SelCriteria=" & selCriteria(1) & "&intReportMode=0'>" & strValue & "</a>&nbsp;</td>"
                            If c1 < dr1.Length Then c1 += 1
                        Else
                            dbTotal1 += 0.0
                            strTemp &= "<td align=right valign='top' class='questions Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td>"
                        End If
                    Else
                        dbTotal1 += 0.0
                        strTemp &= "<td align=right valign='top' class='questions Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td>"
                    End If

                    ' ----------------------------- Executed Target --------------------------------------
                    If c2 < dr2.Length Then
                        If dsTemp1.Tables(1).Rows(c2).Item("YCaption1") = dsTemp1.Tables(4).Rows(0).Item(intColLoop) Then
                            strValue = Format(dsTemp1.Tables(1).Rows(c2).Item("YValue4"), "##,##0.00")
                            dblDTotal(intColLoop) = Format(dsTemp1.Tables(1).Rows(c2).Item("YValue4"), "##,##0.00")
                            dbTotal2 += Format(Val(dsTemp1.Tables(1).Rows(c2).Item("YValue4")), "##,##0.00")
                            strTemp &= "<td align=right valign='top' class='questions Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'><a class='questions' href='" & filename & "?strParamCriteria=" & strSelectionCriteria & "&ParamInfo=MIS083&SelCriteria=" & selCriteria(2) & "&intReportMode=0'>" & strValue & "</a>&nbsp;</td>"
                            If c2 < dr2.Length Then c2 += 1
                        Else
                            dblDTotal(intColLoop) = 0.0
                            dbTotal2 += 0.0
                            strTemp &= "<td align=right valign='top' class='questions Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td>"
                        End If
                    Else
                        dblDTotal(intColLoop) = 0.0
                        dbTotal2 += 0.0
                        strTemp &= "<td align=right valign='top' class='questions Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td>"
                    End If
                    ' ----------------------------- Executed  -------------------------------------------
                    If c3 < dr3.Length Then
                        If dsTemp1.Tables(2).Rows(c3).Item("YCaption2") = dsTemp1.Tables(4).Rows(0).Item(intColLoop) Then
                            strValue = Format(dsTemp1.Tables(2).Rows(c3).Item("YValue7"), "##,##0.00")
                            dblDTotal1(intColLoop) = Format(dsTemp1.Tables(2).Rows(c3).Item("YValue7"), "##,##0.00")
                            dbTotal3 += Format(Val(dsTemp1.Tables(2).Rows(c3).Item("YValue7")), "##,##0.00")
                            strTemp &= "<td align=right valign='top' class='questions Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'><a class='questions' href='" & filename & "?strParamCriteria=" & strSelectionCriteria & "&ParamInfo=MIS083&SelCriteria=" & selCriteria(3) & "&intReportMode=0'>" & strValue & "</a>&nbsp;</td>"
                            If c3 < dr3.Length Then c3 += 1
                        Else
                            dblDTotal1(intColLoop) = 0.0
                            dbTotal3 += 0.0
                            strTemp &= "<td align=right valign='top' class='questions Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td>"
                        End If
                    Else
                        dblDTotal1(intColLoop) = 0.0
                        dbTotal3 += 0.0
                        strTemp &= "<td align=right valign='top' class='questions Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;</td>"
                    End If
                    ' ----------------------------- Balance To Executed Target --------------------------------------
                    Balance = dblDTotal(intColLoop) - dblDTotal1(intColLoop)
                    dbBalance += Balance
                    form = Format(Balance, "##,##0.00")
                    If form = "0.00" Then
                        form = ""
                    End If
                    strTemp &= "<td align=right valign='top' class='questions Bold Small BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'><b>" _
                               & form & "</b></a>&nbsp;</td></tr>"
                    'End If
                    PutValue(intReportMode, strTemp)
                    intDisplayRowLoop += 1
                Next


            End While
            strTemp = ""
            If intReportMode <> 6 Then
                strTemp = "<tr><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>Total&nbsp;</b></td>"
                strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbTotal1, "##,##0.00") & "</b></td>"
                strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbTotal2, "##,##0.00") & "</b></td>"
                strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbTotal3, "##,##0.00") & "</b></td>"
                strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbBalance, "##,##0.00") & "</b></td></tr></Table>"
            End If
            PutValue(intReportMode, strTemp)
            intDisplayRowLoop += 1

            'Dim j As Integer
            'Dim strRFooter(), strFilter() As String
            'j = 2

            'strFooter &= " Filter On : "
            'strFilter = strSetText.Split("|")
            'For I = 0 To strFilter.Length - 1
            '    If strFilter(I) <> "" Then
            '        If I > 0 Then
            '            strFooter &= ","
            '        End If
            '        strFooter &= strFilter(I)
            '    End If
            'Next
            'If strString = "" Then
            '    strString = "None"
            'End If

            strRFooter = strFooter.Split("|")
            ' Report Footer
            PutValue(intReportMode, "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'class='silver'>")
            PutValue(intReportMode, "<tr><td style='Font-size: 3px; height: 20px;' bgcolor='white' colspan='3'>&nbsp;</td></tr>")
            PutValue(intReportMode, "<tr><td align='left' valign='left' class='silver Bold XXSmall BorderLeftWhite BorderRightWhite' colspan='3'>&nbsp;<u>Selection Criteria</u></td></tr><tr class='silver'>")
            For I = 0 To strRFooter.Length - 1
                PutValue(intReportMode, "<td valign='bottom' align='Left' class='Question XXSmall'>&nbsp;")
                PutValue(intReportMode, Replace(Trim(strRFooter(I)), "'", ""))
                PutValue(intReportMode, "</td>")
                If I = j Then
                    PutValue(intReportMode, "</tr><tr class='silver'> ")
                    j = j + 3
                End If
            Next
            PutValue(intReportMode, "</tr></Table>")

        End Sub
        Public Sub FormatSummaryReport(ByVal intReportMode As Integer)
            Dim strcheck As String
            Dim arr() As String
            Dim intColLoop, intRowLoop, intDisplayRowLoop As Integer
            Dim strRowString, strLastRowString, strTemp, lasthdr, temp, strtemp1 As String
            Dim dr(), dRow As DataRow
            Dim dblDTotal1, dbTotal, dbSum, dbGrandTotal() As Double
            ReDim arr(dtUserColumnHdr.Rows.Count + 2)
            ReDim dbGrandTotal(dtUserColumnHdr.Rows.Count - 1)

            dr = dtReport.Select("", strOrderByString)
            temp = "" : strtemp1 = ""
            dblDTotal1 = 0.0


            PutValue(intReportMode, "<table cellSpacing='0' cellPadding='1' border='0' width='100%'>")
            PutValue(intReportMode, "<tr>")
            PutValue(intReportMode, "<td colspan='2' valign='bottom' align='Left' class='questions Bold XXXSmall '>" & RepFxn.strSummary & "&nbsp;</td>")
            PutValue(intReportMode, "</tr>")
            PutValue(intReportMode, "</table>")

            ' -- Put Column Heading ---------------------------------------------

            strTemp = ""
            intColLoop = 0
            strTemp &= "<td align='Left' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'><b>" _
                           & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</b></td>"
            arr(intColLoop) = dtUserColumnHdr.Rows(intColLoop).Item("ColumnName")
            For intColLoop = 1 To dtUserColumnHdr.Rows.Count - 1
                If intReportMode = 6 Then 'For CSV
                    strTemp &= IIf(intColLoop > 0, vbTab, "") _
                        & Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " ")
                Else
                    strTemp &= "<td align='right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'><b>" _
                            & Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " ") & "</b></td>"
                    arr(intColLoop) = dtUserColumnHdr.Rows(intColLoop).Item("ColumnName")
                End If
            Next
            lasthdr = dtUserColumnHdr.Rows(intColLoop - 1).Item("ColumnName")
            strTemp &= "<td align='Right' valign='middle' class='questions Bold XXSmall " & IIf(intColLoop > 0, "BorderLeftWhite", "BorderLeft") & " BorderTop BorderBottom " & IIf(intColLoop < dtReport.Columns.Count - 1, "BorderRightWhite", "BorderRight") & "'> Total </td>"
            If intReportMode <> 6 Then
                strtemp1 = "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'>" _
                    & "<tr class='Silver' align=center valign=middle>" & strTemp & "</tr>"
            End If
            Dim str1 As String
            Dim dtUserlen As Integer
            intColLoop = 0
            '--------------------------------------------------------------------------
            dtUserlen = dtUserColumnHdr.Rows.Count - 1
            intDisplayRowLoop = 0
            Dim intRowLoop1 As Integer
            Dim form As String
            strcheck = "" : strTemp = "" : form = ""
            intColLoop = 0 : intRowLoop = 0

            Dim i, intcolloop1, count As Integer

            strcheck = dtReport.Rows(0).Item("Particulars1")

            intcolloop1 = 1 : count = 0

            While intColLoop < dr.Length
                dRow = dr(intColLoop)
                intcolloop1 = 1
                count = 0
                dbTotal = 0
                Do While intRowLoop < dr.Length

                    '------------ Build Row String ----------------------------------

                    strRowString = ""
                    intRowLoop += 1
                    strLastRowString = strRowString
                Loop
                form = ""
                '------------------------ Print Row ---------------------------------
                form = "<td align=left valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & strcheck & "</td>"

                While (intColLoop < dtReport.Rows.Count And strcheck = dtReport.Rows(intColLoop).Item("Particulars1"))
                    Do While strcheck = dtReport.Rows(intColLoop).Item("Particulars1")
                        If strcheck = dtReport.Rows(intColLoop).Item("Particulars1") And dtReport.Rows(intColLoop).Item("Months") = arr(intcolloop1) Then  ' Changes Done YCaption-->Months
                            temp = Format(Val(dtReport.Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
                            dbTotal += Format(Val(dtReport.Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
                            form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & temp & "</td>"
                            dbGrandTotal(intcolloop1) += Format(Val(dtReport.Rows(intColLoop).Item("Value")), "##,##0.00") ' Changes Done YValue1-->Value
                            intColLoop += 1
                            intcolloop1 += 1
                            count += 1
                            If intColLoop = dtReport.Rows.Count Then
                                If count <> dtUserlen Then
                                    Do While count < dtUserlen
                                        form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                        count += 1
                                        'intcolloop1 += 1
                                    Loop
                                End If
                                form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & Format(dbTotal, "##,##0.00") & "</td>"
                                Exit While
                            End If
                        ElseIf strcheck = dtReport.Rows(intColLoop).Item("Particulars1") And dtReport.Rows(intColLoop).Item("Months") <> arr(intcolloop1) Then ' Changes Done YCaption1-->Months
                            dbTotal += Format(0.0, "##,##0.##")
                            form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'> &nbsp;&nbsp; </td>"
                            'intColLoop += 1
                            intcolloop1 += 1
                            count += 1
                            If intColLoop = dtReport.Rows.Count Then
                                If count <> dtUserlen Then
                                    Do While count < dtUserlen
                                        form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                                        count += 1
                                        'intcolloop1 += 1
                                    Loop
                                End If
                                form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & Format(dbTotal, "##,##0.00") & "</td></tr>"
                                Exit While
                            End If
                        End If
                    Loop
                    If count <> dtUserlen Then
                        Do While count < dtUserlen
                            form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                            count += 1
                            intcolloop1 += 1
                        Loop
                    End If
                    form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>" & Format(dbTotal, "##,##0.00") & "</td></tr>"

                End While

                If intColLoop < dtReport.Rows.Count Then
                    strcheck = dtReport.Rows(intColLoop).Item("Particulars1")
                End If
                If intColLoop = dtReport.Rows.Count Then
                    If count <> dtUserlen Then
                        Do While count < dtUserlen
                            form &= "<td align=right valign='top' class='questions BorderRight BorderBottom" & IIf(intColLoop = 0, " BorderLeft", "") & "'>&nbsp;&nbsp;</td>"
                            count += 1
                            'intcolloop1 += 1
                        Loop
                    End If
                    strTemp &= "<tr align=center valign=middle>" & form & "</tr>"
                    Exit While
                End If

                strTemp &= "<tr align=center valign=middle>" & form & "</tr>"

            End While
            'strTemp &= "<tr class='silver' align=center valign=middle>" & form & "</tr>"
            strtemp1 &= strTemp
            PutValue(intReportMode, strtemp1)
            intDisplayRowLoop += 1
            strTemp = ""
            strTemp = "<tr><td align=left valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>Total</b></td>"
            Dim icount As Integer
            If intReportMode <> 6 Then
                For icount = 1 To dtUserColumnHdr.Rows.Count - 1
                    If dbGrandTotal(icount) = 0.0 Then
                        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'>&nbsp;&nbsp;</td>"
                    Else
                        strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbGrandTotal(icount), "##,##0.00") & "</b></td>"
                    End If

                Next
            End If
            For icount = 1 To dbGrandTotal.Length - 1
                dbSum += dbGrandTotal(icount)
            Next
            strTemp &= "<td align=right valign=top class='questions Bold Small BorderRight BorderBottom BorderLeft'><b>" & Format(dbSum, "##,##0.00") & "</b></td>"
            strTemp &= "</tr></Table>"
            PutValue(intReportMode, strTemp)


            'Dim j As Integer
            'Dim strRFooter() As String
            'j = 2
            'strRFooter = strFooter.Split("|")
            '' Report Footer
            'PutValue(intReportMode, "<TABLE cellSpacing='0' cellPadding='1' border='0' width='100%'class='silver'>")
            'PutValue(intReportMode, "<tr><td style='Font-size: 3px; height: 20px;' bgcolor='white' colspan='3'>&nbsp;</td></tr>")
            'PutValue(intReportMode, "<tr><td align='left' valign='left' class='silver Bold XXSmall BorderLeftWhite BorderRightWhite' colspan='3'>&nbsp;<u>Selection Criteria</u></td></tr><tr class='silver'>")
            'For i = 0 To strRFooter.Length - 1
            '    PutValue(intReportMode, "<td valign='bottom' align='Left' class='Question XXSmall'>&nbsp;")
            '    PutValue(intReportMode, Replace(Trim(strRFooter(i)), "'", ""))
            '    PutValue(intReportMode, "</td>")
            '    If i = j Then
            '        PutValue(intReportMode, "</tr><tr class='silver'> ")
            '        j = j + 3
            '    End If
            'Next
            'PutValue(intReportMode, "</tr></Table>")

        End Sub

#End Region

#Region "Dynamic Link"
        Private Function DynamicLinkOpen(ByVal drow As DataRow, ByVal sLinkOpen As String) As String
            DynamicLinkOpen = sLinkOpen
            Dim sArray As String() = sLinkOpen.Split(New String() {"##"}, StringSplitOptions.RemoveEmptyEntries)
            Dim sText, sReplaceKeyWord As String
            For i As Integer = 0 To sArray.Length - 1
                If (i And 1) <> 0 Then
                    sReplaceKeyWord = "##" & sArray(i) & "##"
                    If Trim(sArray(i)) = "" Then
                        DynamicLinkOpen = DynamicLinkOpen.Replace(sReplaceKeyWord, Chr(34) & "" & Chr(34))
                        Continue For
                    End If
                    sText = Chr(34) & Trim(drow.Item(sArray(i)).ToString()) & Chr(34)
                    DynamicLinkOpen = DynamicLinkOpen.Replace(sReplaceKeyWord, sText)
                End If
            Next
            DynamicLinkOpen = DynamicLinkOpen.Replace("#", Chr(34))
        End Function
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()

            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register for AJAX v1 -------------------------------
            sbScript.Append(" <script language='javascript' src='ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append(" <script language='javascript' src='ajax/BuyerEaseBH.dttohtml,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ----- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("TableLock", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/TableLock.js")
            ' -----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("   InitJS('dttohtml', dttohtml, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " & vbNewLine)

            '----------Call Field Picker --------------------------------------
            sbScript.Append("function FieldPicker() {   " & vbNewLine)
            sbScript.Append("   var sParam;" & vbNewLine)
            sbScript.Append("   sParam = 'OptionID=" & Trim(strRptOpt) & "&RepID= " & Trim(strRepoID) & "&SearchID=" & Trim(strSearchID) & "&SearchText=" & strSearchText & "&SearchGo=" & strSearchGo & "';" & vbNewLine)
            sbScript.Append("   sParam += '&setDefValue=" & FrontObject.FixURL(strSelectionCriteria, False) & "&SetText=" & FrontObject.FixURL(strSetText, False) & "&FullSetText=" & FrontObject.FixURL(strFullSetText, False) & "&MoreCriteria=" & FrontObject.FixURL(strMoreCriteria, False) & "';" & vbNewLine)
            sbScript.Append("   OpenFormParamEx(jRootPath+'/Reports/FieldPicker.aspx', sParam, '',  'toolbar=no, status=yes, scrollbars=yes',  0);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            '------ Open Selection Or Download / EMail Report -----------------
            sbScript.Append("function OpenReportForm(jReportType, jReportMode, jReportAction) {   " & vbNewLine)
            sbScript.Append("jsOpenReport('" & Trim(strRepoID) & "', '" & Trim(strRptOpt) & "', jReportType, jReportMode, jReportAction, ((jReportType > 0) ? 0 : 1), " _
                & " '" & FrontObject.FixURL(Trim(strSelectionCriteria), False) & "', '" & FrontObject.FixURL(Trim(strSetText), False) & "', " _
                & " '" & FrontObject.FixURL(Trim(strFullSetText), False) & "', " _
                & " '" & Trim(strSearchID) & "', '" & Trim(strSearchText) & "', '" & Trim(strSearchGo) & "', " _
                & " '" & FrontObject.FixURL(strMoreCriteria, False) & "', '" & FrontObject.FixURL(Trim(strReportName), False) & "', '" & Trim(strURepID) & "', " _
                & " " & Val(intSkipSelSetting) & ", 0, 0);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            '----------Call Print Report---------------------------------------
            sbScript.Append("function PrintMe() {   " & vbNewLine)
            sbScript.Append("   var objMenu = document.getElementById('" & MainMenu.ClientID & "');" & vbNewLine)
            sbScript.Append("   if (objMenu != null) objMenu.style.visibility = 'hidden';" & vbNewLine)
            sbScript.Append("   window.print();" & vbNewLine)
            sbScript.Append("   setTimeout(function(){objMenu.style.visibility = 'visible';},1000);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            '--------- Call Drilldown -----------------------------------------
            sbScript.Append(" var sParam1 = '', sParam2 = '', sParam3 = '', sParam4 = '', sParam5 = '';" & vbNewLine)
            sbScript.Append("function DrillDown(jRepLvl, jRepID, jOptionID, jsetDefValue, jSetText, jFullSetText, jSelOpt) {   " & vbNewLine)
            sbScript.Append("   if(getInteger(jRepLvl)  > 0) {   " & vbNewLine)
            sbScript.Append("       jsOpenReport(jRepID, jOptionID, 2, 0, 0, 0, jsetDefValue, jSetText, jFullSetText, '', '', '', '', '', '', 1, 0, 0);" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }   " & vbNewLine)

            sbScript.Append(" sParam1 = jRepID; sParam2 = jOptionID; sParam3 = jsetDefValue; sParam4 = jSetText; sParam5 = jFullSetText;" & vbNewLine)

            sbScript.Append("   jsC1Window_Show(jRootPath + '/Helps/MISLevelSelect.aspx?RepID=" & Trim(strRepoID) & "&SelOption='+jSelOpt+'', 'Select Level..', 1, false, false, 360, 400);" & vbNewLine)
            '' sbScript.Append("   window.showModalDialog(jRootPath+'/Helps/MISLevelSelect.aspx?RepID=" & Trim(strRepoID) & "&SelOption='+jSelOpt+'','windFCR','dialogWidth:24;dialogHeight:20;scroll:yes; resizable:yes;edge:sunken;status:no;');" & vbNewLine)
            sbScript.Append("}   " & vbNewLine)

            sbScript.Append("function DrillDown_OnSelected() {   " & vbNewLine)
            sbScript.Append("   var sSelectedID, arr, jRepID, jOptionID, jsetDefValue, jSetText, jFullSetText;" & vbNewLine)

            sbScript.Append("   sSelectedID = GetValueByID('hdDrillDown_SelectedID');" & vbNewLine)
            sbScript.Append("   if(IsBlank(sSelectedID)) return;" & vbNewLine)

            sbScript.Append("   jRepID = sParam1; jOptionID = sParam2; jsetDefValue = sParam3; jSetText = sParam4; jFullSetText = sParam5;" & vbNewLine)

            sbScript.Append("   arr = jsetDefValue.split('$$NEXTLEVEL$$');" & vbNewLine)
            sbScript.Append("   for(i = 0, jsetDefValue = ''; i < arr.length; i++) { " & vbNewLine)
            sbScript.Append("           jsetDefValue += arr[i] + ((i==0) ? sSelectedID : '');" & vbNewLine)
            sbScript.Append("   }   " & vbNewLine)

            sbScript.Append("   jsOpenReport(jRepID, jOptionID, 2, 0, 0, 0, jsetDefValue, jSetText, jFullSetText, '', '', '', '', '', '', 1, 0, 0);" & vbNewLine)
            sbScript.Append("}   " & vbNewLine)
            '------------------------------------------------------------------

            '----------Call Select Combo Change -------------------------------
            sbScript.Append("function SeleCboChange() {   " & vbNewLine)
            sbScript.Append("   var sVal = GetValue('cboFutherSelection');" & vbNewLine)
            sbScript.Append("   SetValue('hdSel',sVal); " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            '----------Page Load-----------------------------------------------
            sbScript.Append(" function jsContentPageLoad() { " & vbNewLine)
            If strRepoID = "218" Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/" & strFile)
            End If
            If blnHeaderFreeze Then
                sbScript.Append("   TableLock('tblHeader1', 'lockCell', 'Header', 'FirstHeaderCell');" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)


            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Trim(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region


    End Class
End Namespace