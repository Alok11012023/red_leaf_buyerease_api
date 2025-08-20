Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class MISReports
    Inherits System.Web.UI.Page

#Region " Class level Variables & Constructor "
    Public CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon
    Public POFxn As POClass
    Private objReport As Object
    Private fw1 As System.IO.StreamWriter
    Private colMapping As Collection

    Public RepID, CaptionConfigPrefix, OptionID, SelectionCriteria, SelectionCriteriaText, SelectionCriteriaFullText, MoreCriteria, strUserID, strContactID, strAssoContactID, URepID, ViewType, ReportFooter, ReportName, ReportFileName, ReportFilePath As String
    Public intContactType, OpenMode, DateFormat, ReportLevel As Int16
    Public blnIsSrMgmt, ShowCommercialInfo, IsPOApprovalEnabled, blnHasGraph, blnDownloadGraph, blnHeaderFreeze, blnForceTitleChange As Boolean


    Private _POTypes As String
    Public Property POTypes() As String
        Get
            Return _POTypes
        End Get
        Set(ByVal value As String)
            _POTypes = value
            ShowCommercialInfo = CommonFxn.GetOption(IIf(Val(_POTypes) = 900012, "302015", "301015") & "011") _
                Or Not CommonFxn.GetOption(IIf(Val(_POTypes) = 900012, "302015", "301015") & "044")
            CaptionConfigPrefix = "76~" & IIf(Val(_POTypes) = 900012, "31", "21") & "~"
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(_POTypes) = 900012, "31", "21") & "~08")) > 0
        End Set
    End Property

    Public Sub New(ByVal objCommon As CommonLayer.Common, ByVal strRepID As String, ByVal strOptID As String, ByVal intOpenMode As Integer, ByVal strSelectionCriteria As String, ByVal strSelectionCriteriaText As String, ByVal strSelectionCriteriaFullText As String, Optional ByVal strMoreCriteria As String = "", Optional ByVal strURepID As String = "", Optional ByVal intViewType As Integer = 0, Optional ByVal iDownloadGraph As Integer = 0, Optional ByVal intReportLevel As Int16 = 1)
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        POFxn = New POClass(CommonFxn)
        DateFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
        SetLoggedInUser()
        ReportLevel = intReportLevel
        SelectionCriteria = strSelectionCriteria
        SelectionCriteriaText = strSelectionCriteriaText
        SelectionCriteriaFullText = strSelectionCriteriaFullText
        MoreCriteria = strMoreCriteria
        RepID = strRepID
        OptionID = strOptID
        URepID = strURepID
        ViewType = intViewType                '0 - General; 1 - Additional Dashboard / TV Screen (Kiosk)
        blnDownloadGraph = CBool(iDownloadGraph)
        OpenMode = intOpenMode
        DataProcessed = 0 : DataToProcess = 0 : ProcessMessage = ""
        If InStr("__MIS017__MIS018__MIS018N__MIS020__MIS022__MIS016__MIS021__", "_" & Trim(strRepID) & "_") > 0 Then
            colMapping = InitXValueMappingSampling()
        ElseIf InStr("__MISItemMst__", "_" & Trim(strRepID) & "_") > 0 Then
            colMapping = InitXValueMappingItemMst()
        ElseIf InStr("__MISASS0__", "_" & Trim(strRepID) & "_") > 0 Then
            colMapping = InitXValueMappingMISASS0()
        ElseIf InStr("__MIS092__MIS091__MIS022C__", "_" & Trim(strRepID) & "_") > 0 Then
            colMapping = InitXValueMappingLogistics()
        ElseIf InStr("__MIS061__MIS062__", "_" & Trim(strRepID) & "_") > 0 Then
            colMapping = InitXValueMappingQuality()
        ElseIf InStr("__blnMIS064__MIS066__MIS070__MIS172__", "_" & Trim(strRepID) & "_") > 0 Then
            colMapping = InspectionPeriodicMapping()
        ElseIf InStr("__Ven011__", "_" & Trim(strRepID) & "_") > 0 Then
            'colMapping = InitXValueMappingItemMaster2()
            colMapping = InitXValueMappingPoCount()
        ElseIf InStr("__MIS_ENQ01__", "_" & Trim(strRepID) & "_") > 0 Then
            'For Buyer in BuyerEase Express
            colMapping = InitXValueBuyerMaster()
        Else
            colMapping = InitXValueMappingPurchaseOrder()
        End If

        'If InStr("__MIS022____MIS021__", "_" & Trim(strRepID) & "_") > 0 Then
        '    colMapping = InitXValueMappingSampling()
        'ElseIf InStr("__MIS061__MIS062__", "_" & Trim(strRepID) & "_") > 0 Then
        '    colMapping = InitXValueMappingQuality()
        'Else
        '    colMapping = InitXValueMappingPurchaseOrder()
        'End If

        POTypes = "900011"

        Select Case RepID
            Case "Ven011"       ' Style Listing - 2 - -  Option Vendor Style Listing Report
                ReportName = "Item Master "
                objReport = New ItemMaster(Me)

            Case "MIS092"       ' Payment Ageing - Commission Module
                ReportName = "Payment Ageing "
                objReport = New PaymentAgeing(Me)

            Case "MIS061", "MIS062"  ' Quality MIS
                ReportName = "Quality " & IIf(Trim(RepID) = "MIS061", "Analysis", "Throughput")
                objReport = New QualityAnalysis(Me)

                ' ======== SAMPLING =================================================================
            Case "MIS016"               ' Vendor Quotation Analysis
                CaptionConfigPrefix = "76~13~"
                ReportName = "Vendor (" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & ") Quotation Analysis"
                objReport = New VendorQuotationAnalysis(Me)

            Case "MIS017"               ' Sample Request Statistical Analysis
                CaptionConfigPrefix = "76~13~"
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Statistical Analysis"
                objReport = New SampleRequestStatisticalAnalysis(Me)

            Case "MIS018"               ' Product Development Activity Ageing
                'CaptionConfigPrefix = "76~13~"
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Activity Ageing"
                objReport = New ProductDevelopmentActivityAgeing(Me)

            Case "MIS018N"               ' Product Development Pending To Process
                'CaptionConfigPrefix = "76~13~"
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Pending To Process"
                objReport = New ProductDevelopmentPendingToProcess(Me)

            Case "MIS019"               ' Product Development Rejection Count
                'CaptionConfigPrefix = "76~13~"
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Rejection Count"
                objReport = New ProductDevelopmentRejectionCount(Me)

            Case "MIS020"               ' Sample Request Hit Rate
                CaptionConfigPrefix = "76~13~"
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Hit Rate"
                objReport = New SampleRequestHitRate(Me)

            Case "MIS021"               ' Option Sampling Periodic Comparison - 
                CaptionConfigPrefix = "76~13~"
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Periodic Comparison"
                objReport = New SamplePeriodicComparison(Me)

            Case "MIS022"               ' Sampling Throughput -  Option Sample ThroughPut
                CaptionConfigPrefix = "76~13~"
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Throughput"
                objReport = New SampleAnalysis(Me)
                ' ===================================================================================

            Case "MIS_TaskToDo"               ' Task To Do
                ReportName = "Task To Do"
                objReport = New TaskToDo(Me)

            Case "MISItemMst"               ' ItemMst Throughput  - Option Style Count Report
                'CaptionConfigPrefix = "76~13~"
                ReportName = "ITEM Total Count"
                objReport = New ItemMstAnalysis(Me)

            Case "MISASS0"               ' Associate Count Report Added By Amit Tiwari On 12-Nov-2014
                ReportName = "Associate Count"
                objReport = New AssociateCount(Me)

            Case "MISPUList"               ' Production Unit Output Report Added by Amit Tiwari On 27-Nov-2014 
                ReportName = "Production Unit Output Report"
                objReport = New ProductionUnitListing(Me)

            Case "MISCSMWisePurReq"               ' Customer Supplier Material Wise Purchase Requirement Report Added by Amit Tiwari On 05-Dec-2014 
                ReportName = "Customer Supplier Material Wise Purchase Requirement"
                objReport = New CSMWisePurchaseRequirement(Me)

                'Case "MISPurRateComparison"           ' Purchase Rate Comparison Report Added by Amit Tiwari On 10-Dec-2014 
                '    ReportName = "Purchase Rate Comparison"
                '    objReport = New PurchaseRateComparison(Me)

            Case "MIS081"               ' Order Analysis
                ReportName = "PO Analysis"
                objReport = New OrderAnalysis(Me)

            Case "MIS054", "MIS054PO"   ' PO Statement
                If strRepID = "MIS054PO" Then POTypes = "900012"
                ReportName = POFxn.GetPOTypeDescr(POTypes) & " Statement"
                objReport = New POStatement(Me)

            Case "MIS074"               ' PO Status Summary
                ReportName = "PO Status Summary"
                objReport = New POStatusSummary(Me)

            Case "MISPOS"               ' PO Periodic Status Summary
                ReportName = "Comprehensive Business Status Report"
                objReport = New ComprehensiveCaseStatusReport(Me)
                'objReport = New POPeriodicStatusSummary4(Me)

            Case "MISPOAGE"             ' PO Ageing Analysis
                ReportName = "Ageing Analysis of Pending POs"
                objReport = New POAgeingAnalysisV2(Me)

            Case "MIS076"               ' PO Performance
                ReportName = "PO Performance Report"
                objReport = New PerformanceReport(Me)

            Case "MIS083"               ' PO Shipment
                ReportName = "PO Shipment Summary"
                objReport = New POShipmentSummary(Me)

            Case "MIS217"               ' PO Shipment
                ReportName = "PO Tracking Statement Advanced"
                objReport = New POTrackingAdvanced(Me)

            Case "MIS065"               ' PO Shipment New
                ReportName = "PO Tracking Statement Advanced"
                objReport = New POTrackingAdvancedNew(Me)

            Case "MIS064"  ' Quality Inspection Periodic Summary
                blnHasGraph = True
                ReportName = "Quality Inspection Periodic Summary"
                objReport = New InspectionPeriodicSummary(Me)

            Case "MIS066"  ' Quality Inspection Defect Summary
                blnHasGraph = True
                ReportName = "Quality Inspection Defect Summary"
                objReport = New InspectionDefectSummary(Me)

            Case "MIS070"  ' Inspection Planning
                ReportName = "Inspection Planning"
                objReport = New InspectionPlanning(Me)

            Case "MIS172"  ' Technician Work Status
                ReportName = "Technician Work Status"
                objReport = New TechnicianWorkStatus(Me)

            Case "MIS022C"               ' Commission Statement - MIS
                ReportName = "Commission Statement - MIS"
                objReport = New POCommisionStatement(Me)

            Case "MIS023C"               ' Commission Statement - Po Wise
                ReportName = "Commission Statement - PO Wise"
                objReport = New CommisionStatementPoWise(Me)

            Case "MIS024C"               ' Commission Fund Flow - Periodic Comparison
                ReportName = "Commission Periodic Comparison"
                objReport = New CommissionPeriodicComparison(Me)
            Case "MIS026C"               ' Commission Receipt Periodic comparison
                ReportName = "Commission Receipt Periodic comparison"
                objReport = New CommissionReceiptPeriodicComparison(Me)
            Case "MIS025C"               ' Commission Fund Flow - Periodic Projection
                ReportName = "Commission Periodic Projection"
                objReport = New CommissionPeriodicProjectionV2(Me)

            Case "MIS068"               ' Customer PO Columnar - MIS
                ReportName = "Customer Order Alert Summary"
                objReport = New POAlertSummary(Me)

            Case "MIS085"               ' Customer PO Columnar - MIS
                ReportName = "Customer Order Status - Columnar"
                objReport = New POStatusColumnar(Me)

            Case "MIS077"               ' Delivery Performance - Delay Analysis - MIS
                ReportName = "Delivery Performance - Delay Analysis"
                'objReport = New DeliveryPerformanceDelayAnalysis(Me, CommonFxn)
                objReport = New DeliveryPerformanceDelayAnalysisV2(Me, CommonFxn)

            Case "MIS084", "MIS084A", "MIS084B", "MIS084C", "MIS084D", "MIS084E"           ' Business Snapshot
                Select Case strRepID
                    Case "MIS084A"           ' Business Revenue Growth Comparison
                        ReportName = "Business Revenue Growth Comparison"
                    Case "MIS084B"           ' On-Time Deliveries Comparison
                        ReportName = "On-Time Deliveries Comparison"
                    Case "MIS084C"           ' Claims Comparison
                        ReportName = "Claims Comparison"
                    Case "MIS084D"           ' Inspection Summaries
                        ReportName = "Inspection Summaries"
                    Case "MIS084E"           ' Compliance Status
                        ReportName = "Compliance Status"
                    Case "MIS084"            ' Business Snapshot
                        ReportName = "Business Snapshot"
                End Select
                objReport = New BusinessSnapshot(Me)
            Case "MIS884"
                objReport = New AgentSnapshot(Me)
            Case "MIS885"
                objReport = New AgentCommissionSnapshot(Me)
            Case "MIS886"
                objReport = New AgentCommissionCalCulation(Me)
            Case "MIS887"
                objReport = New AgentReport(Me)
            Case "MIS088", "MIS089"         ' PO Periodic
                ReportName = POFxn.GetPOTypeDescr(POTypes) & " " & IIf(RepID = "MIS089", "Growth", "Periodic") & " Comparison"
                'objReport = New POPeriodicComparison(Me)
                objReport = New POPeriodicComparisonV2(Me)
            Case "MISACNL01"
                objReport = New AgentCommissionNoteListing(Me)
            Case "MISCCL01"
                objReport = New CommissionForCustomer(Me)
            Case "MIS090"           ' Vendor Evaluation
                ReportName = "Vendor Evaluation"
                objReport = New VendorEvaluation(Me)

            Case "MIS099"         ' SKU Yearly Statement
                ReportName = "SKU Yearly Statement"
                objReport = New SKUYearlyStatementV2(Me)

            Case "MIS098"         ' Work Completion Detail
                ReportName = "Work Completion Detail"
                objReport = New WorkCompletionDetailV2(Me)

            Case "MIS095"         ' Customer PO 5 Year Comparison
                ReportName = "Customer PO 5 Year Comparison"
                objReport = New PO5YearComparison(Me)

            Case "MIS_ST"         ' Shipment Tracking Graphical Report (for Indian Inc)
                ReportName = "Shipment Tracking Graphical Report"
                objReport = New ShipmentTrackingGraphicalReport(Me)

            Case "MIS055"         ' Vendor Performance
                ReportName = "Vendor Performance"
                objReport = New VendorPerformance(Me)

            Case "MIS219"         ' PO Activity Ageing
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Activity Ageing"
                objReport = New POActivityAgeing(Me)

            Case "MIS219N"              ' Customer PO Not Allocated / TNA Not Generated Count - MIS
                ReportName = "Selection Criteria - Customer PO - Pending to Process"
                objReport = New POStatusCount(Me)

            Case "MIS220"         ' PO Rejection Count
                blnHasGraph = True
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Rejection Count"
                objReport = New PORejectionCount(Me)

            Case "MIS217ITEM"         ' Customer PO Tracking Statement (Item Wise)
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Tracking Statement (Item Wise)"
                objReport = New POTrackingStatement_ItemWise(Me)

            Case "MIS230"         ' PO Production Planning
                ReportName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Production Planning"
                objReport = New POProductionPlanning(Me)

            Case "STK078", "STK079"           ' Stock Ledger
                ReportName = "Stock Ledger" & IIf(RepID = "STK079", "- RM", "")
                objReport = New StockReports(Me)

            Case "STK090"           ' Stock Material Tracking
                ReportName = "Material Tracking"
                objReport = New StockReports(Me)

            Case "STK080", "STK083"           ' Location wise Stock
                ReportName = "Stock in-hand" & IIf(RepID = "STK083", " - RM", "") & "(Location wise)"
                objReport = New StockReports(Me)

            Case "STK086", "STK087"           ' Min Level Stock
                ReportName = "Min Level Stock" & IIf(RepID = "STK086", " - FG", " - RM")
                objReport = New StockReports(Me)
            Case "STK088", "STK089"           ' Min Level Stock
                ReportName = IIf(RepID = "STK088", "Items Not Recevied On Target Date", "Material Not Recevied On Target Date")
                objReport = New StockReports(Me)
            Case "STK081", "STK084"           ' Stock - Age Analysis
                ReportName = "Stock - Age Analysis" & IIf(RepID = "STK079", "- RM", "")
                objReport = New StockReports(Me)

            Case "MISQVSPO"                   ' Quatation VS Customer PO Count
                ReportName = "Quatation VS " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Count"
                objReport = New QuotationVSPO(Me)

            Case "MIS_MRP01"                   ' Quatation VS Customer PO Count
                ReportName = "MRP VS Production"
                objReport = New MRPVSProduction(Me)

            Case "MIS_MRP27"                   ' MRP Profitability Report (POValue VS MRP Cost)
                ReportName = "MRP Profitability Report"
                objReport = New MRPProfitability(Me)

            Case "MIS_WIP"                   ' WIP (Work in Progress) - Production Module
                ReportName = "WIP"
                objReport = New WIP(Me)

            Case "MIS_VenQuot"                   ' Vendor Quotation
                ReportName = "Vendor Quotation Listing"
                objReport = New VendorQuotation(Me)

            Case "MIS_ENQ01"         ' 
                ReportName = "Enquiry VS Quotation "
                objReport = New EnquiryVSQuotation(Me, Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~09~15")))

            Case "MISItemStatus"               ' Item/Material Status Summary Report For Production Module Done By Amit Tiwari On 31-Mar-2015
                ReportName = "Item Status Report"
                objReport = New ItemStatusSummary(Me)

            Case "MIS_CashReq"               ' Cash Requirement on 18 May 2015 by Mohit
                ReportName = "Cash Requirement"
                objReport = New CashRequirement(Me)

            Case "MIS_MatLoss"               ' Material Loss Report  - added on 22 May 2015 by Mohit
                ReportName = "Material Loss Report"
                objReport = New MaterialLoss(Me)
            Case "MIS_CASHFLOWCOMP"               ' Cash Flow of company  - added on 03-Jul-2015 by Vinay
                ReportName = "Cash Flow of company"
                objReport = New CashFlow(Me)
            Case "MIS_CASHFLOWAGENT"               ' Cash Flow of Agent  - added on 06-Jul-2015 by Vinay
                ReportName = "Cash Flow of Agent"
                objReport = New CashFlow(Me, True)
            Case Else
                ReportName = ""

        End Select

        LoadConfigSetting(strURepID)
    End Sub
#End Region

#Region " Simulate User "
    Public ReadOnly Property UserID() As String
        Get
            UserID = strUserID
        End Get
    End Property
    Public ReadOnly Property ContactID() As String
        Get
            ContactID = strContactID
        End Get
    End Property
    Public ReadOnly Property AssoContactID() As String
        Get
            AssoContactID = strAssoContactID
        End Get
    End Property
    Public ReadOnly Property ContactType() As Int16
        Get
            ContactType = intContactType
        End Get
    End Property
    Public ReadOnly Property IsSrMgmt() As Boolean
        Get
            IsSrMgmt = blnIsSrMgmt
        End Get
    End Property
    Private Sub SetLoggedInUser()
        strUserID = CommonFxn.User.ID
        strContactID = CommonFxn.User.ContactID
        strAssoContactID = CommonFxn.User.AssoContactID
        intContactType = CommonFxn.User.ContactType
        blnIsSrMgmt = CommonFxn.User.IsSrMgmt
    End Sub
    Public Sub SetUserValues(ByVal strpUserID As String)
        ' If User is same
        If strpUserID = strUserID Then Exit Sub

        ' If user is the logged-in User
        If strpUserID = CommonFxn.User.ID Then
            SetLoggedInUser()
            Exit Sub
        End If

        ' If Other than Logged-in, Set ContactType, ContactID, and AssoContactID
        Dim str0SQL As String
        Dim ds0 As DataSet

        str0SQL = " Select um.pUserID, Convert(int,ISNULL(ah.AssociateTypeID,'0')) As ContactType, " & _
            " ISNULL(um.fContactID,'') As fContactID, ISNULL(um.fCommunityID,'') As fAssoContactID, " & _
            " (Select Count(*) From SubTeamHdr sh Inner Join SubTeamDtl st on st.SubTeamHdrID = sh.pRowID " & _
            "       Where Convert(int, sh.UserType) = 5 And st.UserID = um.pUserID) As IsSrMgmt " & _
            " From UserMaster um " & _
            " Left Join AssoHeader ah on ah.pRowID = um.fContactID " & _
            " where um.pUserID = '" & strpUserID & "'  "
        ds0 = CommonFxn.GetData(str0SQL)
        If ds0.Tables(0).Rows.Count < 1 Then Exit Sub

        strUserID = ds0.Tables(0).Rows(0).Item("pUserID")
        strContactID = ds0.Tables(0).Rows(0).Item("fContactID")
        strAssoContactID = ds0.Tables(0).Rows(0).Item("fAssoContactID")
        intContactType = ds0.Tables(0).Rows(0).Item("ContactType")
        blnIsSrMgmt = ds0.Tables(0).Rows(0).Item("IsSrMgmt") > 0
    End Sub
#End Region

#Region " Constants & Declarations "
    Public Status As enumStatus
    Public DataProcessed, DataToProcess As Integer
    Public ProcessMessage As String
    Public Enum enumStatus
        Inprogress = 0
        Completed = 1
        ErrorInProcessing = -1
        NoData = -2
    End Enum
#End Region

    Public Sub GenerateReport(Optional ByVal blnFilterApplicable As Boolean = False)
        ' -- Pre-procesing ----------------------------------------------
        DataProcessed = 0 : Status = enumStatus.Inprogress
        ' ---------------------------------------------------------------

        ' -- Process Report ---------------------------------------------
        Try
            MakeFileInitate(OpenMode)
            objReport.GenerateMISReport()
            MakeFilePost(OpenMode)
        Catch ex As Exception
            ProcessMessage = "The Report is yet not implemented."
            Exit Sub
        End Try
        ' ---------------------------------------------------------------
        If OpenMode >= 5 And Not Status = enumStatus.NoData Then fw1.Close()
        'Some values are not showing in MIS076 report after downloading as excell or word
        'following if block rewrite file with missing values
        If (Trim(RepID) = "MIS076" AndAlso InStr("_8_9_6_", "_" & OpenMode & "_") > 0) Then
            Try
                objReport.FormatReportHeaderForDownload(ReportFilePath & ReportFileName)
            Catch ex As Exception

            End Try
        End If

        ' -- Post-processing --------------------------------------------
        Select Case Status
            Case enumStatus.NoData
                ProcessMessage = "There is no data for the criteria selected."
                If InStr("--6--8--", Val(OpenMode)) < 1 Then
                    PutValue(OpenMode, "<table width='100%' >")
                    PutValue(OpenMode, "<tr>")
                    PutValue(OpenMode, "<td width='100%' align='center' valign='middle' >")
                    PutValue(OpenMode, "<img src='../sysImages/frown.gif' alt='No Records Found'/>")
                    PutValue(OpenMode, "</td>")
                    PutValue(OpenMode, "</tr>")
                    PutValue(OpenMode, "<tr>")
                    PutValue(OpenMode, "<td width='100%' align='center' valign='middle' >")
                    PutValue(OpenMode, "<abbr class='questext2Big Bold'>&nbsp;&nbsp;No record found " & IIf(blnFilterApplicable, "for your Selection Criteria, please check <a href='javascript:OpenReportForm(0,0,0)'>   filter  </a> option.", ".") & "</abbr>")
                    PutValue(OpenMode, "</td>")
                    PutValue(OpenMode, "</tr>")
                    PutValue(OpenMode, "</table>")
                    If OpenMode >= 5 Then fw1.Close()
                End If
            Case enumStatus.ErrorInProcessing
                If Trim(ProcessMessage) = "" Then ProcessMessage = "There is some error in processing the data."
            Case Else
                Status = enumStatus.Completed
        End Select
        DataProcessed = DataToProcess
        ' ---------------------------------------------------------------
        ' If OpenMode >= 5 Then fw1.Close()
    End Sub

#Region " Report Generation - Support Functions "
    Private Sub LoadConfigSetting(ByVal strURepID0 As String)
        If Trim(strURepID0) = "" Then Exit Sub

        ' ============ Get Data for the Previously Configured Report ==============================================
        Dim strQry As String
        Dim ds0 As DataSet
        strQry = " Select RepName, ReportFooter " & _
            " From UserReports " & _
            " Where pRowID = '" & Trim(strURepID0) & "' "
        ds0 = CommonFxn.GetData(strQry)
        If ds0.Tables(0).Rows.Count > 0 Then
            ReportName = ds0.Tables(0).Rows(0).Item("RepName")
            ReportFooter = ds0.Tables(0).Rows(0).Item("ReportFooter")
        End If
        ' =========================================================================================================
    End Sub

    Public Sub PutValue(ByVal intReportMode As Integer, ByVal strString As String)
        If intReportMode = 0 Then
            HttpContext.Current.Response.Write(strString)
        Else
            fw1.WriteLine(strString)
        End If

    End Sub
    Public Sub WriteStyles()

        fw1.WriteLine("<style>")

        fw1.WriteLine("BODY {")
        fw1.WriteLine("BACKGROUND-COLOR: white;")
        fw1.WriteLine("FONT-FAMILY: Verdana, Helvetica, sans-serif;")
        fw1.WriteLine("FONT-SIZE: 11px;")
        fw1.WriteLine("FONT-WEIGHT: normal;")
        fw1.WriteLine("LETTER-SPACING: normal;")
        fw1.WriteLine("TEXT-TRANSFORM: none;")
        fw1.WriteLine("WORD-SPACING) : normal;")
        fw1.WriteLine("}")

        fw1.WriteLine("TD {")
        fw1.WriteLine("font-size: x-small; ")
        fw1.WriteLine("font-family: Verdana, Arial; ")
        fw1.WriteLine("text-decoration: none; ")
        fw1.WriteLine("}")

        fw1.WriteLine(" .GroupHead {")
        fw1.WriteLine("background-color:#26966c;")
        fw1.WriteLine("color:white;")
        fw1.WriteLine("font-family: Verdana, Arial, Helvetica, sans-serif;")
        fw1.WriteLine("font-size: 11px;")
        fw1.WriteLine("font-weight: bold;")
        fw1.WriteLine("}")

        fw1.WriteLine(".GroupBorderTop {")
        fw1.WriteLine("border-top: #26966c 1px solid;")
        fw1.WriteLine("}")
        fw1.WriteLine(" .GroupBorderLeft {")
        fw1.WriteLine("border-left: #26966c 1px solid;")
        fw1.WriteLine("}")
        fw1.WriteLine(".GroupBorderRight {")
        fw1.WriteLine("border-right: #26966c 1px solid;")
        fw1.WriteLine("}")
        fw1.WriteLine(".GroupBorderBottom {")
        fw1.WriteLine("border-Bottom: #26966c 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".questions {")
        fw1.WriteLine("color:#333333;")
        fw1.WriteLine("text-decoration:none;")
        fw1.WriteLine("font-size:11px;")
        fw1.WriteLine("}")

        fw1.WriteLine(" .silver {")
        fw1.WriteLine("background-color:#e2e2e2;")
        fw1.WriteLine("}")

        fw1.WriteLine(" .Bold {")
        fw1.WriteLine("font-weight:bold;")
        fw1.WriteLine("}")
        '    XXSmall
        fw1.WriteLine(".XXSmall {")
        fw1.WriteLine("font-size:xx-small;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderLeftWhite {")
        fw1.WriteLine("border-left: white 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderLeft {")
        fw1.WriteLine("border-left: #e2e2e2 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderRightWhite {")
        fw1.WriteLine("border-right: white 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderRight {")
        fw1.WriteLine("border-right: #e2e2e2 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderTop {")
        fw1.WriteLine("border-Top: #e2e2e2 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderBottom {")
        fw1.WriteLine("border-Bottom: #e2e2e2 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine("</style>")

    End Sub
    Private Sub MakeFileInitate(ByVal intMode As Integer)
        If intMode < 5 Then Exit Sub

        ReportFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
        If intMode = 8 Then
            ReportFileName = Replace(Replace(ReportName, "\", "_"), "/", "_") & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            ''If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then ReportFileName &= "x"
            '  Open a File Stream
            If InStr("__MIS016__MIS217__MIS217ITEM__", "_" & RepID & "_") < 1 Then fw1 = System.IO.File.CreateText(ReportFilePath & ReportFileName) '' XLS Object
        Else
            ReportFileName = Replace(Replace(ReportName, "\", "_"), "/", "_") & "_" & Format(Now, "yyyyMMddhhmmss")
            If intMode = 6 Or intMode = 9 Or intMode = 11 Then
                ReportFileName &= IIf(intMode = 9, ".doc", ".xls")
                '' If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then ReportFileName &= "x"
            ElseIf intMode = 10 Then
                ReportFileName &= ".xml"
            Else : ReportFileName &= ".html"
            End If
            '  Open a File Stream
            If intMode <> 11 Then fw1 = System.IO.File.CreateText(ReportFilePath & ReportFileName)
        End If

        If InStr("--7--9--", Val(intMode)) > 0 Then
            PutValue(intMode, "<html><title>" & ReportName & "</title><HEAD>")
            WriteStyles()
            PutValue(intMode, "</head><body style='margin-left:0;margin-right:0;margin-top:0;margin-bottom:0'>")

            PutValue(intMode, "<table cellSpacing='0' cellPadding='1' border='0' width='100%'>")
            PutValue(intMode, "<tr class='GroupHead' height='22'>")
            PutValue(intMode, "<td colspan='2' valign='bottom' align='left' nowrap>&nbsp;" & ReportName & "&nbsp;</td>")
            PutValue(intMode, "</table>")
        End If


    End Sub
    Public Sub MakeFileXML(ByVal intMode As Integer, ByVal dtTemp As DataTable)
        If intMode <> 10 Then Exit Sub
        dtTemp.WriteXml(ReportFilePath & ReportFileName, XmlWriteMode.WriteSchema)
        Exit Sub
    End Sub
    Private Sub MakeFilePost(ByVal intMode As Integer)
        ' Report Footer
        If Trim(ReportFooter) <> "" Then
            If intMode = 6 Then   'CSV
                PutValue(intMode, Replace(Trim(ReportFooter), vbTab, " "))
            Else ' Not CSV 
                PutValue(intMode, "<TABLE cellSpacing='0' cellPadding='1' border='0'>")
                PutValue(intMode, "<tr>")
                PutValue(intMode, "<td valign='bottom' class='BorderTopSilver BorderLeft BorderRight BorderBottom questions' align='Left'>")
                PutValue(intMode, Replace(Replace(Replace(Trim(ReportFooter), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "") & "&nbsp;")
                PutValue(intMode, "</td></td></table>")
            End If
        End If
        If intMode < 5 Then Exit Sub
        'fw1.Close()

    End Sub
#End Region

#Region " PO Views "
    Public Function GetPOMISView(ByVal iReportType As Integer, ByVal iOrdBookOn As Integer, ByVal iShipTgtOn As Integer, ByVal intShipToOn As Integer, Optional ByVal ShipmentBreakUp As Boolean = False, Optional ByVal StartDate As String = "", Optional ByVal EndDate As String = "") As String
        Dim strShipView, strMISView, strOrdBookDate, strShipTgtDate As String
        strShipView = GetPOShippedView(intShipToOn, ShipmentBreakUp, StartDate, EndDate)

        ' -- Date Field ----------------------------------------------------
        strOrdBookDate = GetDateField(0, iOrdBookOn)
        strShipTgtDate = GetDateField(1, iShipTgtOn)
        ' ------------------------------------------------------------------

        strMISView = ""
        ' ----- Open -------------------------------------------------------
        If InStr("__50__65__80__", "_" & Format(iReportType, "00") & "_") < 1 Then
            strMISView &= IIf(Trim(strMISView) = "", "", " UNION  ") & _
                " SELECT POHdr.pRowID AS POID, POItemHdr.pRowID AS POItemHdrID, " & _
                "	0 AS Status, " & strOrdBookDate & " AS OrdBookDt, " & _
                "	(POItemHdr.Qty - ISNULL(POShip.ShippedQty, 0)) AS Qty, " & _
                "	((POItemHdr.Qty - ISNULL(POShip.ShippedQty, 0)) * ISNULL(POItemHdr.AvgPrice, POItemHdr.Price)) AS Value, " & _
                "	((POItemHdr.Qty - ISNULL(POShip.ShippedQty, 0)) * ISNULL(POItemHdr.LDP,0)) AS LDPValue, " & _
                "	" & strShipTgtDate & " AS Dt " & _
                " FROM POItemHdr " & _
                " INNER JOIN POHdr ON POHdr.pRowID = POItemHdr.POID " & _
                " LEFT JOIN (" & strShipView & ") POShip on POShip.POItemHdrID = POItemHdr.pRowID " & _
                " WHERE CONVERT(int, POHdr.Status) IN (0, 20) AND POItemHdr.Status IN (0, 20) " & _
                "       AND POItemHdr.Qty > ISNULL(POShip.ShippedQty, 0) "

        End If
        ' ------------------------------------------------------------------

        ' ----- Cancelled --------------------------------------------------
        If InStr("__50__75__", "_" & Format(iReportType, "00") & "_") > 0 Then
            strMISView &= IIf(Trim(strMISView) = "", "", " UNION  ") & _
                " SELECT POHdr.pRowID AS POID, POItemHdr.pRowID AS POItemHdrID, " & _
                "	50 AS Status, " & strOrdBookDate & " AS OrdBookDt, " & _
                "	(POItemHdr.Qty - ISNULL(POShip.ShippedQty, 0)) AS Qty, " & _
                "	((POItemHdr.Qty - ISNULL(POShip.ShippedQty, 0)) * ISNULL(POItemHdr.AvgPrice, POItemHdr.Price)) AS Value, " & _
                "	((POItemHdr.Qty - ISNULL(POShip.ShippedQty, 0)) * ISNULL(POItemHdr.LDP,0)) AS LDPValue, " & _
                "   Dt = (CASE WHEN POItemHdr.recDt < POHdr.recDt THEN POHdr.recDt ELSE POItemHdr.recDt END) " & _
                " FROM POItemHdr " & _
                " INNER JOIN POHdr ON POHdr.pRowID = POItemHdr.POID " & _
                " LEFT JOIN (" & strShipView & ") POShip on POShip.POItemHdrID = POItemHdr.pRowID " & _
                " WHERE (CONVERT(int, POHdr.Status) IN (" & IIf(iReportType = 50, "50", "50, 65") & ") OR POItemHdr.Status IN (" & IIf(iReportType = 50, "50", "50, 65") & ")) " & _
                "       AND POItemHdr.Qty > ISNULL(POShip.ShippedQty, 0) "
            'Old SQL Query 25AUG15 BY DK(Reason Difference Between Columnar and Purchase Order Periodic Comparison Report)
            '" WHERE (CONVERT(int, POHdr.Status) IN (50, 65) OR POItemHdr.Status IN (50, 65)) " & _
        End If
        ' ------------------------------------------------------------------

        ' ----- Shipped ----------------------------------------------------
        If InStr("__11__50__", "_" & Format(iReportType, "00") & "_") < 1 Then
            strMISView &= IIf(Trim(strMISView) = "", "", " UNION  ") & _
                " SELECT POHdr.pRowID AS POID, POItemHdr.pRowID AS POItemHdrID, " & _
                "	65 AS Status, " & strOrdBookDate & " AS OrdBookDt, " & _
                " 	ISNULL(POShip.ShippedQty, 0) AS Qty, ISNULL(POShip.ShippedValue, 0) AS Value, " & _
                "   ISNULL(POShip.ShippedQty, 0) * ISNULL(POItemHdr.LDP,0) As LDPValue, " & _
                " 	POShip.ShipDate AS Dt " & _
                " FROM POItemHdr " & _
                " INNER JOIN POHdr ON POHdr.pRowID = POItemHdr.POID " & _
                " INNER JOIN (" & strShipView & ") POShip on POShip.POItemHdrID = POItemHdr.pRowID " & _
                " WHERE ISNULL(POShip.ShippedQty, 0) > 0 AND POShip.ShipDate IS NOT NULL "
            '----Short Shipment------By DK(12AUG15)
            If Val(iReportType) = 80 Then strMISView &= " And ISNULL(POShip.ShippedQty, 0)>0 AND POItemHdr.Qty > ISNULL(POShip.ShippedQty, 0) "
        End If
        ' ------------------------------------------------------------------
        Return strMISView
    End Function
    Public Function GetPOShippedView(ByVal intShipToOn As Integer, Optional ByVal ShipmentBreakUp As Boolean = False, Optional ByVal StartDate As String = "", Optional ByVal EndDate As String = "") As String
        Dim strView, strDateField As String

        strDateField = GetDateField(2, intShipToOn)

        If (ShipmentBreakUp = False) Then
            strView = " SELECT POItemHdr.POID, POItemHdr.pRowID As POItemHdrID, SUM(ISNULL(iDtl.ShippedQty, 0)) AS ShippedQty, " & _
                " SUM(ISNULL(iDtl.ShippedQty * ISNULL(iDtl.AvgPrice,iDtl.NetPrice), 0) * (Case When ISNULL(iHdr.InvValueForMIS,0) > 0 And iHdr.vGoodsValue > 0 Then iHdr.vInvoiceValue / iHdr.vGoodsValue Else 1 End)) AS ShippedValue, " & _
                " Max(" & strDateField & ") As ShipDate " & _
                " FROM POItemHdr " & _
                " Inner Join InvoicePODtl iDtl ON iDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join InvoiceHdr iHdr ON iHdr.pRowID = iDtl.InvHdrID And iHdr.Status <> 50 " & _
                "               " & IIf(intShipToOn > 2, "", "And iHdr.Status = 20") & " " & _
                " " & IIf(intShipToOn > 1, "Left", "Inner") & " Join VesselAWBDtl iAwb ON iAwb.pRowID = iHdr.AWBNo " & _
                " " & IIf(intShipToOn > 1, "Left", "Inner") & " Join VesselHeader vsl ON vsl.pRowID = iAwb.VesselHdrID " & _
                " Where 1=1 " & _
                IIf(Trim(StartDate) <> "" AndAlso Trim(EndDate) <> "", " And " & strDateField & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(StartDate, DateFormat) & " " & _
                " And DateAdd(d, -1, " & strDateField & " ) < " & CommonFxn.DateCheck.GetStr2DateToSave(EndDate, DateFormat) & " ", "") & _
                " Group by POItemHdr.POID, POItemHdr.pRowID "
        Else
            strView = " SELECT POItemHdr.POID, POItemHdr.pRowID As POItemHdrID, ISNULL(iDtl.ShippedQty, 0) AS ShippedQty, " & _
                " ISNULL(iDtl.ShippedQty * ISNULL(iDtl.AvgPrice,iDtl.NetPrice), 0) * (Case When ISNULL(iHdr.InvValueForMIS,0) > 0 And iHdr.vGoodsValue > 0 Then iHdr.vInvoiceValue / iHdr.vGoodsValue Else 1 End) AS ShippedValue, " & _
                " CASE ISNULL(ah.ShipmentActual,4) " & _
                "   WHEN 0 THEN ISNULL(vsl.ActETD,vsl.recDt) " & _
                "   WHEN 1 THEN ISNULL(iAwb.AWBDate,iAwb.recDt) " & _
                "   WHEN 2 THEN iHdr.recDt " & _
                "   WHEN 3 THEN ISNULL(iHdr.ExFactoryDt,iHdr.recDt) " & _
                "   WHEN 4 THEN ISNULL(iHdr.GoodRecDt,iHdr.recDt) " & _
                "   WHEN 5 THEN ISNULL(iHdr.DcoumentRecDt,iHdr.recDt)" & _
                " ELSE ISNULL(iHdr.GoodRecDt,iHdr.recDt) END AS ShipDate " & _
                " FROM POItemHdr " & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID" & _
                " Inner Join AssoHeader ah on ah.pRowID = POHdr.CustomerID" & _
                " Inner Join InvoicePODtl iDtl ON iDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join InvoiceHdr iHdr ON iHdr.pRowID = iDtl.InvHdrID And iHdr.Status <> 50 " & _
                "               " & IIf(intShipToOn > 2, "", "And iHdr.Status = 20") & " " & _
                " " & IIf(intShipToOn > 1, "Left", "Inner") & " Join VesselAWBDtl iAwb ON iAwb.pRowID = iHdr.AWBNo " & _
                " " & IIf(intShipToOn > 1, "Left", "Inner") & " Join VesselHeader vsl ON vsl.pRowID = iAwb.VesselHdrID "
        End If
        Return strView
    End Function
    Public Function GetDateField(ByVal iDateType As Integer, ByVal iDateID As Integer)
        Dim strDateField As String
        strDateField = ""

        ' -- Date Field ----------------------------------------------------
        Select Case iDateType
            Case 1                  '' 1 - Shipment Target Date
                If iDateID = 18 Then        ' 18 - Shipment Target Date
                    strDateField = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                ElseIf iDateID = 17 Then    ' 17 - ETD
                    strDateField = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                ElseIf iDateID = 15 Then    ' 15 - Latest Delivery Date
                    strDateField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                ElseIf iDateID = 14 Then    ' 14 - Ext. Delivery Date
                    strDateField = "POItemHdr.ExtendedDt"
                ElseIf iDateID = 13 Then    ' 13 - Ex-Factory
                    strDateField = "POItemHdr.ExFactory"
                ElseIf iDateID = 12 Then    ' 12 - Confirmed for
                    strDateField = "POItemHdr.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strDateField = "POItemHdr.DeliveryDt"
                End If

            Case 2                  '' 2 - Actual Ship Date
                If iDateID = 6 Then        ' 6 - Commission Note Date
                    strDateField = "DNHdr.DNDt"
                ElseIf iDateID = 5 Then        ' 5 - Invoice Document Receiving Date
                    strDateField = "iHdr.DcoumentRecDt"
                ElseIf iDateID = 4 Then        ' 5 - Invoice Document Receiving Date
                    strDateField = "iHdr.GoodRecDt"
                ElseIf iDateID = 3 Then        ' 5 - Invoice Document Receiving Date
                    strDateField = "iHdr.ExFactoryDt"
                ElseIf iDateID = 2 Then        ' 5 - Invoice Document Receiving Date
                    strDateField = "iHdr.recDt"
                ElseIf iDateID = 1 Then        ' 5 - Invoice Document Receiving Date
                    strDateField = "iAwb.AWBDate"
                Else
                    strDateField = "vsl.ActETD"
                End If

            Case Else               '' 0 - Order Booking Date
                If iDateID > 90 Then        ' 99 - Order Entry Date
                    strDateField = "POHdr.recAddDt"
                ElseIf iDateID > 1 Then     ' 2 - Buyer PO Date
                    strDateField = "ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recDt))"
                Else                                        ' 1 - Receipt Date
                    strDateField = "ISNULL(POHdr.ReciptDate, POHdr.recDt)"
                End If
        End Select
        ' ------------------------------------------------------------------
        Return strDateField
    End Function
#End Region

#Region " Get X Value Functions "
    Public Function GetXValue(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i, iVal As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(POHdr.CustomerID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValueID = "ISNULL(POHdr.DeptID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.DeptID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "

            Case 3              ' Buyer
                strXValueCaption = "Buyer"
                If intRowIdx1 <> 1 AndAlso intRowIdx2 <> 1 AndAlso Val(FrontObject.RetrieveInfo("AssoHeader", "CONVERT(INT,AssociateTypeID) = 1", "COUNT(*)")) > 1 Then
                    strXValueDs &= "(CASE WHEN ISNULL(POHdr.BuyerID,'') = '' Then '' ELSE ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - ' END) + "
                End If
                strXValueID = "ISNULL(POHdr.BuyerID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.BuyerID "

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(POHdr.VendorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID "

            Case 12             ' Vendor Contact
                strXValueCaption = "Vendor Contact"
                If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(POHdr.VendorID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.MerchID "

            Case 14             ' Vendor Location
                strXValueCaption = "Vendor Location"
                strXValueID = "ISNULL(fk" & i & "1.pRowID,ISNULL(fk" & i & "1b.pRowID,''))"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,ISNULL(fk" & i & "1b.DisplayName,'[In House]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AssoMainID = '02' AND fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = QRHdr.VendorAddress " & _
                    " Left Join AssoAddress fk" & i & "1b on fk" & i & "1b.AssoMainID = '02' AND fk" & i & "1b.AssoID = fk" & i & "0.pRowID And fk" & i & "1b.AddrType = '01' "

            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Zone not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '02' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID "

            Case 21             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01"))
                strXValueID = "ISNULL(POHdr.TeamID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID "

            Case 22             ' Team Coordinator
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(fk" & i & "0.CoUserID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID " & _
                    " Left Join UserMaster fk" & i & "1 on fk" & i & "1.pUserID = fk" & i & "0.CoUserID "

            Case 23             ' M R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))
                strXValueID = "ISNULL(POHdr.MRTeam,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.MRTeam "

            Case 24             ' Q R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"))
                strXValueID = "ISNULL(POHdr.QRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QRID "

            Case 25             ' L R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"))
                strXValueID = "ISNULL(POHdr.LRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.LRID "

            Case 26             ' Q P A
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"))
                strXValueID = "ISNULL(POHdr.QPAID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QPAID "

            Case 28            ' Inspector
                strXValueCaption = "Quality Inspector"
                strXValueID = "ISNULL(POTnA.SubTeamMemberID,ISNULL(fk" & i & "1.pRowID,''))"
                strXValueDs = "ISNULL(fk" & i & "0a.UserName,ISNULL(fk" & i & "1.UserName,'[Inspector not Specified]'))"
                strXValJoinON &= " Left Join SubteamDetail fk" & i & "0a on fk" & i & "0a.pRowID = POTnA.SubTeamMemberID " & _
                    " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POTnA.SubTeamID " & _
                    " Left Join SubteamDetail fk" & i & "1 on fk" & i & "1.SubTeamHdrID = fk" & i & "0.pRowID AND fk" & i & "1.UserID = fk" & i & "0.HeadUserID "

            Case 29            ' Responsibility
                strXValueCaption = "Responsibility"
                strXValueID = "ISNULL(fk" & i & "0.HeadUserID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[Responsibiity not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POTnA.SubTeamID "


            Case 30             ' Season + Part
                strXValueCaption = "Season + Part"
                strXValueID = "ISNULL(POHdr.SeasonID,'') + ')SI(' + ISNULL(fk" & i & "1.IntroCode2,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]') + (CASE WHEN ISNULL(fk" & i & "1.IntroCode2,'') = '' THEN '' ELSE ' - ' + ISNULL(fk" & i & "1.IntroCode2,'') END)"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.SeasonID " & _
                        " Left Join ItemMst fk" & i & "1 on fk" & i & "1.pRowID = POItemDtl.ItemID "

            Case 31             ' Season
                strXValueCaption = "Season"
                strXValueID = "ISNULL(POHdr.SeasonID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.SeasonID "

            Case 32             ' Price Term
                strXValueCaption = "Price Terms"
                strXValueID = "ISNULL(POHdr.PriceTermID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Price Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.PriceTermID "

            Case 33             ' Payment Term
                strXValueCaption = "Payment Terms"
                strXValueID = "ISNULL(POHdr.PaymentID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Payment Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.PaymentID "

            Case 34             ' Shipment Terms
                strXValueCaption = "Shipment Terms"
                strXValueID = "ISNULL(POHdr.ShipmentTerms,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Shipment Terms Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.ShipmentTerms "

            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "2.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                'If intRowIdx1 <> 36 And intRowIdx2 <> 36 Then strXValueDs &= "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]') +' - '+ "
                strXValueID = "ISNULL(fk" & i & "1.chrVal3,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 38           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(fk" & i & "1.pGenRowID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID "

            Case 39           ' Item Ref No.
                strXValueCaption = "Item Ref"
                strXValueID = "ISNULL(POItemHdr.ItemID,'')"
                strXValueDs = "(CASE WHEN ISNULL(POItemHdr.CustomerItemRef,'') <> '' THEN ISNULL(POItemHdr.CustomerItemRef,'') ELSE ISNULL(POItemHdr.ItemSet,'') END)"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID "

            Case 40           ' Item Repeat Status
                strXValueCaption = "Item Status"
                strXValueID = "(CASE WHEN ISNULL(POItemHdr.ItemRepeat,dbo.IsSKURepeat(POItemHdr.pRowID)) > 0 THEN 'REPEAT' ELSE 'NEWITEM' END)"
                strXValueDs = "(CASE WHEN ISNULL(POItemHdr.ItemRepeat,dbo.IsSKURepeat(POItemHdr.pRowID)) > 0 THEN 'Repeat Item' ELSE 'New Item' END)"

            Case 41           ' Ship Via
                strXValueCaption = "Ship Via"
                strXValueID = "ISNULL(POItemHdr.ShipModeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Ship Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.ShipModeID "

            Case 42           ' Port of Loading
                strXValueCaption = "Port of Loading"
                strXValueID = "ISNULL(POItemHdr.PortofLoadingID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Port of Loading not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.PortofLoadingID "

            Case 43           ' Port of Discharge
                strXValueCaption = "Port of Discharge"
                strXValueID = "ISNULL(POItemHdr.PortOfDischargeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Port of Discharge Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.PortOfDischargeID "

            Case 46           ' Brand
                strXValueCaption = "Brand"
                strXValueID = "ISNULL(ItemMst.BrandID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Brand not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.BrandID "

            Case 47           ' Theme
                strXValueCaption = "Theme"
                strXValueID = "ISNULL(ItemMst.ThemeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Theme not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.ThemeID "

            Case 48           ' Classification
                strXValueCaption = "Classification"
                strXValueID = "ISNULL(ItemMst.ClassificationID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Classification not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.ClassificationID "

            Case 51           ' Base Material Category
                strXValueCaption = "Material Category"
                strXValueID = "ISNULL(fk" & i & "1.CategoryID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.CategoryDs,'[Material Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 52           ' Base Material
                strXValueCaption = "Base Material"
                strXValueID = "ISNULL(fk" & i & "0.BaseMatID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.ItemDescr,'[Base Material not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 53           ' Production Route
                strXValueCaption = "Production Route"
                strXValueID = "ISNULL(fk" & i & "0.TnAID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.ProdRoute,'[Production Route not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " left join TnAMasterRoute fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.TnAID "

            Case 54           ' Composition
                strXValueCaption = "Composition"
                strXValueID = "ISNULL(fk" & i & "0.ComposID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Composition not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ComposID "

            Case 55           ' Quota Category
                strXValueCaption = "Quota Category"
                strXValueID = "ISNULL(fk" & i & "0.QCatgID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Quota Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.QCatgID "

            Case 56           ' Order Type
                strXValueCaption = "Order Type"
                strXValueID = "ISNULL(POHdr.OrderType,0)"
                strXValueDs = "(Case POHdr.OrderType When 2 Then 'Promotional' When 1 Then 'Repeat' Else 'Initial' End)"

            Case 57           ' PO Level
                strXValueCaption = "PO Level"
                strXValueID = "ISNULL(POHdr.POLevelID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[PO Level not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.POLevelID "

            Case 58           ' Color Code
                strXValueCaption = "Color Code"
                strXValueID = "ISNULL(POHdr.ColorID,2)"
                strXValueDs = "(Case POHdr.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End)"

            Case 59           ' Project Name
                strXValueCaption = "Project Name"
                strXValueID = "ISNULL(POHdr.ProjectName,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Project Name not Specified]')"
                '' intAddonJoin = 3
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.ProjectName "

            Case 60              ' Company 
                strXValueCaption = "Company "
                strXValueID = "ISNULL(POHdr.CompanyId,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Company not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CompanyID "

            Case 65           ' Item Ref No. + Item Descr
                strXValueCaption = "Item Ref"
                strXValueID = "ISNULL(POItemHdr.ItemID,'')"
                strXValueDs = "(CASE WHEN ISNULL(POItemHdr.CustomerItemRef,'') <> '' THEN ISNULL(POItemHdr.CustomerItemRef,'') ELSE ISNULL(POItemHdr.ItemSet,'') END) + '- '+ (CASE WHEN ISNULL(fk" & i & "0.ItemBriefDescr,'')='' THEN ISNULL(fk" & i & "0.ItemDescr,'') ELSE ISNULL (fk" & i & "0.ItemBriefDescr,'') END )"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID "


            Case 77             ' Cancellation Reason
                strXValueCaption = "Cancellation Reason"
                strXValueID = "(Case POItemHdr.Status When 50 Then ISNULL(POItemHdr.POItemCancelReasonID,'') Else ISNULL(POHdr.POCancelReasonID,'') End)"
                strXValueDs = "(Case POItemHdr.Status When 50 Then ISNULL(fk" & i & "0.MainDescr,POItemHdr.POItemCancelReasonDescr) Else ISNULL(fk" & i & "1.MainDescr,POItemHdr.POCancelReasonDescr) End)"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.POItemCancelReasonID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = POHdr.POCancelReasonID "

            Case 81             ' Activity
                strXValueCaption = "Activity"
                strXValueID = "ISNULL(POTnA.ActivityID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Activity not Specified]')"
                strXValueSeq = "ISNULL(fk" & i & "1.SeqNo,99999)"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POTnA.ActivityID " & _
                    " Left Join (SELECT d.ActivityID, MAX(d.SeqNo) As SeqNo " & _
                    "               FROM TnAInspecRoute d " & _
                    "               INNER JOIN TnAMasterRoute h on h.pRowID = d.TnAHdrID " & _
                    "               Where h.ActivityCalendarType = 0 AND d.ActivityID is not null " & _
                    "               GROUP BY d.ActivityID" & _
                    "           ) fk" & i & "1 on fk" & i & "1.ActivityID = POTnA.ActivityID "

            Case 95             ' Year
                strXValueCaption = "Year"
                strXValueID = "Year(dbo.CalculateFlexiDate('#Date#',#sDateField#,11,1))"
                strXValueDs = "Year(dbo.CalculateFlexiDate('#Date#',#sDateField#,11,1))"
                strXValJoinON &= ""

            Case 96             ' Month
                strXValueCaption = "Month"
                strXValueID = "Convert(char(4),Year(dbo.CalculateFlexiDate('#Date#',#sDateField#,1,1))) + Right('00' + Convert(varchar(2),Month(dbo.CalculateFlexiDate('#Date#',#sDateField#,1,1))),2)"
                strXValueDs = "Left(DateName(Month,dbo.CalculateFlexiDate('#Date#',#sDateField#,1,1)),3) + '-' + Convert(char(4),Year(dbo.CalculateFlexiDate('#Date#',#sDateField#,1,1)))"
                strXValJoinON &= ""


            Case 150            'Buyer Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(fkc" & i & "0.AssoID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoContact fkc" & i & "0 on Isnull(fkc" & i & "0.BuyerID,'') = ENQ.pRowID "
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = fkc" & i & "0.AssoID "

            Case 151            'Buyer
                strXValueCaption = "Buyer"
                strXValueID = "ISNULL(ENQ.pRowID,'')"
                strXValueDs = "ISNULL(ENQ.FirstName+' '+Isnull(ENQ.LastName,''),'[Buyer not Specified]')"

            Case 152            'Buyer Country
                strXValueCaption = "Country"
                strXValueID = "ISNULL(ENQ.CountryCode,'')"
                strXValueDs &= "ISNULL(Gen.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join GenMst Gen on Gen.pGenRowID = ENQ.CountryCode And Gen.GenID='185' And Gen.recEnable=1 "

            Case 153            'Buyer Industry
                strXValueCaption = "Industry"
                strXValueID = "ISNULL(ENQ.Industry,'')"
                strXValueDs = "ISNULL(ENQ.Industry,'[Industry not Specified]')"

            Case 154            'Buyer Business Nature
                strXValueCaption = "Business Nature"
                strXValueID = "ISNULL(ENQ.BusinessNature,'')"
                strXValueDs = "ISNULL(ENQ.BusinessNature,'[Business Nature not Specified]')"

            Case 155            'Buyer Enquiry Source
                strXValueCaption = "Enquiry Source"
                strXValueID = "ISNULL(ENQ.EnqSource,'')"
                strXValueDs &= "ISNULL(GenEnq.MainDescr,'[Enquiry Source not Specified]')"
                strXValJoinON &= " Left Join GenMst GenEnq on GenEnq.pGenRowID = ENQ.EnqSource And GenEnq.GenID='570' And GenEnq.recEnable=1 "

            Case 156           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "2.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CItem.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 157           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                strXValueID = "ISNULL(fk" & i & "1.chrVal3,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CItem.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 158           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(fk" & i & "1.pGenRowID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CItem.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID "

            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                ' strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(POHdr.CustomerID,''))"
                strXValueID = "ISNULL(fk" & i & "0.GroupID,'')"
                ' strXValueDs = "ISNULL(fk" & i & "1.SubDescr, ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,'[Customer Group not Specified]')"
                strXValJoinON &= " Inner Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    "Inner Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"
               


            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                ' strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(POHdr.VendorID,''))"
                strXValueID = "ISNULL(fk" & i & "0.GroupID,'')"
                ' strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,'[Vendor Group not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 111             ' Factory 
                strXValueCaption = "Factory"
                strXValueID = "ISNULL(POHdr.VendorID2,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Factory not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID2 "
            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function
    Public Function GetXValueQR(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i, intAddonJoin As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = "" : intAddonJoin = 0
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(QHdr.CustomerID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.CustomerID "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValueID = "ISNULL(POHdr.DeptID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.CustomerID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.DeptID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "

            Case 3              ' Buyer
                strXValueCaption = "Buyer"
                If intRowIdx1 <> 1 AndAlso intRowIdx2 <> 1 AndAlso Val(FrontObject.RetrieveInfo("AssoHeader", "CONVERT(INT,AssociateTypeID) = 1", "COUNT(*)")) > 1 Then
                    strXValueDs &= "(CASE WHEN ISNULL(POHdr.BuyerID,'') = '' Then '' ELSE ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - ' END) + "
                End If
                strXValueID = "ISNULL(POHdr.BuyerID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.CustomerID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.BuyerID "

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(QHdr.VendorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.VendorID "

            Case 12             ' Vendor Contact
                strXValueCaption = "Vendor Contact"
                If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(QHdr.VendorID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.VendorID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.MerchID "

            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Zone not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.pRowID = QHdr.VendorAddress And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '02' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID "

            Case 21             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(POHdr.TeamID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID "

            Case 22             ' Team Coordinator
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(fk" & i & "0.CoUserID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")), "'", "''") & " not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID " & _
                    " Left Join UserMaster fk" & i & "1 on fk" & i & "1.pUserID = fk" & i & "0.CoUserID "

            Case 23             ' M R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))
                strXValueID = "ISNULL(POHdr.MRTeam,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.MRTeam "

            Case 24             ' Q R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"))
                'Old Code----Change For VOGUESERV----By DK(20July15)
                'strXValueID = "ISNULL(QHdr.QRID,'')"
                'strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                'strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.QRID "
                strXValueID = "Isnull(fk" & i & "0.UserID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamDetail fk" & i & "0 on fk" & i & "0.pRowID =QHdr.InspectorID /*And fk" & i & "0.SubTeamHdrID=POHdr.QRID*/ "

            Case 25             ' L R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"))
                strXValueID = "ISNULL(POHdr.LRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.LRID "

            Case 26             ' Q P A
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"))
                strXValueID = "ISNULL(POHdr.QPAID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QPAID "

            Case 28             ' Q R - Inspector
                strXValueCaption = "Quality Inspector"
                strXValueID = "ISNULL(QHdr.InspectorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamDetail fk" & i & "0 on fk" & i & "0.pRowID = QHdr.InspectorID "

            Case 31             ' Season
                strXValueCaption = "Season"
                strXValueID = "ISNULL(POHdr.SeasonID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.SeasonID "

            Case 32             ' Price Term
                strXValueCaption = "Price Terms"
                strXValueID = "ISNULL(POHdr.PriceTermID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Price Term not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.PriceTermID "

            Case 33             ' Payment Term
                strXValueCaption = "Payment Terms"
                strXValueID = "ISNULL(POHdr.PaymentID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Payment Term not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.PaymentID "

            Case 34             ' Shipment Terms
                strXValueCaption = "Shipment Terms"
                strXValueID = "ISNULL(POHdr.ShipmentTerms,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Shipment Terms Via not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.ShipmentTerms "

            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "2.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemDtl.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                If intRowIdx1 <> 36 And intRowIdx2 <> 36 Then strXValueDs &= "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]') +' - '+ "
                strXValueID = "ISNULL(fk" & i & "1.chrVal3,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemDtl.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 38           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(fk" & i & "0.ProdID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemDtl.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID "

            Case 41           ' Ship Via
                strXValueCaption = "Ship Via"
                strXValueID = "ISNULL(POItemHdr.ShipModeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Ship Via not Specified]')"
                intAddonJoin = 2
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.ShipModeID "

            Case 42           ' Port of Loading
                strXValueCaption = "Port of Loading"
                strXValueID = "ISNULL(POItemHdr.PortofLoadingID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Port of Loading not Specified]')"
                intAddonJoin = 2
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.PortofLoadingID "

            Case 43           ' Port of Discharge
                strXValueCaption = "Port of Discharge"
                strXValueID = "ISNULL(POItemHdr.PortOfDischargeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Port of Discharge Via not Specified]')"
                intAddonJoin = 2
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.PortOfDischargeID "

            Case 51           ' Base Material Category
                strXValueCaption = "Material Category"
                strXValueID = "ISNULL(fk" & i & "1.CategoryID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.CategoryDs,'[Material Category not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemDtl.ItemID " & _
                    " left join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 52           ' Base Material
                strXValueCaption = "Base Material"
                strXValueID = "ISNULL(fk" & i & "0.BaseMatID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.ItemDescr,'[Base Material not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemDtl.ItemID " & _
                    " left join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 53           ' Production Route
                strXValueCaption = "Production Route"
                strXValueID = "ISNULL(fk" & i & "0.TnAID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.ProdRoute,'[Production Route not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemDtl.ItemID " & _
                    " left join TnAMasterRoute fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.TnAID "

            Case 54           ' Composition
                strXValueCaption = "Composition"
                strXValueID = "ISNULL(fk" & i & "0.ComposID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Composition not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemDtl.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ComposID "

            Case 55           ' Quota Category
                strXValueCaption = "Quota Category"
                strXValueID = "ISNULL(fk" & i & "0.QCatgID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Quota Category not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemDtl.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.QCatgID "

            Case 56           ' Order Type
                strXValueCaption = "Order Type"
                strXValueID = "ISNULL(POHdr.OrderType,0)"
                strXValueDs = "(Case POHdr.OrderType When 2 Then 'Promotional' When 1 Then 'Repeat' Else 'Initial' End)"
                intAddonJoin = 3

            Case 57           ' PO Level
                strXValueCaption = "PO Level"
                strXValueID = "ISNULL(POHdr.POLevelID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[PO Level not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.POLevelID "

            Case 58           ' Color Code
                strXValueCaption = "Color Code"
                strXValueID = "ISNULL(POHdr.ColorID,2)"
                strXValueDs = "(Case POHdr.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End)"
                intAddonJoin = 3

            Case 62           ' Activity ID
                strXValueCaption = "Activity"
                strXValueID = "ISNULL(QHdr.ActivityID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Activity not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = QHdr.ActivityID "

            Case 67           ' Defect Group ID
                strXValueCaption = "Defect Group"
                strXValueID = "ISNULL(QRAuditWorksheetDetails.QualityDefectDtlID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[General]')"
                intAddonJoin = 4
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = QRAuditWorksheetDetails.QualityDefectDtlID "

            Case 77           ' Cancellation Reason
                strXValueCaption = "Cancellation Reason"
                strXValueID = "(Case POItemHdr.Status When 50 Then ISNULL(POItemHdr.POItemCancelReasonID,'') Else ISNULL(POHdr.POCancelReasonID,'') End)"
                strXValueDs = "(Case POItemHdr.Status When 50 Then ISNULL(fk" & i & "0.MainDescr,POItemHdr.POItemCancelReasonDescr) Else ISNULL(fk" & i & "1.MainDescr,POItemHdr.POCancelReasonDescr) End)"
                intAddonJoin = 3
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.POItemCancelReasonID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = POHdr.POCancelReasonID "
            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, QHdr.CustomerID)"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.CustomerID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(QHdr.VendorID,''))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        mCol.Add(intAddonJoin, "AddOnJoin")
        Return mCol
    End Function
    Public Function GetXValueInspection(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i, intAddonJoin As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = "" : intAddonJoin = 0
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(QRHdr.CustomerID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.CustomerID "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValueID = "ISNULL(POHdr.DeptID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.CustomerID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.DeptID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "

            Case 3              ' Buyer
                strXValueCaption = "Buyer"
                If intRowIdx1 <> 1 AndAlso intRowIdx2 <> 1 AndAlso Val(FrontObject.RetrieveInfo("AssoHeader", "CONVERT(INT,AssociateTypeID) = 1", "COUNT(*)")) > 1 Then
                    strXValueDs &= "(CASE WHEN ISNULL(POHdr.BuyerID,'') = '' Then '' ELSE ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - ' END) + "
                End If
                strXValueID = "ISNULL(POHdr.BuyerID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.CustomerID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.BuyerID "

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(QRHdr.VendorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.VendorID "

            Case 12             ' Vendor Contact
                strXValueCaption = "Vendor Contact"
                If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(QRHdr.VendorID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.VendorID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.MerchID "

            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,ISNULL(fk" & i & "1b.ZoneID,''))"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,ISNULL(fk" & i & "2b.MainDescr,'[Zone not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AssoMainID = '02' AND fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = QRHdr.VendorAddress " & _
                    " Left Join AssoAddress fk" & i & "1b on fk" & i & "1b.AssoMainID = '02' AND fk" & i & "1b.AssoID = fk" & i & "0.pRowID And fk" & i & "1b.AddrType = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID " & _
                    " Left Join GenMst fk" & i & "2b on fk" & i & "2b.pGenRowID = fk" & i & "1b.ZoneID "

            Case 14             ' Vendor Location
                strXValueCaption = "Vendor Location"
                strXValueID = "ISNULL(fk" & i & "1.pRowID,ISNULL(fk" & i & "1b.pRowID,''))"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,ISNULL(fk" & i & "1b.DisplayName,'[In House]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AssoMainID = '02' AND fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = QRHdr.VendorAddress " & _
                    " Left Join AssoAddress fk" & i & "1b on fk" & i & "1b.AssoMainID = '02' AND fk" & i & "1b.AssoID = fk" & i & "0.pRowID And fk" & i & "1b.AddrType = '01' "

            Case 21             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(POHdr.TeamID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID "

            Case 22             ' Team Coordinator
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(fk" & i & "0.CoUserID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")), "'", "''") & " not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID " & _
                    " Left Join UserMaster fk" & i & "1 on fk" & i & "1.pUserID = fk" & i & "0.CoUserID "

            Case 23             ' M R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))
                strXValueID = "ISNULL(POHdr.MRTeam,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.MRTeam "

            Case 24             ' Q R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"))
                strXValueID = "ISNULL(QRHdr.QRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.QRID "

            Case 25             ' L R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"))
                strXValueID = "ISNULL(POHdr.LRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.LRID "

            Case 26             ' Q P A
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"))
                strXValueID = "ISNULL(POHdr.QPAID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QPAID "

            Case 28             ' Q R - Inspector
                strXValueCaption = "Quality Inspector"
                strXValueID = "ISNULL(QRHdr.InspectorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[Inspector not Specified]')"
                strXValJoinON &= " Left Join SubTeamDetail fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.InspectorID "

            Case 31             ' Season
                strXValueCaption = "Season"
                strXValueID = "ISNULL(POHdr.SeasonID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.SeasonID "

            Case 30             ' Season + Part
                strXValueCaption = "Season + Part"
                strXValueID = "ISNULL(POHdr.SeasonID,'') + ')SI(' + ISNULL(ItemMst.IntroCode2,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]') + (CASE WHEN ISNULL(ItemMst.IntroCode2,'') = '' THEN '' ELSE ' - ' + ISNULL(ItemMst.IntroCode2,'') END)"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.SeasonID "

            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "1.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Product Category not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.ProdID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.chrVal3 " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                If intRowIdx1 <> 36 And intRowIdx2 <> 36 Then strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Product Category not Specified]') +' - '+ "
                strXValueID = "ISNULL(fk" & i & "0.chrVal3,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.MainDescr,'[Product Sub-Category not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.ProdID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.chrVal3 " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal1 "

            Case 38           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(ItemMst.ProdID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Product not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.ProdID "

            Case 39           ' Item
                strXValueCaption = "Item"
                strXValueID = "ISNULL(ItemMst.pRowID,'')"
                strXValueDs = "ISNULL(ItemMst.ItemDescr,'[Item not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.ProdID "

            Case 46           ' Brand
                strXValueCaption = "Brand"
                strXValueID = "ISNULL(ItemMst.BrandID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Brand not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.BrandID "

            Case 47           ' Theme
                strXValueCaption = "Theme"
                strXValueID = "ISNULL(ItemMst.ThemeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Theme not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.ThemeID "

            Case 48           ' Classification
                strXValueCaption = "Classification"
                strXValueID = "ISNULL(ItemMst.ClassificationID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Classification not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.ClassificationID "

            Case 51           ' Base Material Category
                strXValueCaption = "Material Category"
                strXValueID = "ISNULL(fk" & i & "0.CategoryID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.CategoryDs,'[Material Category not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " left join vwMaterialMst fk" & i & "0 on fk" & i & "0.pRowID = ItemMst.BaseMatID "

            Case 52           ' Base Material
                strXValueCaption = "Base Material"
                strXValueID = "ISNULL(ItemMst.BaseMatID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.ItemDescr,'[Base Material not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " left join vwMaterialMst fk" & i & "0 on fk" & i & "0.pRowID = ItemMst.BaseMatID "

            Case 53           ' Production Route
                strXValueCaption = "Production Route"
                strXValueID = "ISNULL(ItemMst.TnAID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.ProdRoute,'[Production Route not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " left join TnAMasterRoute fk" & i & "0 on fk" & i & "0.pRowID = ItemMst.TnAID "

            Case 54           ' Composition
                strXValueCaption = "Composition"
                strXValueID = "ISNULL(ItemMst.ComposID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Composition not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.ComposID "

            Case 55           ' Quota Category
                strXValueCaption = "Quota Category"
                strXValueID = "ISNULL(ItemMst.QCatgID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Quota Category not Specified]')"
                intAddonJoin = 1
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.QCatgID "

            Case 57           ' PO Level
                strXValueCaption = "PO Level"
                strXValueID = "ISNULL(POHdr.POLevelID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[PO Level not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.POLevelID "

            Case 59           ' Project Name
                strXValueCaption = "Project Name"
                strXValueID = "ISNULL(POHdr.ProjectName,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Project Name not Specified]')"
                intAddonJoin = 3
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.ProjectName "

            Case 81           ' Activity ID
                strXValueCaption = "Activity"
                strXValueID = "ISNULL(QRHdr.ActivityID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Activity not Specified]')"
                strXValueSeq = "ISNULL(fk" & i & "1.SeqNo,99999)"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = QRHdr.ActivityID " & _
                    " Left Join (SELECT d.ActivityID, MAX(d.SeqNo) As SeqNo " & _
                    "               FROM TnAInspecRoute d " & _
                    "               INNER JOIN TnAMasterRoute h on h.pRowID = d.TnAHdrID " & _
                    "               Where h.ActivityCalendarType = 0 AND d.ActivityID is not null " & _
                    "               GROUP BY d.ActivityID" & _
                    "           ) fk" & i & "1 on fk" & i & "1.ActivityID = QRHdr.ActivityID "

            Case 88           ' Defect Group ID
                strXValueCaption = "Defect Group"
                strXValueID = "ISNULL(ISNULL(DM.DCLTypeID,QRDCL.DCLTypeID),'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[General]')"
                intAddonJoin = 4
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ISNULL(DM.DCLTypeID,QRDCL.DCLTypeID) "

            Case 89           ' Defect ID
                strXValueCaption = "Defect"
                strXValueID = "ISNULL(DM.pRowID, 'NULL')"
                strXValueDs = "ISNULL(DM.DefectName, '[Miscellaneous]')"
                intAddonJoin = 4
                strXValJoinON &= ""

            Case 91           ' QL (Major)
                strXValueCaption = "QL (Major)"
                strXValueID = "ISNULL(QRHdr.QLMajor,'')"
                strXValueDs = "ISNULL(fk" & i & "0.QualityLevel,'[QL (Major) not Specified]')"
                strXValJoinON &= " Left Join QualityLevel fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.QLMajor "

            Case 92           ' QL (MInor)
                strXValueCaption = "QL (MInor)"
                strXValueID = "ISNULL(QRHdr.QLMInor,'')"
                strXValueDs = "ISNULL(fk" & i & "0.QualityLevel,'[QL (MInor) not Specified]')"
                strXValJoinON &= " Left Join QualityLevel fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.QLMInor "

            Case 93           ' Inspection Level
                strXValueCaption = "Inspection Level"
                strXValueID = "ISNULL(QRHdr.InspectionLevel,'')"
                strXValueDs = "ISNULL(fk" & i & "0.InspDescr,'[Inspection Level not Specified]')"
                strXValJoinON &= " Left Join InsplvlHdr fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.InspectionLevel "

            Case 96           ' Type Of Inspection
                strXValueCaption = "Type Of Inspection"
                strXValueID = "ISNULL(QRHdr.TypeofInspection,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Type Of Inspection not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = QRHdr.TypeofInspection "

            Case 97           ' Inspection Plan
                strXValueCaption = "Inspection Plan"
                strXValueID = "ISNULL(QRHdr.InspectionPlan,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Inspection Plan not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = QRHdr.InspectionPlan "

            Case 98           ' Sampling Plan
                strXValueCaption = "Sampling Plan"
                strXValueID = "ISNULL(QRHdr.SamplingPlan,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Sampling Plan not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = QRHdr.SamplingPlan "

            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, QHdr.CustomerID)"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.CustomerID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(QHdr.VendorID,''))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr, ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QHdr.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"
            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        mCol.Add(intAddonJoin, "AddOnJoin")
        Return mCol
    End Function
    Public Function GetXValueCompliance(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i, intAddonJoin As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = "" : intAddonJoin = 0
        Select Case intRowIdx

            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(ACHdr.CustomerID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ACHdr.CustomerID "

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ACHdr.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(ACHdr.VendorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ACHdr.VendorID "


            Case 14             ' Vendor Location
                strXValueCaption = "Vendor Location"
                strXValueID = "ISNULL(fk" & i & "1.pRowID,ISNULL(fk" & i & "1b.pRowID,''))"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,ISNULL(fk" & i & "1b.DisplayName,'[In House]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ACHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AssoMainID = '02' AND fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = ACHdr.LocationID " & _
                    " Left Join AssoAddress fk" & i & "1b on fk" & i & "1b.AssoMainID = '02' AND fk" & i & "1b.AssoID = fk" & i & "0.pRowID And fk" & i & "1b.AddrType = '01' "

            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,ISNULL(fk" & i & "1b.ZoneID,''))"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,ISNULL(fk" & i & "2b.MainDescr,'[Zone not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ACHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AssoMainID = '02' AND fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = ACHdr.LocationID " & _
                    " Left Join AssoAddress fk" & i & "1b on fk" & i & "1b.AssoMainID = '02' AND fk" & i & "1b.AssoID = fk" & i & "0.pRowID And fk" & i & "1b.AddrType = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID " & _
                    " Left Join GenMst fk" & i & "2b on fk" & i & "2b.pGenRowID = fk" & i & "1b.ZoneID "

            Case 24             ' Q R
                strXValueCaption = "Q R"
                strXValueID = "ISNULL(ACHdr.QRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[QR not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = ACHdr.QRID "

            Case 28             ' Q R - Inspector
                strXValueCaption = "Quality Inspector"
                strXValueID = "ISNULL(ACHdr.InspectorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[Inspector not Specified]')"
                strXValJoinON &= " Left Join SubTeamDetail fk" & i & "0 on fk" & i & "0.pRowID = ACHdr.InspectorID "

                'Case 28             ' Auditor
                '    strXValueCaption = "Quality Inspector"
                '    strXValueID = "ISNULL(ACHdr.AuditorID,'')"
                '    strXValueDs = "ISNULL(fk" & i & "0.UserName,'[Inspector not Specified]')"
                '    strXValJoinON &= " Left Join UserMaster fk" & i & "0 on fk" & i & "0.pUserID = ACHdr.AuditorID "

            Case 81           ' Activity ID
                strXValueCaption = "Activity"
                strXValueID = "ISNULL(ACHdr.ComplianceID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.Descr,'[Activity not Specified]')"
                strXValueSeq &= "999"
                strXValJoinON &= " Left Join ComplianceHeader fk" & i & "0 on fk" & i & "0.pRowID = ACHdr.ComplianceID "

            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ACHdr.CustomerID)"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr, ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ACHdr.CustomerID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(ACHdr.VendorID,''))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ACHdr.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"
            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        mCol.Add(intAddonJoin, "AddOnJoin")
        Return mCol
    End Function
    Public Function GetXValueClaim(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(CHdr.CustomerID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.CustomerID "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValueID = "ISNULL(CHdr.DeptID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.CustomerID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = CHdr.DeptID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "

            Case 3              ' Buyer
                strXValueCaption = "Buyer"
                If intRowIdx1 <> 1 AndAlso intRowIdx2 <> 1 AndAlso Val(FrontObject.RetrieveInfo("AssoHeader", "CONVERT(INT,AssociateTypeID) = 1", "COUNT(*)")) > 1 Then
                    strXValueDs &= "(CASE WHEN ISNULL(CHdr.BuyerID,'') = '' Then '' ELSE ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - ' END) + "
                End If
                strXValueID = "ISNULL(CHdr.BuyerID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.CustomerID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = CHdr.BuyerID "

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(CHdr.VendorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.VendorID "

            Case 12             ' Vendor Contact
                strXValueCaption = "Vendor Contact"
                If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(CHdr.VendorID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.VendorID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = CHdr.MerchID "

            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Zone not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '02' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID "

            Case 21             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(CHdr.TeamID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = CHdr.TeamID "

            Case 22             ' Team Coordinator
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(fk" & i & "0.CoUserID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = CHdr.TeamID " & _
                    " Left Join UserMaster fk" & i & "1 on fk" & i & "1.pUserID = fk" & i & "0.CoUserID "

            Case 23             ' M R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))
                strXValueID = "ISNULL(CHdr.MRTeam,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.MRTeam "

            Case 24             ' Q R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"))
                strXValueID = "ISNULL(CHdr.QRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.QRID "

            Case 25             ' L R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"))
                strXValueID = "ISNULL(CHdr.LRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.LRID "

            Case 26             ' Q P A
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"))
                strXValueID = "ISNULL(CHdr.QPAID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.QPAID "

            Case 31             ' Season
                strXValueCaption = "Season"
                strXValueID = "ISNULL(CHdr.SeasonID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = CHdr.SeasonID "

            Case 32             ' Price Term
                strXValueCaption = "Price Terms"
                strXValueID = "ISNULL(CHdr.PriceTermID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Price Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = CHdr.PriceTermID "

            Case 33             ' Payment Term
                strXValueCaption = "Payment Terms"
                strXValueID = "ISNULL(CHdr.PaymentID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Payment Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = CHdr.PaymentID "

            Case 34             ' Shipment Terms
                strXValueCaption = "Shipment Terms"
                strXValueID = "ISNULL(CHdr.ShipmentTerms,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Shipment Terms Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = CHdr.ShipmentTerms "

            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "2.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                If intRowIdx1 <> 36 And intRowIdx2 <> 36 Then strXValueDs &= "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]') +' - '+ "
                strXValueID = "ISNULL(fk" & i & "1.chrVal3,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 38           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(fk" & i & "0.ProdID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID "

            Case 41           ' Ship Via
                strXValueCaption = "Ship Via"
                strXValueID = "ISNULL(CHdr.ShipModeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Ship Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = CHdr.ShipModeID "

            Case 42           ' Port of Loading
                strXValueCaption = "Port of Loading"
                strXValueID = "ISNULL(CHdr.PortofLoadingID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Port of Loading not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = CHdr.PortofLoadingID "

            Case 43           ' Port of Discharge
                strXValueCaption = "Port of Discharge"
                strXValueID = "ISNULL(CHdr.PortOfDischargeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Port of Discharge Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = CHdr.PortOfDischargeID "

            Case 51           ' Base Material Category
                strXValueCaption = "Material Category"
                strXValueID = "ISNULL(fk" & i & "1.CategoryID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.CategoryDs,'[Material Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CHdr.ItemID " & _
                    " left join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 52           ' Base Material
                strXValueCaption = "Base Material"
                strXValueID = "ISNULL(fk" & i & "0.BaseMatID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.ItemDescr,'[Base Material not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CHdr.ItemID " & _
                    " left join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 53           ' Production Route
                strXValueCaption = "Production Route"
                strXValueID = "ISNULL(fk" & i & "0.TnAID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.ProdRoute,'[Production Route not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CHdr.ItemID " & _
                    " left join TnAMasterRoute fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.TnAID "

            Case 54           ' Composition
                strXValueCaption = "Composition"
                strXValueID = "ISNULL(fk" & i & "0.ComposID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Composition not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ComposID "

            Case 55           ' Quota Category
                strXValueCaption = "Quota Category"
                strXValueID = "ISNULL(fk" & i & "0.QCatgID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Quota Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = CHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.QCatgID "

            Case 56           ' Order Type
                strXValueCaption = "Order Type"
                strXValueID = "ISNULL(CHdr.OrderType,0)"
                strXValueDs = "(Case CHdr.OrderType When 2 Then 'Promotional' When 1 Then 'Repeat' Else 'Initial' End)"

            Case 57           ' PO Level
                strXValueCaption = "PO Level"
                strXValueID = "ISNULL(CHdr.POLevelID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[PO Level not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = CHdr.POLevelID "

            Case 58           ' Color Code
                strXValueCaption = "Color Code"
                strXValueID = "ISNULL(CHdr.ColorID,2)"
                strXValueDs = "(Case CHdr.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End)"

            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, CHdr.CustomerID)"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.CustomerID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(CHdr.VendorID,''))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = CHdr.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function
    Public Function GetXValueSample(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer, Optional ByVal intRowIdx3 As Integer = 0) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(SR.CustomerID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.CustomerID "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValueID = "ISNULL(SR.CustDeptID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.CustomerID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = SR.CustDeptID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "

            Case 3              ' Buyer
                strXValueCaption = "Buyer"
                If intRowIdx1 <> 1 AndAlso intRowIdx2 <> 1 AndAlso intRowIdx3 <> 1 AndAlso Val(FrontObject.RetrieveInfo("AssoHeader", "CONVERT(INT,AssociateTypeID) = 1", "COUNT(*)")) > 1 Then
                    strXValueDs &= "(CASE WHEN ISNULL(SR.CustBuyerID,'') = '' Then '' ELSE ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - ' END) + "
                End If
                strXValueID = "ISNULL(SR.CustBuyerID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.CustomerID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = SR.CustBuyerID "

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(SR.VendorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.VendorID "

            Case 12             ' Vendor Contact
                strXValueCaption = "Vendor Contact"
                If intRowIdx1 <> 11 And intRowIdx2 <> 11 And intRowIdx3 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(SR.VendorID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.VendorID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = SR.VenMerchID "

            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Zone not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '02' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID "

            Case 21             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(SR.TeamID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = SR.TeamID "

            Case 23             ' M R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))
                strXValueID = "ISNULL(SR.MRTeam,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.MRTeam "

            Case 24             ' Q R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"))
                strXValueID = "ISNULL(SR.QRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.QRID "

            Case 25             ' L R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"))
                strXValueID = "ISNULL(SR.LRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.LRID "

            Case 26             ' Q P A
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"))
                strXValueID = "ISNULL(SR.QPAID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.QPAID "

            Case 29            ' Responsibility
                strXValueCaption = "Responsibility"
                strXValueID = "ISNULL(SmplTnA.SubTeamID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[Responsibiity not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = SmplTnA.SubTeamID "

            Case 31             ' Season
                strXValueCaption = "Season"
                strXValueID = "ISNULL(SR.SeasonID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = SR.SeasonID "

            Case 30             ' Season + Part
                strXValueCaption = "Season + Part"
                strXValueID = "ISNULL(SR.SeasonID,ISNULL(ItemMst.SeasonID,'')) + ')SI(' + ISNULL(ItemMst.IntroCode2,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]') + (CASE WHEN ISNULL(ItemMst.IntroCode2,'') = '' THEN '' ELSE ' - ' + ISNULL(ItemMst.IntroCode2,'') END)"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ISNULL(SR.SeasonID,ItemMst.SeasonID) "

            Case 32             ' Price Term
                strXValueCaption = "Price Terms"
                strXValueID = "ISNULL(SR.PriceTermID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Price Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = SR.PriceTermID "

            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "2.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = ItemMst.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                strXValueID = "ISNULL(fk" & i & "1.chrVal3,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = ItemMst.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 38           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(ItemMst.ProdID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID =ItemMst.ProdID "

            Case 46           ' Brand
                strXValueCaption = "Brand"
                strXValueID = "ISNULL(ItemMst.BrandID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Brand not Specified]')"
                strXValJoinON &= " left join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.BrandID "

            Case 47           ' Theme
                strXValueCaption = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")
                strXValueID = "ISNULL(SR.ThemeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " left join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = SR.ThemeID "

            Case 48           ' Classification
                strXValueCaption = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")
                strXValueID = "ISNULL(ItemMst.ClassificationID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " left join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ItemMst.ClassificationID "

            Case 51           ' Base Material Category
                strXValueCaption = "Material Category"
                strXValueID = "ISNULL(fk" & i & "0.CategoryID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.CategoryDs,'[Material Category not Specified]')"
                strXValJoinON &= " Left Join vwMaterialMst fk" & i & "0 on fk" & i & "0.pRowID = ItemMst.BaseMatID "

            Case 52           ' Base Material
                strXValueCaption = "Base Material"
                strXValueID = "ISNULL(ItemMst.BaseMatID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.ItemDescr,'[Base Material not Specified]')"
                strXValJoinON &= " Left Join vwMaterialMst fk" & i & "0 on fk" & i & "0.pRowID = ItemMst.BaseMatID "

            Case 81           ' Activity
                strXValueCaption = "Activity"
                strXValueID = "ISNULL(SmplTnA.ActivityID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Activity not Specified]')"
                strXValueSeq = "ISNULL(fk" & i & "1.SeqNo,99999)"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = SmplTnA.ActivityID " & _
                    " Left Join (SELECT d.ActivityID, MAX(d.SeqNo) As SeqNo " & _
                    "               FROM TnAInspecRoute d " & _
                    "               INNER JOIN TnAMasterRoute h on h.pRowID = d.TnAHdrID " & _
                    "               Where h.ActivityCalendarType = 10 AND d.ActivityID is not null " & _
                    "               GROUP BY d.ActivityID" & _
                    "           ) fk" & i & "1 on fk" & i & "1.ActivityID = SmplTnA.ActivityID "
            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, SR.CustomerID)"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.CustomerID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(SR.VendorID,''))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"
            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function
    Public Function GetXValueQRMIS(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(Pohdr.CustomerID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = Pohdr.CustomerID "
            Case 2             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(Pohdr.VendorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = Pohdr.VendorID "

            Case 3             ' Location
                strXValueCaption = "Location"
                strXValueID = "ISNULL(fk" & i & "2.VendorAddress,'')"
                strXValueDs &= "ISNULL(fk" & i & "3.DisplayName,'[Location not Specified]')"
                strXValJoinON &= " Inner Join PoItemDtl fk" & i & "0 on fk" & i & "0.POItemHdrID = PoItemHdr.pRowID " & _
                    " Left Join QRPOItemDtl fk" & i & "1 on fk" & i & "1.POItemDtlRowID = fk" & i & "0.pRowID " & _
                    " Left Join QRFeedBackHdr fk" & i & "2 on fk" & i & "2.pRowID = fk" & i & "1.QRHdrID " & _
                    " Left Join AssoAddress fk" & i & "3 on fk" & i & "3.pRowID = fk" & i & "2.VendorAddress and fk" & i & "3.AssoMainID='02' "
            Case 4             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Zone not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '02' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID "
            Case 5           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "3.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "4.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join PoItemDtl fk" & i & "0 on fk" & i & "0.POItemHdrID = POItemHdr.pRowID " & _
                    " Left Join ItemMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.ItemID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ProdID " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal3 " & _
                    " Left Join GenMst fk" & i & "4 on fk" & i & "4.pGenRowID = fk" & i & "3.chrVal1 "
            Case 6           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(fk" & i & "1.ProdID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join PoItemDtl fk" & i & "0 on fk" & i & "0.POItemHdrID = POItemHdr.pRowID " & _
                    " Left Join ItemMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.ItemID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ProdID "

            Case 7             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(POHdr.TeamID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID "

            Case 8             ' M R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))
                strXValueID = "ISNULL(POHdr.MRTeam,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.MRTeam "

            Case 9             ' L R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"))
                strXValueID = "ISNULL(POHdr.LRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.LRID "

            Case 10             ' Q R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"))
                strXValueID = "ISNULL(POHdr.QRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QRID "
            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, POHdr.CustomerID)"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr, ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(POHdr.VendorID,''))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr, ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"


            Case Else
        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol

    End Function
    Public Function GetXValuePoCount(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(POHdr.CustomerID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValueID = "ISNULL(POHdr.DeptID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.DeptID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "

            Case 3              ' Buyer
                strXValueCaption = "Buyer"
                If intRowIdx1 <> 1 AndAlso intRowIdx2 <> 1 AndAlso Val(FrontObject.RetrieveInfo("AssoHeader", "CONVERT(INT,AssociateTypeID) = 1", "COUNT(*)")) > 1 Then
                    strXValueDs &= "(CASE WHEN ISNULL(POHdr.BuyerID,'') = '' Then '' ELSE ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - ' END) + "
                End If
                strXValueID = "ISNULL(POHdr.BuyerID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.BuyerID "

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(POHdr.VendorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID "

            Case 12             ' Vendor Contact
                strXValueCaption = "Vendor Contact"
                If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(POHdr.VendorID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.MerchID "

            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Zone not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '02' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID "

            Case 21             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01"))
                strXValueID = "ISNULL(POHdr.TeamID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID "

            Case 22             ' Team Coordinator
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(fk" & i & "0.CoUserID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID " & _
                    " Left Join UserMaster fk" & i & "1 on fk" & i & "1.pUserID = fk" & i & "0.CoUserID "

            Case 23             ' M R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))
                strXValueID = "ISNULL(POHdr.MRTeam,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.MRTeam "

            Case 24             ' Q R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"))
                strXValueID = "ISNULL(POHdr.QRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QRID "

            Case 25             ' L R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"))
                strXValueID = "ISNULL(POHdr.LRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.LRID "

            Case 26             ' Q P A
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"))
                strXValueID = "ISNULL(POHdr.QPAID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QPAID "

            Case 31             ' Season
                strXValueCaption = "Season"
                strXValueID = "ISNULL(POHdr.SeasonID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.SeasonID "

            Case 32             ' Price Term
                strXValueCaption = "Price Terms"
                strXValueID = "ISNULL(POHdr.PriceTermID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Price Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.PriceTermID "

            Case 33             ' Payment Term
                strXValueCaption = "Payment Terms"
                strXValueID = "ISNULL(POHdr.PaymentID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Payment Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.PaymentID "

            Case 34             ' Shipment Terms
                strXValueCaption = "Shipment Terms"
                strXValueID = "ISNULL(POHdr.ShipmentTerms,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Shipment Terms Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.ShipmentTerms "

            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "2.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                'If intRowIdx1 <> 36 And intRowIdx2 <> 36 Then strXValueDs &= "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]') +' - '+ "
                strXValueID = "ISNULL(fk" & i & "1.chrVal3,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 38           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(fk" & i & "0.ProdID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID "

            Case 41           ' Ship Via
                strXValueCaption = "Ship Via"
                strXValueID = "ISNULL(POItemHdr.ShipModeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Ship Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.ShipModeID "

            Case 42           ' Port of Loading
                strXValueCaption = "Port of Loading"
                strXValueID = "ISNULL(POItemHdr.PortofLoadingID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Port of Loading not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.PortofLoadingID "

            Case 43           ' Port of Discharge
                strXValueCaption = "Port of Discharge"
                strXValueID = "ISNULL(POItemHdr.PortOfDischargeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Port of Discharge Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.PortOfDischargeID "

            Case 51           ' Base Material Category
                strXValueCaption = "Material Category"
                strXValueID = "ISNULL(fk" & i & "1.CategoryID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.CategoryDs,'[Material Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " left join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 52           ' Base Material
                strXValueCaption = "Base Material"
                strXValueID = "ISNULL(fk" & i & "0.BaseMatID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.ItemDescr,'[Base Material not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " left join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 53           ' Production Route
                strXValueCaption = "Production Route"
                strXValueID = "ISNULL(fk" & i & "0.TnAID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.ProdRoute,'[Production Route not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " left join TnAMasterRoute fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.TnAID "

            Case 54           ' Composition
                strXValueCaption = "Composition"
                strXValueID = "ISNULL(fk" & i & "0.ComposID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Composition not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ComposID "

            Case 55           ' Quota Category
                strXValueCaption = "Quota Category"
                strXValueID = "ISNULL(fk" & i & "0.QCatgID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Quota Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.QCatgID "

            Case 56           ' Order Type
                strXValueCaption = "Order Type"
                strXValueID = "ISNULL(POHdr.OrderType,0)"
                strXValueDs = "(Case POHdr.OrderType When 2 Then 'Promotional' When 1 Then 'Repeat' Else 'Initial' End)"

            Case 57           ' PO Level
                strXValueCaption = "PO Level"
                strXValueID = "ISNULL(POHdr.POLevelID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[PO Level not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.POLevelID "

            Case 58           ' Color Code
                strXValueCaption = "Color Code"
                strXValueID = "ISNULL(POHdr.ColorID,2)"
                strXValueDs = "(Case POHdr.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End)"

            Case 77           ' Cancellation Reason
                strXValueCaption = "Cancellation Reason"
                strXValueID = "(Case POItemHdr.Status When 50 Then ISNULL(POItemHdr.POItemCancelReasonID,'') Else ISNULL(POHdr.POCancelReasonID,'') End)"
                strXValueDs = "(Case POItemHdr.Status When 50 Then ISNULL(fk" & i & "0.MainDescr,POItemHdr.POItemCancelReasonDescr) Else ISNULL(fk" & i & "1.MainDescr,POItemHdr.POCancelReasonDescr) End)"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.POItemCancelReasonID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = POHdr.POCancelReasonID "

            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, POHdr.CustomerID)"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(POHdr.VendorID,''))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
        Return mCol
    End Function

    Public Function GetXValueSampleCount(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(SR.CustomerID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.CustomerID "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValueID = "ISNULL(SR.CustDeptID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.CustomerID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = SR.CustDeptID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "

            Case 3              ' Buyer
                strXValueCaption = "Buyer"
                If intRowIdx1 <> 1 AndAlso intRowIdx2 <> 1 AndAlso Val(FrontObject.RetrieveInfo("AssoHeader", "CONVERT(INT,AssociateTypeID) = 1", "COUNT(*)")) > 1 Then
                    strXValueDs &= "(CASE WHEN ISNULL(SR.CustBuyerID,'') = '' Then '' ELSE ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - ' END) + "
                End If
                strXValueID = "ISNULL(SR.CustBuyerID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.CustomerID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = SR.CustBuyerID "

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(SR.VendorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.VendorID "

            Case 12             ' Vendor Contact
                strXValueCaption = "Vendor Contact"
                If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(SR.VendorID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.VendorID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = SR.VenMerchID "
            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Zone not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '02' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID "

            Case 21             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(SR.TeamID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = SR.TeamID "

            Case 23             ' M R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))
                strXValueID = "ISNULL(SR.MRTeam,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & strXValueCaption & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.MRTeam "

            Case 24             ' Q R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"))
                strXValueID = "ISNULL(SR.QRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.QRID "

            Case 25             ' L R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"))
                strXValueID = "ISNULL(SR.LRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.LRID "

            Case 26             ' Q P A
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"))
                strXValueID = "ISNULL(SR.QPAID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.QPAID "

            Case 31             ' Season
                strXValueCaption = "Season"
                strXValueID = "ISNULL(SR.SeasonID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = SR.SeasonID "

            Case 32             ' Price Term
                strXValueCaption = "Price Terms"
                strXValueID = "ISNULL(SR.PriceTermID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Price Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = SR.PriceTermID "

            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "2.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = SR.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                strXValueID = "ISNULL(fk" & i & "1.chrVal3,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = SR.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 38           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(ItemMst.ProdID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID =ItemMst.ProdID "

            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, SR.CustomerID)"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.CustomerID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(SR.VendorID,''))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = SR.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"
            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function
    Public Function GetXValueItemMaster(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i, j As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1               ' Customer
                strXValueCaption = "Customer"
                strXValueID = "rl.CustomerID"
                strXValueDs = "ISNULL(rl.CustomerName,'[Customer not Specified]')"

            Case 11              ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "rl.VendorID"
                strXValueDs = "ISNULL(rl.VendorName,'[Vendor not Specified]')"

            Case 36              ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "rl.CatgID"
                strXValueDs = "ISNULL(rl.CatgDescr,'[Category not Specified]')"

            Case 37              ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                strXValueID = "rl.SubCatgID"
                strXValueDs = "ISNULL(rl.SubCatgDescr,'[Sub Category not Specified]')"

            Case 38              ' Product
                strXValueCaption = "Product"
                strXValueID = "rl.ProdID"
                strXValueDs = "ISNULL(rl.ProdDescr,'[Product not Specified]')"
                'Case 78             ' Customer Group
                '    strXValueCaption = "Customer Group"
                '    strXValueID = "ISNULL(fk" & i & "0.GroupID, '')"
                '    strXValueDs = "ISNULL(fk" & i & "1.SubDescr,'[Group not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = rl.CustomerID " & _
                '        "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

                'Case 79             ' Vendor Group
                '    strXValueCaption = "Vendor Group"
                '    strXValueID = "ISNULL(fk" & i & "0.GroupID, '')"
                '    strXValueDs = "ISNULL(fk" & i & "1.SubDescr,'[Group not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = rl.VendorID " & _
                '        "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case Else
        End Select

        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function

    Public Function GetXValueMISASS0(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i, j As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1               ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(rl.CustomerID,'')"
                strXValueDs = "ISNULL( rl.CustomerName,'[Customer not Specified]')"
                strXValJoinON &= " "

            Case 11              ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(rl.VendorID,'')"
                strXValueDs = "ISNULL( rl.VendorName,'[Vendor not Specified]')"
                strXValJoinON &= " "

            Case 36              ' Jobworker
                strXValueCaption = "Jobworker"
                strXValueID = "ISNULL(rl.JobworkerID,'') "
                strXValueDs = "ISNULL(rl.JobworkerName,'[Jobworker Not Specified]')"


            Case 16             '  Processor
                strXValueCaption = "Processor"
                strXValueID = "ISNULL(rl.ProcessorID,'')"
                strXValueDs = "ISNULL(rl.ProcessorName,'[Processor Not Specified]')"


            Case 31              ' Supplier
                strXValueCaption = "Supplier"
                strXValueID = " ISNULL(rl.SupplierID,'')  "
                strXValueDs = "ISNULL(rl.SupplierName,'[Supplier Not Specified]')"
                'Case 78             ' Customer Group
                '    strXValueCaption = "Customer Group"
                '    strXValueID = "ISNULL(fk" & i & "0.GroupID, '')"
                '    strXValueDs = "ISNULL(fk" & i & "1.SubDescr,'[Group not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = rl.CustomerID " & _
                '        "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

                'Case 79             ' Vendor Group
                '    strXValueCaption = "Vendor Group"
                '    strXValueID = "ISNULL(fk" & i & "0.GroupID, '')"
                '    strXValueDs = "ISNULL(fk" & i & "1.SubDescr,'[Group not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = rl.VendorID " & _
                '        "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"


            Case Else
        End Select

        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function

    ' Added By Amit Tiwari On 05-Dec-2014 For Customer Supplier And Material Wise Purchase Requirement Report
    Public Function GetXValueMISCSMWisePurReq(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i, j As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1               ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(POHdr.CustomerID,'')"
                strXValueDs = "ISNULL(CUST.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= "INNER JOIN POMRPHDR PMHDR ON PMHDR.PROWID = CS.POMRPHDRID" & _
                                 "INNER JOIN POITEMDTL PIDTL ON PIDTL.PROWID = PMHDR.POITEMDTLID " & _
                                 "Inner Join POItemHdr on POItemHdr.pRowID = PIDTL.POItemHdrID " & _
                                 "Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                                 "LEFT JOIN ASSOHEADER CUST ON CUST.PROWID = POHDR.CUSTOMERID"

            Case 11              ' Supplier
                strXValueCaption = "Supplier"
                strXValueID = "ISNULL(CS.VendorID,'')"
                strXValueDs = "ISNULL(VEND.DisplayName,'[Supplier not Specified]')"
                strXValJoinON &= "LEFT JOIN ASSOHEADER VEND ON VEND.PROWID = CS.VENDORID"

            Case 21              ' Material
                strXValueCaption = "Material"
                strXValueID = "ISNULL(CS.MaterialID,'') "
                strXValueDs = "ISNULL(MM.ItemDescr,'[Material Not Specified]')"
                strXValJoinON &= "LEFT JOIN VWMATERIALMST MM ON MM.PROWID = CS.MATERIALID"

            Case Else
        End Select

        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function

    ' Added By Amit Tiwari On 11-Dec-2014 For Purchase Rate Comparison Report For Finished Goods & Raw Material
    Public Function GetXValueMISPurRateComparison(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i, j As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1               ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(CHDR.VENDORID,'')"
                strXValueDs = "ISNULL(ASSOHDR.NAME, '[Vendor Not Specified]')"
                strXValJoinON &= " LEFT JOIN ASSOHEADER ASSOHDR ON ASSOHDR.PROWID = CHDR.VENDORID AND CHDR.NUMVAL1 = 1 AND CHDR.TRXTYPE = 11  " & _
                                 " LEFT JOIN CHALLANDTL CDTL ON CDTL.CHALLANHDRID = CHDR.PROWID "

            Case 2              ' Item
                strXValueCaption = "Item"
                strXValueID = "ISNULL(CDTL.ITEMID,'')"
                strXValueDs = "ISNULL(IM.ITEMDESCR,'[Item Not Specified]')"
                strXValJoinON &= "LEFT JOIN ITEMMST IM ON IM.PROWID = CDTL.ITEMID AND CHDR.NUMVAL1 = 1"

            Case 3               ' Supplier
                strXValueCaption = "Supplier"
                strXValueID = "ISNULL(CHDR.VENDORID,'')"
                strXValueDs = "ISNULL(ASSOHDR.NAME, '[Supplier Not Specified]')"
                strXValJoinON &= " LEFT JOIN ASSOHEADER ASSOHDR ON ASSOHDR.PROWID = CHDR.VENDORID AND CHDR.NUMVAL1 = 0 AND CHDR.TRXTYPE = 11  " & _
                                 " LEFT JOIN CHALLANDTL CDTL ON CDTL.CHALLANHDRID = CHDR.PROWID "

            Case 4              ' Material
                strXValueCaption = "Material"
                strXValueID = "ISNULL(CDTL.ITEMID,'')"
                strXValueDs = "ISNULL(MM.ITEMDESCR,'[Material Not Specified]')"
                strXValJoinON &= "LEFT JOIN VWMATERIALMST MM ON MM.PROWID = CDTL.ITEMID AND CHDR.NUMVAL1 = 0"

            Case Else
        End Select

        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function

    Public Function GetXValueItemMaster2(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "2.pGenRowID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = ItemMst.CatgID "

            Case 2              ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                strXValueID = "ISNULL(fk" & i & "2.pGenRowID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Product Sub Category not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = ItemMst.SubCatgID "

            Case 3              ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(fk" & i & "2.pGenRowID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = ItemMst.ProdID "

            Case 4              ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(ItemMst.SourceID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Inner Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ItemMst.SourceID And AssoType = '02' "

            Case 5              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(ItemMst.SourceID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Inner Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ItemMst.SourceID And AssoType = '01' "
            Case Else
        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function

    Public Function GetXValueLogistic(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = " ISNULL(iHdr.CustomerID,'') "
                strXValueDs = " ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') "
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = iHdr.CustomerID "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValueID = " ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'Department'),'') "
                strXValueDs = " ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]') "
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = iHdr.CustomerID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = dbo.getPOIdsFromInvoice(iHdr.pRowID,'Department') " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "

            Case 3              ' Buyer
                strXValueCaption = "Buyer"
                If intRowIdx1 <> 1 AndAlso intRowIdx2 <> 1 AndAlso Val(FrontObject.RetrieveInfo("AssoHeader", "CONVERT(INT,AssociateTypeID) = 1", "COUNT(*)")) > 1 Then
                    strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - ' + "
                End If
                strXValueID = " ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'Buyer'),'')"
                strXValueDs &= " ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = iHdr.CustomerID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = dbo.getPOIdsFromInvoice(iHdr.pRowID,'Buyer') "
            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                ' If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = " ISNULL(fk" & i & "1.CountryID,'') "
                strXValueDs &= " ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]') "
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = iHdr.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = " ISNULL(iHdr.VendorID,'') "
                strXValueDs = " ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') "
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ihdr.VendorID "

            Case 12             ' Vendor Contact
                strXValueCaption = "Vendor Contact"
                If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = " ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'VendorContact'),'') "
                strXValueDs &= " ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]') "
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = ihdr.VendorID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'VendorContact'),'')"
            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                strXValueID = " ISNULL(fk" & i & "1.ZoneID,'')"
                strXValueDs &= " ISNULL(fk" & i & "2.MainDescr,'[Zone not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = iHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '02' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID "

            Case 21             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = " ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'Team'),'') "
                strXValueDs = " ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'Team'),'')"

            Case 23             ' M R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))
                strXValueID = " ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'MR'),'') "
                strXValueDs = " ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]') "
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'MR'),'')"

            Case 25             ' L R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"))
                strXValueID = " ISNULL(iHdr.LRID,'') "
                strXValueDs = " ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]') "
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = iHdr.LRID "

            Case 31             ' Season
                strXValueCaption = "Season"
                strXValueID = " ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'Season'),'') "
                strXValueDs = " ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]') "
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'Season'),'') "

            Case 32             ' Price Term 
                strXValueCaption = "Price Terms"
                strXValueID = " ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'PriceTerms'),'') "
                strXValueDs = " ISNULL(fk" & i & "0.MainDescr,'[Price Term not Specified]') "
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'PriceTerms'),'') "

            Case 33             ' Payment Term
                strXValueCaption = "Payment Terms"
                strXValueID = " ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'PaymentTerms'),'') "
                strXValueDs = " ISNULL(fk" & i & "0.MainDescr,'[Price Term not Specified]') "
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'PaymentTerms'),'') "


            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = " ISNULL(fk" & i & "2.chrVal1,'') "
                strXValueDs = " ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]') "
                strXValJoinON &= " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'Product'),'') " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                strXValueID = " ISNULL(fk" & i & "1.chrVal3,'')"
                strXValueDs &= " ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'Product'),'') " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "
            Case 38           ' Product
                strXValueCaption = "Product"
                strXValueID = " ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'Product'),'') "
                strXValueDs = " ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]') "
                strXValJoinON &= " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID =ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'Product'),'') "

            Case 57           ' PO Level
                strXValueCaption = "PO Level"
                strXValueID = " ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'POLevel'),'') "
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[PO Level not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = ISNULL(dbo.getPOIdsFromInvoice(iHdr.pRowID,'POLevel'),'') "

            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, iHdr.CustomerID)"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = iHdr.CustomerID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(iHdr.VendorID,''))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = iHdr.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"
            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function

    Public Function GetXValueItemStatus(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i, iVal As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(POHdr.CustomerID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValueID = "ISNULL(POHdr.DeptID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.DeptID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "

            Case 3              ' Buyer
                strXValueCaption = "Buyer"
                If intRowIdx1 <> 1 AndAlso intRowIdx2 <> 1 AndAlso Val(FrontObject.RetrieveInfo("AssoHeader", "CONVERT(INT,AssociateTypeID) = 1", "COUNT(*)")) > 1 Then
                    strXValueDs &= "(CASE WHEN ISNULL(POHdr.BuyerID,'') = '' Then '' ELSE ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - ' END) + "
                End If
                strXValueID = "ISNULL(POHdr.BuyerID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.BuyerID "

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(POHdr.VendorID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID "

            Case 12             ' Vendor Contact
                strXValueCaption = "Vendor Contact"
                If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                strXValueID = "ISNULL(POHdr.VendorID,'')"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.MerchID "

            Case 14             ' Vendor Location
                strXValueCaption = "Vendor Location"
                strXValueID = "ISNULL(fk" & i & "1.pRowID,ISNULL(fk" & i & "1b.pRowID,''))"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,ISNULL(fk" & i & "1b.DisplayName,'[In House]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = QRHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AssoMainID = '02' AND fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = QRHdr.VendorAddress " & _
                    " Left Join AssoAddress fk" & i & "1b on fk" & i & "1b.AssoMainID = '02' AND fk" & i & "1b.AssoID = fk" & i & "0.pRowID And fk" & i & "1b.AddrType = '01' "

            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Zone not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '02' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID "

            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "2.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                strXValueID = "ISNULL(fk" & i & "1.chrVal3,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 38           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(fk" & i & "1.pGenRowID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID "

            Case 39              ' PO No
                strXValueCaption = "PO No."
                strXValueID = "ISNULL(POHdr.pRowID,'')"
                strXValueDs = "ISNULL(POHdr.BuyerPONo,'[PO No. not Specified]')"
                'strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID "

            Case 40              ' Invoice No
                strXValueCaption = "Invoice No."
                strXValueID = "ISNULL(IHdr.pRowID,'')"
                strXValueDs = "ISNULL(IHdr.InvNo,'[Invoice No. not Specified]')"
                'strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID "

                'Case 41             ' Supplier
                '    strXValueCaption = "Supplier"
                '    strXValueID = "ISNULL(VPOHdr.VendorID,'')"
                '    strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Supplier not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = VPOHdr.VendorID And fk" & i & "0.AssoType = 16 "

                'Case 42             ' Processor
                '    strXValueCaption = "Processor"
                '    strXValueID = "ISNULL(VPOHdr.VendorID,'')"
                '    strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Processor not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = VPOHdr.VendorID And fk" & i & "0.AssoType = 17 "

                'Case 43             ' JobWorker
                '    strXValueCaption = "JobWorker"
                '    strXValueID = "ISNULL(VPOHdr.VendorID,'')"
                '    strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[JobWorker not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = VPOHdr.VendorID And fk" & i & "0.AssoType = 18 "

                'Case 44             ' Internal JobWorker/ Production Unit
                '    strXValueCaption = "Production Unit"
                '    strXValueID = "ISNULL(VPOHdr.VendorID,'')"
                '    strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Production Unit not Specified]')"
                '    strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pRowID = VPOHdr.VendorID And fk" & i & "0.GenID = 445 "

            Case 51           ' Base Material Category
                strXValueCaption = "Material Category"
                strXValueID = "ISNULL(fk" & i & "1.CategoryID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.CategoryDs,'[Material Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 52           ' Base Material
                strXValueCaption = "Base Material"
                strXValueID = "ISNULL(fk" & i & "0.BaseMatID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.ItemDescr,'[Base Material not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join vwMaterialMst fk" & i & "1 on fk" & i & "1.pRowID = fk" & i & "0.BaseMatID "

            Case 78             ' Customer Group
                strXValueCaption = "Customer Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, POHdr.CustomerID)"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Customer Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case 79             ' Vendor Group
                strXValueCaption = "Vendor Group"
                strXValueID = "ISNULL(fk" & i & "0.GroupID, ISNULL(POHdr.VendorID,''))"
                strXValueDs = "ISNULL(fk" & i & "1.SubDescr,ISNULL(fk" & i & "0.DisplayName,'[Vendor Group not Specified]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                    "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function

    Public Function GetXValueCommisssion(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON, strXValWhere As String
        Dim i, iVal As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = "" : strXValWhere = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(RcptHdr.AssoID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = RcptHdr.AssoID "
                strXValWhere = " And Convert(int,RcptHdr.AssociateTypeID) = 1 "

            Case 2              ' Customer Department
                strXValueCaption = "Customer Department"
                strXValueID = "ISNULL(DNHdr.DepartmentID,'')"
                strXValueDs = "ISNULL(fk" & i & "2.MainDescr,'[Department not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = DNHdr.AssoID " & _
                    " Left Join AssoDepartment fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = DNHdr.DepartmentID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.DeptID "
                strXValWhere = " And Convert(int,RcptHdr.AssociateTypeID) = 1 "

                'Case 3              ' Buyer
                '    strXValueCaption = "Buyer"
                '    If intRowIdx1 <> 1 AndAlso intRowIdx2 <> 1 AndAlso Val(FrontObject.RetrieveInfo("AssoHeader", "CONVERT(INT,AssociateTypeID) = 1", "COUNT(*)")) > 1 Then
                '        strXValueDs &= "(CASE WHEN ISNULL(POHdr.BuyerID,'') = '' Then '' ELSE ISNULL(fk" & i & "0.DisplayName,'[Customer not Specified]') +' - ' END) + "
                '    End If
                '    strXValueID = "ISNULL(POHdr.BuyerID,'')"
                '    strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Buyer not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                '        " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.BuyerID "

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = RcptHdr.AssoID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "
                strXValWhere = " And Convert(int,RcptHdr.AssociateTypeID) = 1 "

            Case 11             ' Vendor
                strXValueCaption = "Vendor"
                strXValueID = "ISNULL(RcptHdr.AssoID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = RcptHdr.AssoID "
                strXValWhere = " And Convert(int,RcptHdr.AssociateTypeID) = 2 "

                'Case 12             ' Vendor Contact
                '    strXValueCaption = "Vendor Contact"
                '    If intRowIdx1 <> 11 And intRowIdx2 <> 11 Then strXValueDs &= "ISNULL(fk" & i & "0.DisplayName,'[Vendor not Specified]') +' - '+"
                '    strXValueID = "ISNULL(POHdr.VendorID,'')"
                '    strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,'[Vendor Contact not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                '        " Left Join AssoContact fk" & i & "1 on fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.pRowID = POHdr.MerchID "

            Case 14             ' Vendor Location
                strXValueCaption = "Vendor Location"
                strXValueID = "ISNULL(fk" & i & "1.pRowID,ISNULL(fk" & i & "1b.pRowID,''))"
                strXValueDs &= "ISNULL(fk" & i & "1.DisplayName,ISNULL(fk" & i & "1b.DisplayName,'[In House]'))"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = RcptHdr.AssoID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AssoMainID = '02' AND fk" & i & "1.AssoID = fk" & i & "0.pRowID  " & _
                    " Left Join AssoAddress fk" & i & "1b on fk" & i & "1b.AssoMainID = '02' AND fk" & i & "1b.AssoID = fk" & i & "0.pRowID And fk" & i & "1b.AddrType = '01' "
                strXValWhere = " And Convert(int,RcptHdr.AssociateTypeID) = 2 "

            Case 16             ' Vendor Zone
                strXValueCaption = "Vendor Zone"
                strXValueID = "ISNULL(fk" & i & "1.ZoneID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Zone not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = RcptHdr.AssoID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '02' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.ZoneID "
                strXValWhere = " And Convert(int,RcptHdr.AssociateTypeID) = 2 "

            Case 21             ' Team
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01"))
                strXValueID = "ISNULL(POHdr.TeamID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.TeamDescr,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID "

            Case 22             ' Team Coordinator
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06"))
                strXValueID = "ISNULL(fk" & i & "0.CoUserID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.UserName,'[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")), "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join TeamHdr fk" & i & "0 on fk" & i & "0.pRowID = POHdr.TeamID " & _
                    " Left Join UserMaster fk" & i & "1 on fk" & i & "1.pUserID = fk" & i & "0.CoUserID "

            Case 23             ' M R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"))
                strXValueID = "ISNULL(POHdr.MRTeam,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.MRTeam "

            Case 24             ' Q R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"))
                strXValueID = "ISNULL(POHdr.QRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QRID "

            Case 25             ' L R
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"))
                strXValueID = "ISNULL(POHdr.LRID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.LRID "

            Case 26             ' Q P A
                strXValueCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"))
                strXValueID = "ISNULL(POHdr.QPAID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.UserName,'[" & Replace(strXValueCaption, "'", "''") & " not Specified]')"
                strXValJoinON &= " Left Join SubTeamHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.QPAID "

            Case 40           ' Item Repeat Status
                strXValueCaption = "Item Status"
                strXValueID = "(CASE WHEN ISNULL(POItemHdr.ItemRepeat,dbo.IsSKURepeat(POItemHdr.pRowID)) > 0 THEN 'REPEAT' ELSE 'NEWITEM' END)"
                strXValueDs = "(CASE WHEN ISNULL(POItemHdr.ItemRepeat,dbo.IsSKURepeat(POItemHdr.pRowID)) > 0 THEN 'Repeat Item' ELSE 'New Item' END)"

            Case 31             ' Season
                strXValueCaption = "Season"
                strXValueID = "ISNULL(POHdr.SeasonID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Season not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.SeasonID "

            Case 32             ' Price Term
                strXValueCaption = "Price Terms"
                strXValueID = "ISNULL(POHdr.PriceTermID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Price Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.PriceTermID "

            Case 33             ' Payment Term
                strXValueCaption = "Payment Terms"
                strXValueID = "ISNULL(POHdr.PaymentID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Payment Term not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.PaymentID "

            Case 34             ' Shipment Terms
                strXValueCaption = "Shipment Terms"
                strXValueID = "ISNULL(POHdr.ShipmentTerms,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Shipment Terms Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.ShipmentTerms "

            Case 36           ' Product Category
                strXValueCaption = "Product Category"
                strXValueID = "ISNULL(fk" & i & "2.chrVal1,'')"
                strXValueDs = "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 37           ' Product Sub Category
                strXValueCaption = "Product Sub Category"
                'If intRowIdx1 <> 36 And intRowIdx2 <> 36 Then strXValueDs &= "ISNULL(fk" & i & "3.MainDescr,'[Product Category not Specified]') +' - '+ "
                strXValueID = "ISNULL(fk" & i & "1.chrVal3,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Product Sub-Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.chrVal3 " & _
                    " Left Join GenMst fk" & i & "3 on fk" & i & "3.pGenRowID = fk" & i & "2.chrVal1 "

            Case 38           ' Product
                strXValueCaption = "Product"
                strXValueID = "ISNULL(fk" & i & "1.pGenRowID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Product not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.ProdID "

            Case 39           ' Item Ref No.
                strXValueCaption = "Item Ref"
                strXValueID = "ISNULL(POItemHdr.ItemID,'')"
                strXValueDs = "(CASE WHEN ISNULL(POItemHdr.CustomerItemRef,'') <> '' THEN ISNULL(POItemHdr.CustomerItemRef,'') ELSE ISNULL(POItemHdr.ItemSet,'') END)"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID "

            Case 41           ' Ship Via
                strXValueCaption = "Ship Via"
                strXValueID = "ISNULL(POItemHdr.ShipModeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Ship Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.ShipModeID "

            Case 42           ' Port of Loading
                strXValueCaption = "Port of Loading"
                strXValueID = "ISNULL(POItemHdr.PortofLoadingID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Port of Loading not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.PortofLoadingID "

            Case 43           ' Port of Discharge
                strXValueCaption = "Port of Discharge"
                strXValueID = "ISNULL(POItemHdr.PortOfDischargeID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[Port of Discharge Via not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POItemHdr.PortOfDischargeID "

            Case 55           ' Quota Category
                strXValueCaption = "Quota Category"
                strXValueID = "ISNULL(fk" & i & "0.QCatgID,'')"
                strXValueDs = "ISNULL(fk" & i & "1.MainDescr,'[Quota Category not Specified]')"
                strXValJoinON &= " Left Join ItemMst fk" & i & "0 on fk" & i & "0.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenRowID = fk" & i & "0.QCatgID "

            Case 56           ' Order Type
                strXValueCaption = "Order Type"
                strXValueID = "ISNULL(POHdr.OrderType,0)"
                strXValueDs = "(Case POHdr.OrderType When 2 Then 'Promotional' When 1 Then 'Repeat' Else 'Initial' End)"

            Case 57           ' PO Level
                strXValueCaption = "PO Level"
                strXValueID = "ISNULL(POHdr.POLevelID,'')"
                strXValueDs = "ISNULL(fk" & i & "0.MainDescr,'[PO Level not Specified]')"
                strXValJoinON &= " Left Join GenMst fk" & i & "0 on fk" & i & "0.pGenRowID = POHdr.POLevelID "

                'Case 78             ' Customer Group
                '    strXValueCaption = "Customer Group"
                '    strXValueID = "ISNULL(fk" & i & "0.GroupID, '')"
                '    strXValueDs = "ISNULL(fk" & i & "1.SubDescr,'[Group not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.CustomerID " & _
                '        "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"

                'Case 79             ' Vendor Group
                '    strXValueCaption = "Vendor Group"
                '    strXValueID = "ISNULL(fk" & i & "0.GroupID, '')"
                '    strXValueDs = "ISNULL(fk" & i & "1.SubDescr,'[Group not Specified]')"
                '    strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = POHdr.VendorID " & _
                '        "Left Join GenMst fk" & i & "1 on fk" & i & "1.pGenrowID = fk" & i & "0.GroupID"


            Case Else

        End Select
        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        mCol.Add(strXValWhere, "Where")
        Return mCol
    End Function

    Public Function GetXValueTaskToDo(ByVal intRowIdx As Integer, ByVal intRowIdx1 As Integer, ByVal intRowIdx2 As Integer, ByVal intGroupIdx As Integer) As Collection
        Dim strXValueDs, strXValueID, strXValueCaption, strXValueSeq, strXValJoinON As String
        Dim i, j As Integer

        i = intGroupIdx : strXValueCaption = "" : strXValueDs = "" : strXValueID = "" : strXValueSeq = "" : strXValJoinON = ""
        Select Case intRowIdx
            Case 1              ' Customer
                strXValueCaption = "Customer"
                strXValueID = "ISNULL(t.CustomerID,'')"
                strXValueDs = "ISNULL(t.Customer,'[InHouse]')"
                strXValJoinON &= ""

            Case 2              ' Department
                strXValueCaption = "Department"
                strXValueID = "ISNULL(t.DepartmentID,'')"
                strXValueDs = "ISNULL(t.Department,'[Department not Specified]')"
                strXValJoinON &= ""

            Case 6             ' Customer Country
                strXValueCaption = "Customer Country"
                strXValueID = "ISNULL(fk" & i & "1.CountryID,'')"
                strXValueDs &= "ISNULL(fk" & i & "2.MainDescr,'[Country not Specified]')"
                strXValJoinON &= " Left Join AssoHeader fk" & i & "0 on fk" & i & "0.pRowID = t.CustomerID " & _
                    " Left Join AssoAddress fk" & i & "1 on fk" & i & "1.AddrType = '01' And fk" & i & "1.AssoID = fk" & i & "0.pRowID And fk" & i & "1.AssoMainID = '01' " & _
                    " Left Join GenMst fk" & i & "2 on fk" & i & "2.pGenRowID = fk" & i & "1.CountryID "

            Case 7             ' Task
                strXValueCaption = "Task"
                strXValueID = "ISNULL(t.TaskID,'')"
                strXValueDs = "ISNULL(t.Task,'[Task not Specified]')"
                strXValJoinON &= ""

            Case 8              ' User
                strXValueCaption = "User"
                strXValueID = "ISNULL(t.UserID,'')"
                strXValueDs = "ISNULL(t.UserName,'[User not Specified]')"
                strXValJoinON &= ""

            Case Else
        End Select

        Dim mCol As New Collection
        mCol.Add(strXValueCaption, "XValueCaption")
        mCol.Add(strXValueDs, "XValueDs")
        mCol.Add(strXValueID, "XValueID")
        If Trim(strXValueSeq) = "" Then strXValueSeq = "0"
        mCol.Add(strXValueSeq, "XValueSeq")
        mCol.Add(strXValJoinON, "JoinON")
        Return mCol
    End Function
#End Region

#Region " Get Selection Param Index from X Value "
    Public Function GetXValueMapping(ByVal intRowDataIdx As Integer) As Integer
        Dim intParamInfoIdx As Integer

        intParamInfoIdx = -1
        Try
            intParamInfoIdx = colMapping.Item("ROWDATA" & Format(intRowDataIdx, "0"))
        Catch ex As Exception
        End Try

        Return intParamInfoIdx
    End Function
    Private Function InitXValueMappingPurchaseOrder() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")              ' Customer
        mCol.Add("84", "ROWDATA2")              ' Customer Department
        mCol.Add("83", "ROWDATA3")              ' Buyer
        mCol.Add("85", "ROWDATA6")              ' Customer Country
        mCol.Add("82", "ROWDATA11")             ' Vendor
        mCol.Add("86", "ROWDATA12")             ' Vendor Contact
        mCol.Add("88", "ROWDATA16")             ' Vendor Zone
        mCol.Add("92", "ROWDATA21")             ' Team
        mCol.Add("112", "ROWDATA22")            ' Co-ordinator
        mCol.Add("93", "ROWDATA23")             ' MR
        mCol.Add("94", "ROWDATA24")             ' QR
        mCol.Add("95", "ROWDATA25")             ' LR
        mCol.Add("96", "ROWDATA26")             ' QPA
        mCol.Add("116", "ROWDATA30")            ' Season + Part
        mCol.Add("97", "ROWDATA31")             ' Season
        mCol.Add("99", "ROWDATA32")             ' Price Term
        mCol.Add("100", "ROWDATA33")            ' Payment Term
        mCol.Add("101", "ROWDATA34")            ' Shipment Terms
        mCol.Add("89", "ROWDATA36")             ' Product Category
        mCol.Add("90", "ROWDATA37")             ' Product Sub-Category
        mCol.Add("91", "ROWDATA38")             ' Product
        mCol.Add("60", "ROWDATA39")             ' Customer Item Ref
        mCol.Add("32", "ROWDATA40")             ' Item Repeat Status
        mCol.Add("107", "ROWDATA41")            ' Ship Via
        mCol.Add("108", "ROWDATA42")            ' Port Of Loading
        mCol.Add("109", "ROWDATA43")            ' Port Of Discharge
        mCol.Add("102", "ROWDATA51")            ' Base Material Category
        mCol.Add("103", "ROWDATA52")            ' Base Material
        mCol.Add("104", "ROWDATA53")            ' Production Route
        mCol.Add("105", "ROWDATA54")            ' Composition
        mCol.Add("106", "ROWDATA55")            ' Quota Category
        mCol.Add("25", "ROWDATA56")             ' Order Type
        mCol.Add("29", "ROWDATA57")             ' PO Level
        mCol.Add("28", "ROWDATA58")             ' Color Code
        mCol.Add("111", "ROWDATA81")            ' Activity
        mCol.Add("115", "ROWDATA29")            ' Responsibility
        mCol.Add("116", "ROWDATA78")            ' Customer Group
        mCol.Add("117", "ROWDATA79")            ' Vendor Gropu 
        Return mCol
    End Function

    Private Function InitXValueMappingSampling() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")              ' Customer
        mCol.Add("82", "ROWDATA11")             ' Vendor
        mCol.Add("83", "ROWDATA3")              ' Buyer
        mCol.Add("84", "ROWDATA2")              ' Customer Department
        mCol.Add("85", "ROWDATA6")              ' Customer Country
        mCol.Add("86", "ROWDATA12")             ' Vendor Contact
        mCol.Add("88", "ROWDATA16")             ' Vendor Zone
        mCol.Add("89", "ROWDATA36")             ' Product Category
        mCol.Add("90", "ROWDATA37")             ' Product Sub-Category
        mCol.Add("91", "ROWDATA38")             ' Product
        mCol.Add("92", "ROWDATA21")             ' Team
        mCol.Add("93", "ROWDATA23")             ' MR
        mCol.Add("94", "ROWDATA24")             ' QR
        mCol.Add("95", "ROWDATA25")             ' LR
        mCol.Add("96", "ROWDATA26")             ' QPA
        mCol.Add("97", "ROWDATA31")             ' Season
        mCol.Add("99", "ROWDATA32")             ' Price Term

        mCol.Add("100", "ROWDATA47")             ' Theme
        mCol.Add("102", "ROWDATA30")             ' Season + Part
        mCol.Add("103", "ROWDATA46")             ' Brand
        mCol.Add("104", "ROWDATA48")             ' Classificaton
        mCol.Add("105", "ROWDATA51")             ' Base Material Category
        mCol.Add("106", "ROWDATA52")             ' Base Material
        mCol.Add("107", "ROWDATA81")             ' Sample TnA Activity
        mCol.Add("108", "ROWDATA29")             ' Sample TnA Responsibility
        mCol.Add("116", "ROWDATA78")            ' Customer Group
        mCol.Add("117", "ROWDATA79")            ' Vendor Gropu 

        Return mCol
    End Function
    Private Function InitXValueMappingItemMst() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")              ' Customer
        mCol.Add("82", "ROWDATA11")             ' Vendor
        mCol.Add("83", "ROWDATA36")             ' Product Category
        mCol.Add("84", "ROWDATA37")             ' Product Sub-Category
        mCol.Add("85", "ROWDATA38")             ' Product
        mCol.Add("86", "ROWDATA95")             ' Collection
        Return mCol
    End Function
    Private Function InitXValueMappingMISASS0() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")              ' Customer
        mCol.Add("82", "ROWDATA11")             ' Vendor
        mCol.Add("83", "ROWDATA36")             ' Product Category
        mCol.Add("84", "ROWDATA16")             ' Zone
        mCol.Add("85", "ROWDATA6")              ' Country
        Return mCol
    End Function
    Private Function InitXValueMappingQuality() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")              ' Customer
        mCol.Add("82", "ROWDATA2")              ' Vendor
        mCol.Add("83", "ROWDATA3")              ' Location
        mCol.Add("84", "ROWDATA4")              ' Vendor Zone
        mCol.Add("85", "ROWDATA5")              ' Product Category
        mCol.Add("86", "ROWDATA6")              ' Product
        mCol.Add("87", "ROWDATA7")              ' Team
        mCol.Add("88", "ROWDATA8")              ' MR
        mCol.Add("89", "ROWDATA9")              ' LR
        mCol.Add("90", "ROWDATA10")             ' QR
        Return mCol
    End Function

    Private Function InspectionPeriodicMapping() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")                  ' Customer|230
        mCol.Add("82", "ROWDATA11")                  ' Vendor|232
        mCol.Add("83", "ROWDATA3")                  ' Buyer|231
        mCol.Add("84", "ROWDATA2")                  ' Department|10
        mCol.Add("85", "ROWDATA6")                  ' Customer Country|2071
        mCol.Add("86", "ROWDATA12")                  ' Contact|233
        mCol.Add("87", "ROWDATA14")                  ' Location|255
        mCol.Add("88", "ROWDATA16")                  ' Vendor Zone|15
        mCol.Add("89", "ROWDATA36")                  ' Product Category|204
        mCol.Add("90", "ROWDATA37")                  ' Product Sub Category|200
        mCol.Add("91", "ROWDATA38")                  ' Product|205
        mCol.Add("92", "ROWDATA21")                  ' Team|247
        mCol.Add("93", "ROWDATA23")                  ' M R|248
        mCol.Add("94", "ROWDATA24")                  ' Q R|249
        mCol.Add("95", "ROWDATA28")                  ' QA Inspector|349
        mCol.Add("96", "ROWDATA25")                  ' L R|250
        mCol.Add("97", "ROWDATA26")                  ' Q P A|251
        mCol.Add("98", "ROWDATA31")                  ' Season|203
        mCol.Add("99", "ROWDATA30")                  ' Season + Part|905
        mCol.Add("100", "ROWDATA57")                  ' PO Level|778
        mCol.Add("101", "ROWDATA59")                  ' Project Name|799
        mCol.Add("102", "ROWDATA47")                  ' Theme|973
        mCol.Add("103", "ROWDATA46")                  ' Brand|975
        mCol.Add("104", "ROWDATA48")                  ' Classification|974
        mCol.Add("105", "ROWDATA51")                  ' Base Material Category|215
        mCol.Add("106", "ROWDATA52")                  ' Base Material|900
        mCol.Add("107", "ROWDATA53")                  ' Production Route|229
        mCol.Add("108", "ROWDATA54")                  ' Composition|237
        mCol.Add("109", "ROWDATA55")                  ' Q Category|238
        mCol.Add("110", "ROWDATA81")                  ' Activity|330
        mCol.Add("111", "ROWDATA91")                  ' QL<sup>Major</sup>|272
        mCol.Add("112", "ROWDATA92")                  ' QL<sup>Minor</sup>|272
        mCol.Add("113", "ROWDATA93")                  ' Inspection Level|271
        mCol.Add("114", "ROWDATA96")                  ' Type of Inspection|505
        mCol.Add("115", "ROWDATA97")                  ' Inspection Plan|510
        mCol.Add("116", "ROWDATA98")                  ' Sampling Plan|515
        mCol.Add("117", "ROWDATA88")                  ' Defect Group
        mCol.Add("118", "ROWDATA89")                  ' Defect
        mCol.Add("120", "ROWDATA78")                  ' Customer Group
        mCol.Add("121", "ROWDATA79")                  ' Vendor Gropu 
        Return mCol
    End Function
    Private Function InitXValueMappingItemMaster2() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")              ' Product Category
        mCol.Add("82", "ROWDATA2")              ' Product-Sub Category
        mCol.Add("83", "ROWDATA3")              ' Product
        mCol.Add("84", "ROWDATA4")              ' Vendor
        mCol.Add("85", "ROWDATA5")              ' Customer
        Return mCol
    End Function
    Private Function InitXValueMappingPoCount() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")              ' Product Category
        mCol.Add("82", "ROWDATA2")              ' Product-Sub Category
        mCol.Add("83", "ROWDATA3")              ' Product
        mCol.Add("84", "ROWDATA4")              ' Vendor
        mCol.Add("85", "ROWDATA5")              ' Customer
        Return mCol
    End Function
    Private Function InitXValueMappingSampleCount() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")              ' Product Category
        mCol.Add("82", "ROWDATA2")              ' Product-Sub Category
        mCol.Add("83", "ROWDATA3")              ' Product
        mCol.Add("84", "ROWDATA4")              ' Vendor
        mCol.Add("85", "ROWDATA5")              ' Customer
        Return mCol
    End Function

    Private Function InitXValueBuyerMaster() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA150")              ' Customer
        mCol.Add("82", "ROWDATA151")              ' Buyer
        mCol.Add("83", "ROWDATA152")              ' Country
        mCol.Add("103", "ROWDATA153")             ' Industry
        mCol.Add("104", "ROWDATA154")             ' Business Nature
        mCol.Add("84", "ROWDATA155")              ' Enquiry Source
        mCol.Add("85", "ROWDATA156")              ' Product Category
        mCol.Add("86", "ROWDATA157")              ' Product Sub Category
        mCol.Add("87", "ROWDATA158")              ' Product Type
        Return mCol
    End Function

    Private Function InitXValueMappingLogistics() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")              ' Customer
        mCol.Add("82", "ROWDATA11")             ' Vendor
        mCol.Add("83", "ROWDATA3")              ' Buyer
        mCol.Add("84", "ROWDATA2")              ' Customer Department
        mCol.Add("85", "ROWDATA6")              ' Customer Country
        mCol.Add("86", "ROWDATA12")             ' Vendor Contact
        mCol.Add("88", "ROWDATA16")             ' Vendor Zone
        mCol.Add("89", "ROWDATA36")             ' Product Category
        mCol.Add("90", "ROWDATA37")             ' Product Sub-Category
        mCol.Add("91", "ROWDATA38")             ' Product
        mCol.Add("92", "ROWDATA21")             ' Team
        mCol.Add("93", "ROWDATA23")             ' MR
        mCol.Add("94", "ROWDATA24")             ' QR
        mCol.Add("95", "ROWDATA25")             ' LR
        mCol.Add("96", "ROWDATA26")             ' QPA
        mCol.Add("97", "ROWDATA31")             ' Season
        mCol.Add("99", "ROWDATA32")             ' Price Term
        mCol.Add("116", "ROWDATA78")            ' Customer Group
        mCol.Add("117", "ROWDATA79")            ' Vendor Gropu 
        Return mCol
    End Function

    Private Function InitXValueMappingProductDevelopmentTracking() As Collection
        Dim mCol As New Collection
        mCol.Add("81", "ROWDATA1")              ' Customer
        mCol.Add("82", "ROWDATA11")             ' Vendor
        mCol.Add("83", "ROWDATA3")              ' Buyer    
        mCol.Add("84", "ROWDATA2")              ' Department
        mCol.Add("85", "ROWDATA6")              ' Customer Country
        mCol.Add("86", "ROWDATA16")             ' Vendor Zone
        mCol.Add("87", "ROWDATA36")             ' Product Category
        mCol.Add("88", "ROWDATA37")             ' Product Sub-Category
        mCol.Add("89", "ROWDATA38")             ' Product
        mCol.Add("90", "ROWDATA21")             ' Team
        mCol.Add("91", "ROWDATA23")             ' MR
        mCol.Add("92", "ROWDATA24")             ' QR
        mCol.Add("93", "ROWDATA25")             ' LR
        mCol.Add("94", "ROWDATA26")             ' QPA
        mCol.Add("95", "ROWDATA31")             ' Season
        mCol.Add("96", "ROWDATA51")            ' Base Material Category
        mCol.Add("97", "ROWDATA52")            ' Base Material
        mCol.Add("98", "ROWDATA57")             ' PO Level
        mCol.Add("99", "ROWDATA81")             ' Activity
        mCol.Add("100", "ROWDATA82")             ' Responsiblity
        mCol.Add("101", "ROWDATA83")             ' Sub-Activity
        mCol.Add("116", "ROWDATA78")            ' Customer Group
        mCol.Add("117", "ROWDATA79")            ' Vendor Gropu 
        Return mCol
    End Function

#End Region

#Region " Function to support Anchor  "
    Public Function GetGroupString(ByVal strGrpIDNm As String) As String
        Dim strGrpStr As String
        Dim intGrpLoop As Integer
        Dim arrGroupIDName(), arrGrpRow() As String

        arrGroupIDName = strGrpIDNm.Split("|")
        strGrpStr = ""
        For intGrpLoop = 0 To arrGroupIDName.Length - 1
            arrGrpRow = arrGroupIDName(intGrpLoop).Split("~")
            If arrGrpRow.Length < 3 Then ReDim Preserve arrGrpRow(2)
            If Val(arrGrpRow(0)) >= 0 And Trim(arrGrpRow(1)) <> "" Then
                strGrpStr &= IIf(Trim(strGrpStr) = "", "", "|") & arrGrpRow(0) & "~" & arrGrpRow(1) & "~" & arrGrpRow(2)
            End If
        Next
        Return strGrpStr
    End Function
    Public Function GetParamString2Drill(ByVal strReplaceStringValue As String, ByRef strlParamText As String) As String
        Dim ijk As Integer
        Dim strlParamIDs, arrlParamIDs(), arrlParamText() As String
        Dim arrReplaceStringValue(), arrRow() As String

        ' ---- Verify Values to Replace ------------------------------
        arrReplaceStringValue = strReplaceStringValue.Split("|")
        If Trim(strReplaceStringValue) = "" Or IsNothing(arrReplaceStringValue) Then
            strlParamText = SelectionCriteriaText
            Return SelectionCriteria
        End If
        ' ------------------------------------------------------------

        ' ---- Initialize Array --------------------------------------
        arrlParamIDs = SelectionCriteria.Split("|")
        If arrlParamIDs.Length < 120 Then ReDim Preserve arrlParamIDs(119)
        arrlParamText = SelectionCriteriaText.Split("|")
        If arrlParamText.Length < 40 Then ReDim Preserve arrlParamText(39)
        ' ------------------------------------------------------------

        ' ---- Set Array ---------------------------------------------
        For ijk = 0 To arrReplaceStringValue.Length - 1
            arrRow = arrReplaceStringValue(ijk).Split("~")
            If arrRow.Length < 3 Then ReDim Preserve arrRow(2)
            If Val(arrRow(0)) >= 0 And Val(arrRow(0)) < arrlParamIDs.Length Then
                arrlParamIDs(Val(arrRow(0))) = Trim((arrRow(1)))
                If Val(arrRow(0)) >= 81 And Val(arrRow(0)) < arrlParamIDs.Length Then
                    arrlParamText(Val(arrRow(0)) - 81) = Trim((arrRow(2)))
                End If
            End If
        Next
        ' ------------------------------------------------------------

        ' ---- Initialize Array --------------------------------------
        strlParamIDs = "" : strlParamText = ""
        For ijk = 0 To arrlParamIDs.Length - 1
            strlParamIDs &= IIf(ijk > 0, "|", "") & arrlParamIDs(ijk)
            If ijk < arrlParamText.Length Then strlParamText &= IIf(ijk > 0, "|", "") & arrlParamText(ijk)
        Next
        ' ------------------------------------------------------------

        Return strlParamIDs
    End Function
    Public Function GetSPParamString() As String
        Dim ijk As Integer
        Dim sParam, sValue, arrlParamIDs() As String

        ' ---- Initialize Array --------------------------------------
        arrlParamIDs = SelectionCriteria.Split("|")
        If arrlParamIDs.Length < 150 Then ReDim Preserve arrlParamIDs(149)
        ' ------------------------------------------------------------

        ' ---- Set Array ---------------------------------------------
        sParam = ""
        For ijk = 0 To arrlParamIDs.Length - 1

            sValue = Trim(arrlParamIDs(ijk))
            If ijk >= 1 And ijk <= 5 Then
                sValue = CommonFxn.DateCheck.GetStr2DateToSave(sValue, DateFormat)
            Else : sValue = "'" & Replace(sValue, "'", "''") & "'"
            End If


            sParam &= IIf(Trim(sParam) = "", "", ", ") & " @Param" & Format(ijk, "000") & " = " & Trim(sValue) & ""
        Next
        ' ------------------------------------------------------------


        Return sParam
    End Function
#End Region

End Class





