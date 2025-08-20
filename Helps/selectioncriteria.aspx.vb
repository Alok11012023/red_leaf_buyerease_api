Imports System.Collections.Generic

Namespace BuyerEaseBH
    Partial Class SelectionCriteria
        Inherits System.Web.UI.Page

#Region " Initializations "
        Public CommonFxn As CommonLayer.Common
        Public DicCapFxn As DictionaryCaption
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public strOptionID, strRepID, strCommunityID, intDisplayColNo, strFromDate, strToDate, strMonths, strMoreCriteria, _
            strReportFooter, arrMoreCriteria(), strDefValue, strSetText, strSearchID, strSearchText, strSearchGo, arrCriteria(), _
            strSelCriteria, arrTeam, strTeam, strORSel, strORDel, strActivityGenID, strTempHdrID As String

        Public strRepName, strURepName, strURepID, strDateCaptionText, strDateCaption(20), strDateVal(20), strCboVal(20), _
            strCboCaption(20), strtxtCaption(20), strtxtDataType(20), strChkCaption(20), strTrackingID, strSubCaption, strCaptionConfigPrefix As String
        Public intSkipSelSetting, intDONOTLoadSelSetting, intBehaviour, intDaysSlab, intAmountSlab, intLoop, intDtFormat, i, j, intSkipSelection As Int16
        Dim ds As DataSet
        Public strArr1(), strArr2() As String
        Public blnColorCode, blnPOItemVisibility, blnConfigReport, blnPreConfiguredReport, blnFullSelText, blnSelectItemViaAJAX, blnSelectMaterialViaAJAX As Boolean
        Public blnShowCommercialInfo, IsPOApprovalEnabled, blnSkipSelection As Boolean

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub


        Private Sub Page_PreInit(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.PreInit
            'Skip Selection Criteria -------------------------------------------------------By Deepak  12Nov 2014
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~57")) Then
                SkipSelectionCriteria()
            Else
                blnSkipSelection = False
            End If
            'Skip Selection Criteria -------------------------------------------------------By Deepak  12Nov 2014
        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            If Not blnSkipSelection Then
                InitializeComponent()
            End If

        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'If Selection Criteria Not Skip Then Excute------------------------------By Deepak  12Nov2014
            If Not blnSkipSelection Then
                Ajax.Utility.RegisterTypeForAjax(GetType(SelectionCriteria))
                'Define Inside PreInit Method----------------------------------------By Deepak  12Nov2014
                'CommonFxn = Session("CommonFxn")
                'FrontObject = New FrontCommon(CommonFxn)
                'POFxn = New POClass(CommonFxn)
                'cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
                'Define Inside PreInit Method----------------------------------------By Deepak  12Nov2014

                DicCapFxn = New DictionaryCaption(CommonFxn)

                ' -- Get Parameters -------------------------------------------
                strOptionID = Trim(Request("OptionID"))
                strRepID = Trim(Request("ParamInfo"))               ' Report ID
                strCommunityID = Trim(Request("CommunityID"))

                strDefValue = FrontObject.FixURL(Trim(Request("setDefValue")))          ' Default Values
                strSetText = FrontObject.FixURL(Trim(Request("SetText")))              ' Default text in HTC
                strMoreCriteria = FrontObject.FixURL(Trim(Request("MoreCriteria")))
                strSearchID = Trim(Request("SearchID"))               ' Default text in HTC
                strSearchText = Trim(Request("SearchText"))               ' Default text in HTC
                strSearchGo = Trim(Request("SearchGo"))               ' Default text in HTC
                strTrackingID = Trim(Request("TrackOption"))
                intSkipSelSetting = Val(Request("SkipSelSetting"))
                intDONOTLoadSelSetting = Val(Request("DONOTLoadSelSetting"))
                strTempHdrID = Trim(Request("TempHdrID"))               ' TnA Alert Hearder pRowID
                '------------------------------------------------

                strURepID = Trim(Request("URepID"))             'On Demand Report Generation
                If Trim(Request("hdExistingConfigRowID")) <> "" Then strURepID = Trim(Request("hdExistingConfigRowID"))

                intDisplayColNo = Val(Trim(Request("intDisplayCol")))
                strFromDate = Trim(Request("FromDate"))
                strToDate = Trim(Request("ToDate"))
                strORSel = strDefValue
                strORDel = strSetText
                strMonths = Trim(Request("Months"))
                '------------------------------------------------
                If Trim(strSearchGo) = "" Then intBehaviour = 1
                intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
                ' -------------------------------------------------------------
                CommonFxn = Session("CommonFxn")

                If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                    Session("CommonFxn") = CommonFxn
                    Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
                End If
                blnColorCode = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0
                blnPOItemVisibility = Val(CommonFxn.GetValidationValue(10)) > 0
                ' -------------------------------------------------------------
                If intSkipSelSetting = 0 And intDONOTLoadSelSetting = 0 And Trim(strDefValue) = "" Then LoadLastDetails()

                ' -- Initialize Variables -------------------------------------
                arrCriteria = strDefValue.Split("|")
                If arrCriteria.Length < 120 Then ReDim Preserve arrCriteria(119)

                ' -- Report Configurations ------------------------------------
                blnConfigReport = (Trim(strRepID) <> "071") AndAlso Trim(strRepID) <> "071A" AndAlso (Trim(strRepID) <> "ASSOCIATEPROFILE" AndAlso CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "051"))
                blnPreConfiguredReport = FrontObject.RetrieveInfo("userReports", "RepID = '" & strRepID & "'", "Count(*)") > 0
                ' -------------------------------------------------------------

                FillExistDetails()
                arrMoreCriteria = strMoreCriteria.Split("|")
                If arrMoreCriteria.Length < 10 Then ReDim Preserve arrMoreCriteria(9)
                ' -------------------------------------------------------------
                SetObjects()

                If Trim(strURepName) = "" Then strURepName = strRepName
                strRepName = strURepName
                If Trim(Request("URepName")) <> "" Then strRepName = "Selection Criteria - " & FrontObject.FixURL(Trim(Request("URepName")))

                Me.Title = strRepName
            End If
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            'If Selection Criteria Not Skip Then Excute------------------------------By Deepak 12Nov2014
            If Not blnSkipSelection Then
                BuildClientSideScript()
            End If
            'If Selection Criteria Not Skip Then Excute------------------------------By Deepak 12Nov2014

        End Sub
#End Region

#Region " Format UI "
        Private Sub SetObjects()
            Dim strValue, strValue1, strValue2, strPOTypes As String
            Dim intExporterMode, intCustomerMode, intVendorAcceptance, iVal As Int16
            Dim IsAbbrv As Boolean

            setChktCaption()
            blnSelectItemViaAJAX = False : blnSelectMaterialViaAJAX = False : strActivityGenID = "" : intDaysSlab = 0
            IsAbbrv = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~55")) > 0

            If Mid(strRepID, 1, 3) = "MIS" Then
                SetObjectsMIS()
                Exit Sub
            End If
            blnFullSelText = True

            Select Case strRepID
                Case "CALLITEM"
                    ' Collection Wise-Items Advance Search 
                    strRepName = "Advance Search -Total Items"


                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Collection|954~Product Category|204~Product Sub Category|200~Product|205"


                    '======================Sample Invoice Nav==============
                Case "301008000"
                    strRepName = "Advance Search - Sample Invoice"


                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))
                    SetDropDownList(5, "Status", "Open~0|Approved~20|Cancel~65|All~99")
                    '----------------------------------------------------------------------


                    setTextCaption("|||||Search|Sample Invoice No.")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    '----------------------------------------------------------------------
                    strSelCriteria = "Customer|230~Department|10~Buyer|231" _
                            & "~Season|203~Currency|6~Price Term|7~Payment Term|224"

                    ' Requisition Nav
                Case "301032000"
                    strRepName = "Advance Search - Requisition"

                    strValue = "All~0|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(5, "Status", "Open~0|Approved~70|Cancel~50|All~99")
                    '----------------------------------------------------------------------
                    setTextCaption("|||||Search|Requisition No.")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    ''----------------------------------------------------------------------
                    'strSelCriteria = "Customer|230~Department|10~Buyer|231" _
                    '        & "~Season|203~Currency|6~Price Term|7~Payment Term|224"

                    ' Enquiry Nav
                Case "301037000"
                    strRepName = "Advance Search - Enquiry"

                    strValue = "All~0|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(5, "Status", "Open~0|Cancel~50|All~99")

                    strValue = "All~0|Enquiry No.~11|Requisition No.~21"
                    SetDropDownList(9, "Search", strValue)

                    setTextCaption("|||||Search|")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")


                    'strSelCriteria = "Customer|230~Department|10~Buyer|231" _
                    '        & "~Season|203~Currency|6~Price Term|7~Payment Term|224"

                    ' Quotation Nav
                Case "301038000"
                    strRepName = "Advance Search - Vendor Quotation"

                    strValue = "All~0|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    'SetDropDownList(5, "Status", "Open~0|Approved~70|Cancel~50|All~99")
                    '----------------------------------------------------------------------

                    strValue = "All~0|Quotation No.~11|Enquiry No.~21|Item~31"
                    SetDropDownList(9, "Search", strValue)
                    setTextCaption("|||||Search|")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    ''----------------------------------------------------------------------
                    strSelCriteria = "Vendor|232"

                    ' Enquiry Nav
                Case "402032000"
                    strRepName = "Advance Search - Item Enquiry"

                    strValue = "All~0|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(5, "Status", "Open~0|Cancel~50|All~99")

                    strValue = "All~0|Enquiry No.~11|Requisition No.~21"
                    SetDropDownList(9, "Search", strValue)

                    setTextCaption("|||||Search|")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    ' ================ Product Offer ===============================================
                Case "301063000"  ' Product Offer Nav

                    strRepName = "Advance Search - Product Offer "
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))
                    SetDropDownList(5, "Status", "Open~0|Approved~20|Cancel~65|All~99")
                    '----------------------------------------------------------------------

                    setTextCaption("|||||Search|Product Offer No.")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    '----------------------------------------------------------------------
                    strSelCriteria = "Customer|230~Vendor|232" _
                            & "~Season|203~Currency|6~Price Term|7~Payment Term|224"

                    '----------------------------------------------------------------------

                    ' ================ Requisition Listing ===============================================
                Case "403026000"  ' Requisition Listing

                    strRepName = "Advance Search - Requisition Listing "
                    '  SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))
                    SetDropDownList(5, "Status", "Open~0|Approved~20|Cancel~65|All~99")
                    '----------------------------------------------------------------------

                    setTextCaption("|||||Search|Requisition No.")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    '----------------------------------------------------------------------
                    '  strSelCriteria = "Customer|230~Vendor|232" _
                    '          & "~Season|203~Currency|6~Price Term|7~Payment Term|224"

                    '----------------------------------------------------------------------
                Case "301055000"
                    strRepName = "Advance Search - Vendor Rating"

                    strValue = "All~0|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(5, "Status", "Open~0|Closed~50|All~99")

                    'strValue = "All~0|Enquiry No.~11|Requisition No.~21"
                    'SetDropDownList(9, "Search", strValue)
                    blnSelectItemViaAJAX = True

                    setTextCaption("|||||Search|")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    ' ================ Purchase Order ===============================================
                Case "009", "009ITM", "009LD", "009PO" ' PO Nav
                    strPOTypes = IIf(strRepID = "009PO", "900012", "900011")
                    strRepName = "Advance Search - " & POFxn.GetPOTypeDescr(strPOTypes)

                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))
                    '----------------------------------------------------------------------
                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & "~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Sent Date~82|LC Receipt Date~87" _
                        & "|TnA End Date~26|TnA Start Date~27|TnA Generation Date~29" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "Work In-Progress (Open or On Hold)~0|Open Only (POs as well as Item)~11|On Hold~20" _
                        & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~95|Balance to Ship (Open or On Hold)~97|Not Cancelled POs and Items~96" _
                        & "|All~99"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|POs Not Confirmed~44|T & A not made (Any PO)~41|T & A not made by me~42|Less Shipment Days Allowed~80" _
                        & "|PI Not Sent~81|PI Sent~82|LC not Received~86|LC Received~87|PI Sent, but LC not Received~85" _
                        & "|T & A needs Revision. i.e., Activity is planned beyond End Date~36" _
                        & "|PO needs Extension. i.e., Activity is planned beyond Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " Date~37" _
                        & "|POs having Material missing~46|POs having Less Material defined~47" _
                        & "|PO Received after Work has started for the Item~88" _
                        & "|Cannot Generate TnA~90" _
                        & "|Cannot Generate TnA as Team is missing~91" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & " is missing~92" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & " is missing~93" _
                        & "|Cannot Generate TnA as Production Route is missing~94" _
                        & "|Cannot Generate TnA as Bill of Material is missing though required~95" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56"
                    If Val(strPOTypes) = 900012 Then
                        ' strValue &= "|Goods not received~81|Goods received, but QC pending~82|Goods received and QC done~83"
                    Else
                        strValue &= "|Intial Consolidation not done~78" _
                            & "|Invoice not made~61|Invoice not made though pending to Ship~60" _
                            & "|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                            & "|Invoice Ready, but not Loaded~66" _
                            & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    End If
                    '=================================Added By Vinay Rai to add MRP Action =======
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~46")) > 0 Then
                        strValue &= "|MRP not generated~100" _
                           & "|MRP generated but pending to verify~101|MRP verified but pending to approve~102" _
                           & "|Pending to allocate material~104"
                    End If
                    SetDropDownList(6, "Action", strValue)
                    '----------------------------------------------------------------------

                    If blnColorCode Then SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    '----------------------------------------------------------------------

                    strValue = "All~0|PO~11|Item~21"
                    If Trim(strRepID) <> "009ITM" Then strValue &= "|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14"
                    SetDropDownList(9, "Search", strValue)

                    setTextCaption("|||||Search|PO No.|Item Ref.")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    SetDropDownList(10, "Item", "All~0|New~1|Repeat~2")
                    '----------------------------------------------------------------------
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())

                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791|H~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|227|H" _
                            & "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15"
                    Else
                        intExporterMode = CommonFxn.ExporterMode()
                        strSelCriteria = "Customer|230" _
                            & "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" _
                            & "~Buyer|231~Department|10~Customer Country|2071" _
                            & "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" _
                            & "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" _
                            & "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""
                    End If
                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" _
                        & "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" _
                        & "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" _
                        & "~Ship Via|225~Port of Loading|240~Port of Discharge|240" _
                        & "~Project Name|799~Activity|328|H~Team Coordinator|247|H" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H~Season + Part|905"
                    '----------------------------------------------------------------------

                Case "009POAd" ' PO Advance Nav
                    strPOTypes = "900011"
                    strRepName = "Advance Search - " & POFxn.GetPOTypeDescr(strPOTypes)

                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))
                    '----------------------------------------------------------------------
                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & "~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Sent Date~82|LC Receipt Date~87" _
                        & "|TnA End Date~26|TnA Start Date~27|TnA Generation Date~29" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "Work In-Progress (Open or On Hold)~0|Open Only (POs as well as Item)~11|On Hold~20" _
                        & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~95|Balance to Ship (Open or On Hold)~97|Not Cancelled POs and Items~96" _
                        & "|All~99"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|POs Not Confirmed~44|T & A not made (Any PO)~41|T & A not made by me~42|Less Shipment Days Allowed~80" _
                        & "|PI Not Sent~81|PI Sent~82|LC not Received~86|LC Received~87|PI Sent, but LC not Received~85" _
                        & "|T & A needs Revision. i.e., Activity is planned beyond End Date~36" _
                        & "|PO needs Extension. i.e., Activity is planned beyond Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " Date~37" _
                        & "|POs having Material missing~46|POs having Less Material defined~47" _
                        & "|PO Received after Work has started for the Item~88" _
                        & "|Cannot Generate TnA~90" _
                        & "|Cannot Generate TnA as Team is missing~91" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & " is missing~92" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & " is missing~93" _
                        & "|Cannot Generate TnA as Production Route is missing~94" _
                        & "|Cannot Generate TnA as Bill of Material is missing though required~95" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56"
                    If Val(strPOTypes) = 900012 Then
                        ' strValue &= "|Goods not received~81|Goods received, but QC pending~82|Goods received and QC done~83"
                    Else
                        strValue &= "|Intial Consolidation not done~78" _
                            & "|Invoice not made~61|Invoice not made though pending to Ship~60" _
                            & "|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                            & "|Invoice Ready, but not Loaded~66" _
                            & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    End If
                    '=================================Added By Vinay Rai to add MRP Action =======
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~46")) > 0 Then
                        strValue &= "|MRP not generated~100" _
                           & "|MRP generated but pending to verify~101|MRP verified but pending to approve~102" _
                           & "|Pending to allocate material~104"
                    End If
                    'SetDropDownList(6, "Action", strValue)
                    '----------------------------------------------------------------------

                    'If blnColorCode Then SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    '----------------------------------------------------------------------

                    strValue = "All~0|PO~11|Item~21"
                    If Trim(strRepID) <> "009ITM" Then strValue &= "|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14"
                    SetDropDownList(9, "Search", strValue)

                    setTextCaption("|||||Search|PO No.|Item Ref.")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    'SetDropDownList(10, "Item", "All~0|New~1|Repeat~2")
                    '----------------------------------------------------------------------
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    SetDropDownList(13, "Payment Mode", "All~0|" & GetPOAdvancePaymentMode())
                    SetDropDownList(14, "PO Advance Status", "All~0|Pending to Adjust~1|Adjusted~2|Returned~3")

                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791|H~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|227|H" _
                            & "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15"
                    Else
                        intExporterMode = CommonFxn.ExporterMode()
                        strSelCriteria = "Customer|230" _
                            & "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" _
                            & "~Buyer|231~Department|10~Customer Country|2071" _
                            & "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" _
                            & "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" _
                            & "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""
                    End If
                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" _
                        & "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220"
                    '& "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" _
                    '& "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" _
                    '& "~Ship Via|225~Port of Loading|240~Port of Discharge|240" _
                    '& "~Project Name|799~Activity|328|H~Team Coordinator|247|H" _
                    '& "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                    '"~Size Group|257~Responsibility|19|H~Season + Part|905"
                    '----------------------------------------------------------------------

                Case "017", "017PO", "017IL"  ' PO Listing
                    strPOTypes = IIf(strRepID = "017PO", "900012", "900011")
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & IIf(strRepID = "017", " Listing", "")
                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0"
                    If CommonFxn.GetOption("301014000") Then strValue &= "|POs Pending to Allocate~49"
                    strValue &= "|POs Not Confirmed~44|T & A not made (Any PO)~41|T & A not made by me~42|Less Shipment Days Allowed~80" _
                        & "|PI Not Sent~81|PI Sent~82|LC not Received~86|LC Received~87|PI Sent, but LC not Received~85" _
                        & "|T & A needs Revision. i.e., Activity is planned beyond End Date~36" _
                        & "|PO needs Extension. i.e., Activity is planned beyond Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " Date~37" _
                        & "|POs having Material missing~46|POs having Less Material defined~47" _
                        & "|PO Received after Work has started for the Item~88" _
                        & "|Cannot Generate TnA~90" _
                        & "|Cannot Generate TnA as Team is missing~91" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & " is missing~92" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & " is missing~93" _
                        & "|Cannot Generate TnA as Production Route is missing~94" _
                        & "|Cannot Generate TnA as Bill of Material is missing though required~95" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56"
                    If Val(strPOTypes) = 900012 Then
                        ' strValue &= "|Goods not received~81|Goods received, but QC pending~82|Goods received and QC done~83"
                    Else
                        strValue &= "|Intial Consolidation not done~78" _
                            & "|Invoice not made~61|Invoice not made though pending to Ship~60" _
                            & "|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                            & "|Invoice Ready, but not Loaded~66" _
                            & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    End If
                    ' =========================Added By Vinay Rai For MRP Action================= 
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~46")) > 0 Then
                        strValue &= "|MRP not generated~100" _
                           & "|MRP generated but pending to verify~101|MRP verified but pending to approve~102" _
                           & "|Pending to allocate material~104|MRP Closed~106"
                    End If
                    If strRepID = "017" Then
                        If CommonFxn.GetOption("301061031") Then
                            strValue &= "|Hologram Missing~105"
                        End If
                        strValue &= "|" & GetSysData("76", "65,66")
                    End If
                    SetDropDownList(2, "Action", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Sent Date~82|LC Receipt Date~87" _
                        & "|TnA End Date~26|TnA Start Date~27|TnA Generation Date~29" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    '----------------------------------------------------------------------

                    strValue = "Work In-Progress (Open or On Hold)~0|Open Only (POs as well as Item)~11|On Hold~20" _
                        & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~95|Balance to Ship (Open or On Hold)~97|Not Cancelled POs and Items~96" _
                        & "|All~99"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------
                    If Val(strPOTypes) = 900012 Then
                        strValue = "All~0|Not Received~1|Receiving Started~2|Balance to Receive~4|Part Received~3|Short Received~7|Completely Received~9"
                        SetDropDownList(6, "Receipt Status", strValue)
                    Else
                        strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                        SetDropDownList(6, "Ship Status", strValue)
                    End If
                    '----------------------------------------------------------------------

                    If blnColorCode Then SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    SetDropDownList(10, "Fiscal Year", "All~|" & GetFiscalYear())
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~2")
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    '----------------------------------------------------------------------
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14|Packing~24")
                    If CommonFxn.GetOption("301023000") Then
                        SetDropDownList(13, "PO Advance Status", "All~0|Received~4|Received (Pending to Adjust)~1|Adjusted~2|Returned~3")
                    End If
                    ' Bind Item Level in Dropdown list by Amit On 08-12-2015
                    SetDropDownList(14, "Item Level", "All~|" + GetGenDef("592", "recEnable=1"))
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '' setChktCaption("Sr.No|Size wise Break-up")
                    '----------------------------------------------------------------------

                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|2071|H" & _
                            "~Vendor Contact|233~Vendor Country|2072~Vendor Zone|15"
                    Else
                        intExporterMode = CommonFxn.ExporterMode()
                        strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""
                    End If
                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                         "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~52")) & "|203" & _
                        "~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|328|H~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H~Season + Part|905~Company|791~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61")) & "|960"
                    '----------------------------------------------------------------------

                Case "217", "217PO", "317"        ' PO Tracking, PO History
                    strPOTypes = IIf(strRepID = "217PO", "900012", "900011")
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " " & IIf(strRepID = "317", "History", "Tracking")
                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0"
                    If CommonFxn.GetOption("301014000") Then strValue &= "|POs Pending to Allocate~49"
                    strValue &= "|POs Not Confirmed~44|T & A not made (Any PO)~41|T & A not made by me~42|Less Shipment Days Allowed~80" _
                        & "|PI Not Sent~81|PI Sent~82|LC not Received~86|LC Received~87|PI Sent, but LC not Received~85" _
                        & "|T & A needs Revision. i.e., Activity is planned beyond End Date~36" _
                        & "|PO needs Extension. i.e., Activity is planned beyond Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " Date~37" _
                        & "|POs having Material missing~46|POs having Less Material defined~47" _
                        & "|PO Received after Work has started for the Item~88" _
                        & "|Cannot Generate TnA~90" _
                        & "|Cannot Generate TnA as Team is missing~91" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & " is missing~92" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & " is missing~93" _
                        & "|Cannot Generate TnA as Production Route is missing~94" _
                        & "|Cannot Generate TnA as Bill of Material is missing though required~95" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56"
                    If Val(strPOTypes) = 900012 Then
                        ' strValue &= "|Goods not received~81|Goods received, but QC pending~82|Goods received and QC done~83"
                    Else
                        strValue &= "|Intial Consolidation not done~78" _
                            & "|Invoice not made~61|Invoice not made though pending to Ship~60" _
                            & "|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                            & "|Invoice Ready, but not Loaded~66" _
                            & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    End If
                    If strRepID = "217" AndAlso CommonFxn.GetOption("301061031") Then
                        strValue &= "|Hologram Missing~105"
                    End If
                    SetDropDownList(2, "Action", strValue)

                    If strRepID.StartsWith("217") Then strActivityGenID = "045"
                    '----------------------------------------------------------------------

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Sent Date~82|LC Receipt Date~87" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7|T & A Generation Date~9" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    '----------------------------------------------------------------------

                    strValue = "Work In-Progress (Open or On Hold)~0|Open Only (POs as well as Item)~11|On Hold~20" _
                        & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~95|Balance to Ship (Open or On Hold)~97|Not Cancelled POs and Items~96" _
                        & "|All~99"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------

                    If Val(strPOTypes) = 900012 Then
                        ' strValue = "All~0|Not Received~1|Receiving Started~2|Balance to Receive~4|Part Received~3|Short Received~7|Completely Received~9"
                        ' SetDropDownList(6, "Receipt Status", strValue)
                    Else
                        strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                        SetDropDownList(6, "Ship Status", strValue)
                    End If
                    '----------------------------------------------------------------------

                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(10, "TnA Target", "Target Date~0|Plan Date~1|Plan Date or Target Date")
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~3")
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    '----------------------------------------------------------------------
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14|Packing~24")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|227|H" & _
                            "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15"
                    Else
                        intExporterMode = CommonFxn.ExporterMode()
                        strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|227" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""
                    End If
                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|328~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H~Season + Part|905~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61")) & "|960"
                    '----------------------------------------------------------------------

                Case "217QA"                ' PO QA MIS
                    strPOTypes = "900011"       ' IIf(strRepID = "217QAPO", "900012", "900011")
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " - QA MIS"

                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "Work In-progress|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50|All~99"
                    SetDropDownList(5, "Status", strValue)

                    strValue = "All~0|POs Not Confirmed~44|T & A not made~41" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56" _
                        & "|Intial Consolidation not done~78" _
                        & "|Invoice not made~61|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                        & "|Invoice Ready, but not Loaded~66" _
                        & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    SetDropDownList(6, "Action", strValue)

                    SetDropDownList(7, "PO QA Status", "All~|" + GetGenDef("360", "recEnable=1"))
                    If blnColorCode Then
                        SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|Customer~12|Vendor~13|Team~14")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220~" & _
                        "Ship Via|225~Port of Loading|240~Port of Discharge|240~Size Group|257~Project Name|799"
                    '----------------------------------------------------------------------

                Case "218"  ' Pre Production
                    strPOTypes = "900011"       ' IIf(strRepID = "218PO", "900012", "900011")
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " Tracking"

                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    SetDropDownList(5, "Status", "Open~0|On Hold~20|Closed~65|Cancelled~50|All~99")

                    strValue = "All~0|POs Not Confirmed~44|T & A not made~41" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56" _
                        & "|Intial Consolidation not done~78|Shipment Started~71"
                    SetDropDownList(6, "Action", strValue)
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then
                        SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|Customer~12|Vendor~13|Team~14")
                    setTextCaption("|||||Search")
                    SetDropDownList(10, "Sorting", "Vendor, Item, Delivery Date~0|Item, Vendor, Delivery Date~1|Delivery Date, Vendor, Item~2|Vendor, Delivery Date, Item~3|Item, Delivery Date, Vendor~4|Delivery Date, Item, Vendor~5")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------

                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240"
                    '----------------------------------------------------------------------

                Case "221"              ' PO Tracking (Extended)
                    strPOTypes = "900011"       ' IIf(strRepID = "221PO", "900012", "900011")
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " Tracking (Extended)"

                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|POs Not Confirmed~44|T & A not made~41" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56" _
                        & "|Intial Consolidation not done~78" _
                        & "|Invoice not made~61|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                        & "|Invoice Ready, but not Loaded~66" _
                        & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    SetDropDownList(2, "Action", strValue)

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")


                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~97|All~99"
                    SetDropDownList(5, "Status", strValue)

                    If Val(strPOTypes) = 900012 Then
                        ' strValue = "All~0|Not Received~1|Receiving Started~2|Balance to Receive~4|Part Received~3|Short Received~7|Completely Received~9"
                        ' SetDropDownList(6, "Receipt Status", strValue)
                    Else
                        strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                        SetDropDownList(6, "Ship Status", strValue)
                    End If

                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then
                        SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~3")
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|Customer~12|Vendor~13|Team~14|Packing~24")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Size Group|257~Project Name|799"
                    '----------------------------------------------------------------------

                Case "019"  ' PO Vs Shipment Report
                    intExporterMode = CommonFxn.ExporterMode()

                    strPOTypes = "900011"       ' IIf(strRepID = "019PO", "900012", "900011")
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " vs Shipment Listing"

                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|POs Not Confirmed~44|T & A not made~41" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56" _
                        & "|Intial Consolidation not done~78" _
                        & "|Invoice not made~61|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                        & "|Invoice Ready, but not Loaded~66" _
                        & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    SetDropDownList(2, "Action", strValue)

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|TnA End Date~26|TnA Start Date~27|TnA Generation Date~29" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------

                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~97|All~99"
                    SetDropDownList(5, "Status", strValue)

                    If Val(strPOTypes) = 900012 Then
                        ' strValue = "All~0|Not Received~1|Receiving Started~2|Balance to Receive~4|Part Received~3|Short Received~7|Completely Received~9"
                        ' SetDropDownList(6, "Receipt Status", strValue)
                    Else
                        strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                        SetDropDownList(6, "Ship Status", strValue)
                    End If

                    If blnColorCode Then
                        SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~3")
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|Customer~12|Vendor~13|Team~14|Packing~24")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No|Ship To Address")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230" & _
                                "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                                "~Buyer|231~Department|10~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                                "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                                "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                                "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                                "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                                "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                                "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                                "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Size Group|257~Project Name|799"
                    '----------------------------------------------------------------------
                Case "070"  ' Customer PO Vs Vendor PO Listing
                    intExporterMode = CommonFxn.ExporterMode()

                    strPOTypes = "900011"       ' IIf(strRepID = "019PO", "900012", "900011")
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " vs Vendor PO Listing"

                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|POs Not Confirmed~44|T & A not made~41" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56" _
                        & "|Intial Consolidation not done~78" _
                        & "|Invoice not made~61|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                        & "|Invoice Ready, but not Loaded~66" _
                        & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    SetDropDownList(2, "Action", strValue)

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|TnA End Date~26|TnA Start Date~27|TnA Generation Date~29" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------

                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~97|All~99"
                    SetDropDownList(5, "Status", strValue)

                    If Val(strPOTypes) = 900012 Then
                        ' strValue = "All~0|Not Received~1|Receiving Started~2|Balance to Receive~4|Part Received~3|Short Received~7|Completely Received~9"
                        ' SetDropDownList(6, "Receipt Status", strValue)
                    Else
                        strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                        SetDropDownList(6, "Ship Status", strValue)
                    End If

                    If blnColorCode Then
                        SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~3")
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|Customer~12|Vendor~13|Team~14|Packing~24")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230" & _
                                "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                                "~Buyer|231~Department|10~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                                "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                                "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                                "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                                "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                                "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                                "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                                "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Size Group|257~Project Name|799"
                    '----------------------------------------------------------------------

                Case "219", "219PO"          ' PO Modification Log 
                    strPOTypes = IIf(strRepID = "219PO", "900012", "900011")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " Modification Log"

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "Modification Date~1"
                    SetDropDownList(3, "Period", strValue)
                    setTextCaption("||||||Search PO")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    'strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|2071" & _
                    '    "~Vendor Contact|233~Vendor Country|2072~Vendor Zone|15" & _
                    '    "~Currency|6"
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '-------------------------------------------------------------------

                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791~Vendor|232~Buyer|231|H~Department|10|H" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                            "~User|19~Change Type|773"
                    Else
                        intExporterMode = CommonFxn.ExporterMode()
                        strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                            "~User|19~Change Type|773"
                    End If
                    '----------------------------------------------------------------------

                Case "ModLog_ST"          ' Shipment Tracking Modification Log 

                    strRepName = "Selection Criteria - Shipment Tracking Modification Log"

                    '----------------------------------------------------------------------
                    strValue = "Modification Date~1"
                    SetDropDownList(3, "Period", strValue)
                    setTextCaption("||||||Search Invoice")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    setChktCaption("Sr.No")    'Set For Sr.No
                    '-------------------------------------------------------------------

                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~Port of Loading|240~Port of Discharge|240~Payment Term|224~Ship Via|225"
                    
                    '----------------------------------------------------------------------
                Case "119", "119PO"              ' Test Report Status Listing
                    strPOTypes = IIf(strRepID = "119PO", "900012", "900011")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " - Test Report Status"

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)

                    strValue = "All~0|Activity Target date~1|Test Report Date~2|Expired Date~3"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Activity", "All~|" + GetTnaActivity("045", "", "numVal3=1"))
                    SetDropDownList(5, "Status", "All~0|Test Report Not Present / Expired~1|Not Present~2|Expired~3" & IIf(CommonFxn.GetOption("301019000"), GetGroupActivity("045", "", "", "Not Done"), ""))
                    SetDropDownList(6, "Item", "All~0|New~1|Repeat~3")
                    SetDropDownList(7, "PO Status", "All~|Work In-Progress~8|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------
                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791~Vendor|232~Buyer|231~Department|10~Vendor Contact|233|H" & _
                            "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251"
                    Else
                        intExporterMode = CommonFxn.ExporterMode()
                        strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251"
                    End If
                    '----------------------------------------------------------------------


                Case "GT"             ' Group Testing Status Listing
                    strRepName = "Selection Criteria - Group Testing Status"

                    strValue = "All~0|Activity Target date~1"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Activity", "All~|" + GetGroupActivity("045", "", ""))
                    SetDropDownList(5, "Activity Status", "All~|Done~1|Not Done~0|Due~2")
                    SetDropDownList(6, "Report Type", "Summary~0|Detail~1")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------
                    strSelCriteria = "Customer|230~Vendor|232"
                    '----------------------------------------------------------------------

                Case "343"         ' Production Status 
                    strRepName = "Selection Criteria - Production Status "
                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
                    strActivityGenID = "045"

                    '-- Set Status --------------------------------------------------------
                    'strValue = "All~0|POs Not Confirmed~44|Less Shipment Days Allowed~80" _
                    '    & "|PI Not Sent~81|PI Sent~82|LC not Received~86|LC Received~87|PI Sent, but LC not Received~85" _
                    '    & "|T & A needs Revision. i.e., Activity is planned beyond End Date~36" _
                    '    & "|PO needs Extension. i.e., Activity is planned beyond Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " Date~37" _
                    '    & "|POs having Material missing~46|POs having Less Material defined~47" _
                    '    & "|Have comments unread~31|Have comments~32"
                    'strValue &= "|Intial Consolidation not done~78" _
                    '    & "|Invoice not made~61|Invoice not made though pending to Ship~60" _
                    '    & "|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                    '    & "|Invoice Ready, but not Loaded~66" _
                    '    & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    'SetDropDownList(2, "Action", strValue)
                    '----------------------------------------------------------------------

                    '--- Date Period ------------------------------------------------------
                    strValue = "All~0|Receiving Period~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Sent Date~82|LC Receipt Date~87" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7|T & A Generation Date~9" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------

                    ''-- Order Type --------------------------------------------------------
                    'SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    ''----------------------------------------------------------------------

                    '----------------------------------------------------------------------
                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, Shipped, Hold)~98" _
                        & "|Open POs~97|All~99"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------

                    '--- Activity Status --------------------------------------------------
                    SetDropDownList(14, "Activity Status", "All~0|Not Start~4|Started, but not Complete~5|Completed~3|Pending~2|Overdue~1")
                    '----------------------------------------------------------------------

                    '----------------------------------------------------------------------
                    'strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                    'SetDropDownList(6, "Ship Status", strValue)

                    'SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    'If blnColorCode Then SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    'SetDropDownList(10, "TnA Target", "Target Date~0|Plan Date~1|Plan Date or Target Date")
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~3")
                    'If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    '----------------------------------------------------------------------

                    '----------------------------------------------------------------------
                    'SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14|Packing~24")
                    'setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    '--- Right Side Filter ------------------------------------------------
                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215|H~Base Material|900|H~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|343~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H~Season + Part|905"
                    '----------------------------------------------------------------------

                Case "344"         ' Procurement Status
                    strRepName = "Selection Criteria - Procurement Status"
                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
                    strActivityGenID = "045"

                    '-- Set Status --------------------------------------------------------
                    'strValue = "All~0|POs Not Confirmed~44|Less Shipment Days Allowed~80" _
                    '    & "|PI Not Sent~81|PI Sent~82|LC not Received~86|LC Received~87|PI Sent, but LC not Received~85" _
                    '    & "|T & A needs Revision. i.e., Activity is planned beyond End Date~36" _
                    '    & "|PO needs Extension. i.e., Activity is planned beyond Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " Date~37" _
                    '    & "|POs having Material missing~46|POs having Less Material defined~47" _
                    '    & "|Have comments unread~31|Have comments~32"
                    'strValue &= "|Intial Consolidation not done~78" _
                    '    & "|Invoice not made~61|Invoice not made though pending to Ship~60" _
                    '    & "|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                    '    & "|Invoice Ready, but not Loaded~66" _
                    '    & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    'SetDropDownList(2, "Action", strValue)
                    '----------------------------------------------------------------------

                    '--- Date Period ------------------------------------------------------
                    strValue = "All~0|Receiving Period~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Sent Date~82|LC Receipt Date~87" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7|T & A Generation Date~9" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------

                    ''-- Order Type --------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    ''----------------------------------------------------------------------

                    '----------------------------------------------------------------------
                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, Shipped, Hold)~98" _
                        & "|Open POs~97|All~99"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------

                    '--- Activity Status --------------------------------------------------
                    SetDropDownList(14, "Activity Status", "All~0|Completed~3|Pending~2|Overdue~1")
                    '----------------------------------------------------------------------

                    '----------------------------------------------------------------------
                    'strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                    'SetDropDownList(6, "Ship Status", strValue)

                    'SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    'If blnColorCode Then SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    'SetDropDownList(10, "TnA Target", "Target Date~0|Plan Date~1|Plan Date or Target Date")
                    'SetDropDownList(11, "Item", "All~0|New~1|Repeat~3")
                    'If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    '----------------------------------------------------------------------

                    '----------------------------------------------------------------------
                    'SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14|Packing~24")
                    'setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    '--- Right Side Filter ------------------------------------------------
                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215|H~Base Material|900|H~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|344~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H~Season + Part|905" & _
                        "~Item Type|689~Category|789"
                    '----------------------------------------------------------------------

                Case "012045"  ' PO Exceptions
                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()
                    strPOTypes = ""
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes("")
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    ''----------------------------------------------------------------------
                    strRepName = "Selection Criteria - Purchase Order Alerts & Exceptions"
                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")

                    strValue = "All~0|Receiving Period~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Activity Target Date~21|Activity Completion Date~22" _
                        & "|Date Modified~98|Date of Creation~99|Activity ActualDate Done on SystemDate~100"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "Any Role~9|Alert (Exceptions - Self)~0" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & " (Exceptions)~1" & _
                            "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & " (Exceptions)~2" & _
                            "|Senior Management (Exceptions)~3" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & " (Intimation)~4" & _
                            "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & " (Intimation)~5" & _
                            "|Senior Management (Intimation)~6"
                    SetDropDownList(5, "Role", strValue)
                    SetDropDownList(6, "PO Status", "Open~0|On Hold~20|Closed~65|Cancelled~50|All~99")
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then
                        SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|Customer~12" & IIf(intCustomerMode > 1 Or intExporterMode > 1, "|Company~16", "") & "|Vendor~13|Team~14")
                    setTextCaption("|||||Search")
                    SetDropDownList(10, "Activity Type", "Applicable~0|Not Applicable~1|All~99")
                    SetDropDownList(11, "Activity Status", "Pending~0|OverDue~1|Pending and OverDue~2|Done~20|All~99")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No|Do Not Include Sub Activity")    'Set For Sr.No
                    ''----------------------------------------------------------------------
                    strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6" & _
                        "~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240"

                    strSelCriteria &= "~Activity|328" & _
                        "~Responsibility|19" & IIf(CommonFxn.GetOption("401089025"), "", "|H") & "" & _
                        "~Sub Activity|336~Exclude Activity|328"
                    'strSelCriteria &= "~Project Name|799~Activity|328~Team Coordinator|247|H" & _
                    '    "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                    '    "~Size Group|257~Responsibility|19|H~Season + Part|905"

                    ''----------------------------------------------------------------------

                Case "226"  ' Sales Order Item Help
                    strRepName = "Advance Search - Sales Order Item Detail "
                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = "All~0|Receiving Period~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Any Activity due for~30|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "All~99|Open~0|On Hold~20|T & A not made~41|Any Activity not done~56"
                    SetDropDownList(5, "Status", strValue)

                    SetDropDownList(6, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    ' SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|Customer~12|Vendor~13|Team~14")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Customer|230~Company|232~Buyer|231~Department|10~Customer Country|227" & _
                        "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240"

                Case "301069000"  ' PO EDI Nav
                    strRepName = "Advance Search - EDI Purchase Order"
                    strValue = "All~0|Buyer PO Date~2" _
                        & "|Date Imported~11|Processed Date~4|Skip Date~15" _
                        & "|Date Modified~98"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(5, "EDI Status", "Pending~0|Not Mapped~2|Mapped, but Not Processed~3|Processed~4|Skiped~15|All~99")
                    SetDropDownList(6, "PO Status", "All~0|New POs~1|Existing POs~2|Item(s) cancelled~50")
                    '----------------------------------------------------------------------
                    SetDropDownList(9, "Search", "All~0|PO~11|Customer~12|Vendor~13")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Vendor Contact|233" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220"

                Case "301069200"  ' DSR EDI Nav
                    strRepName = "Advance Search - EDI DSR"
                    strValue = "All~0" _
                        & "|Date Imported~11|Processed Date~4|Skip Date~15" _
                        & "|Date Modified~98"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(5, "EDI Status", "Pending~0|Not Mapped~2|Mapped, but Not Processed~3|Processed~4|Skiped~15|All~99")
                    'SetDropDownList(6, "PO Status", "All~0|New POs~1|Existing POs~2|Item(s) cancelled~50")
                    '----------------------------------------------------------------------
                    SetDropDownList(9, "Search", "All~0|Invoice No~11|Vendor~13|Vessel~12")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232"
                    ' ================ End - Purchase Order =========================================

                    ' ================ Stock ========================================================
                    ' =================Stock Nav For Style ===========================================
                Case "032_1"          ' Stock Nav
                    strRepName = "Advance Search - Stock Transactions-FG"
                    strPOTypes = StockTransTypes("1")
                    If Trim(strPOTypes) <> "" Then SetDropDownList(1, "Types", strPOTypes)
                    '----------------------------------------------------------------------

                    strValue = "All~0"
                    If InStr(strPOTypes, "~11") > 0 Then strValue &= "|Rejected, but pending to Return~11"
                    If Val(CommonFxn.Company.Company.Item("StoreCount")) > 1 And InStr(strPOTypes, "~26") > 0 Then
                        strValue &= "|Issued to Store, but pending to Receive~26"
                    End If
                    If Val(CommonFxn.Company.Company.Item("StoreCount")) > 1 And InStr(strPOTypes, "~31") > 0 Then
                        strValue &= "|Received from Store, but different than Issued~31"
                    End If
                    If InStr(strPOTypes, "~36") > 0 Then strValue &= "|Returned to Vendor, but different than Rejected~36"
                    If InStr(strPOTypes, "~12") > 0 Then strValue &= "|Received from Production, but different than Produced~12"
                    If InStr(strPOTypes, "~46") > 0 Then strValue &= "|Dispatched to Customer, but different than Invoiced~46"
                    strValue &= "|Have comments unread~31|Have comments~32"
                    SetDropDownList(2, "Action", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|Transaction Date~1|Effective Date~2" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Fiscal Year", "All~|" & GetFiscalYear())
                    SetDropDownList(5, "Status", "Open~0|Ready~20|Approved~70|Cancelled~50|All~99")
                    '----------------------------------------------------------------------

                    SetDropDownList(9, "Search", "All~0|Challan~11|Item~21")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------

                    strSelCriteria = "Company|791~Party|794" _
                        & "~Other Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Product Category|204~Product Sub-Category|200~Product|205"
                    '----------------------------------------------------------------------
                    ' =================Stock Nav For Raw Material ===========================================
                Case "032_0"          ' Stock Nav
                    strRepName = "Advance Search - Stock Transactions-RM"
                    strPOTypes = StockTransTypes("0")
                    If Trim(strPOTypes) <> "" Then SetDropDownList(1, "Types", strPOTypes)
                    '----------------------------------------------------------------------

                    strValue = "All~0"
                    If InStr(strPOTypes, "~11") > 0 Then strValue &= "|Rejected, but pending to Return~11"
                    If Val(CommonFxn.Company.Company.Item("StoreCount")) > 1 And InStr(strPOTypes, "~26") > 0 Then
                        strValue &= "|Issued to Store, but pending to Receive~26"
                    End If
                    If Val(CommonFxn.Company.Company.Item("StoreCount")) > 1 And InStr(strPOTypes, "~31") > 0 Then
                        strValue &= "|Received from Store, but different than Issued~31"
                    End If
                    If InStr(strPOTypes, "~36") > 0 Then strValue &= "|Returned to Vendor, but different than Rejected~36"
                    If InStr(strPOTypes, "~12") > 0 Then strValue &= "|Received from Production, but different than Produced~12"
                    If InStr(strPOTypes, "~46") > 0 Then strValue &= "|Dispatched to Customer, but different than Invoiced~46"
                    strValue &= "|Have comments unread~31|Have comments~32" _
                       & "|Goods received but pending to inspect~50|Goods inspected but pending to accept~51"

                    SetDropDownList(2, "Action", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|Transaction Date~1|Effective Date~2" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Fiscal Year", "All~|" & GetFiscalYear())
                    SetDropDownList(5, "Status", "Open~0|Ready~20|Approved~70|Cancelled~50|All~99")
                    '----------------------------------------------------------------------

                    SetDropDownList(9, "Search", "All~0|Challan~11|Material~21")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    'Old Change By DK(22July15) For Toram Cutomization  ---  strSelCriteria = "Company|791~Supplier|994" _
                    strSelCriteria = "Company|791~Party|1043" _
                        & "~Other Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                         & ""
                    '----------------------------------------------------------------------

                Case "STK076"          ' Stock Statement
                    strRepName = "Stock Statement"
                    strPOTypes = StockTransTypes("1")
                    If Trim(strPOTypes) <> "" Then SetDropDownList(1, "Types", strPOTypes)
                    '----------------------------------------------------------------------

                    strValue = "All~0"
                    If InStr(strPOTypes, "~11") > 0 Then strValue &= "|Rejected, but pending to Return~11"
                    If Val(CommonFxn.Company.Company.Item("StoreCount")) > 1 And InStr(strPOTypes, "~26") > 0 Then
                        strValue &= "|Issued to Store, but pending to Receive~26"
                    End If
                    If Val(CommonFxn.Company.Company.Item("StoreCount")) > 1 And InStr(strPOTypes, "~31") > 0 Then
                        strValue &= "|Received from Store, but different than Issued~31"
                    End If
                    If InStr(strPOTypes, "~36") > 0 Then strValue &= "|Returned to Vendor, but different than Rejected~36"
                    If InStr(strPOTypes, "~12") > 0 Then strValue &= "|Received from Production, but different than Produced~12"
                    If InStr(strPOTypes, "~46") > 0 Then strValue &= "|Dispatched to Customer, but different than Invoiced~46"
                    strValue &= "|Have comments unread~31|Have comments~32"
                    SetDropDownList(2, "Action", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|Transaction Date~1|Effective Date~2" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Fiscal Year", "All~|" & GetFiscalYear())
                    SetDropDownList(5, "Status", "Open~0|Ready~20|Approved~70|Cancelled~50|All~99")
                    '----------------------------------------------------------------------

                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    blnSelectItemViaAJAX = True
                    strSelCriteria = "Company|791" _
                        & "~Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Party|794" _
                        & "~Other Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Product Category|204~Product Sub-Category|200~Product|205"
                    '----------------------------------------------------------------------

                Case "STK077"          ' Stock Statement - RM
                    strRepName = "Stock Statement - RM"
                    strPOTypes = StockTransTypes("0") ' Load Trans Type applicable for Material
                    If Trim(strPOTypes) <> "" Then SetDropDownList(1, "Types", strPOTypes)
                    '----------------------------------------------------------------------

                    strValue = "All~0"
                    If InStr(strPOTypes, "~11") > 0 Then strValue &= "|Rejected, but pending to Return~11"
                    If Val(CommonFxn.Company.Company.Item("StoreCount")) > 1 And InStr(strPOTypes, "~26") > 0 Then
                        strValue &= "|Issued to Store, but pending to Receive~26"
                    End If
                    If Val(CommonFxn.Company.Company.Item("StoreCount")) > 1 And InStr(strPOTypes, "~31") > 0 Then
                        strValue &= "|Received from Store, but different than Issued~31"
                    End If
                    If InStr(strPOTypes, "~36") > 0 Then strValue &= "|Returned to Vendor, but different than Rejected~36"
                    If InStr(strPOTypes, "~13") > 0 Then strValue &= "|Received from Production, but different than Produced~13"
                    'If InStr(strPOTypes, "~46") > 0 Then strValue &= "|Dispatched to Customer, but different than Invoiced~46"
                    strValue &= "|Have comments unread~31|Have comments~32|Goods received but pending to inspect~50|Goods inspected but pending to accept~51"
                    SetDropDownList(2, "Action", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|Transaction Date~1|Effective Date~2" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Fiscal Year", "All~|" & GetFiscalYear())
                    SetDropDownList(5, "Status", "Open~0|Ready~20|Approved~70|Cancelled~50|All~99")
                    '----------------------------------------------------------------------

                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    blnSelectMaterialViaAJAX = True
                    'Toram Cutomization Old Code & "~Party|794" _  By Deepak(22July15)
                    strSelCriteria = "Company|791" _
                        & "~Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Party|1043" _
                        & "~Other Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Material Type|1001~Category|789"
                    '& "~Product Category|204~Product Sub-Category|200~Product|205"
                    '----------------------------------------------------------------------

                Case "STK078"          ' Stock Ledger
                    strRepName = "Stock Ledger"
                    '----------------------------------------------------------------------

                    SetDropDownList(2, "Report", "Summary (Consolidated stock positions)~0|Detail (Stock with transactional details)~1")
                    strValue = "All~0|Stock below MIN Levels~11|-ve Stock as on date~21|-ve Stock during the period~24"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------

                    SetDatePicker("Expired by|For the Period|to|", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|", "0110")
                    arrCriteria(2) = CommonFxn.GetFiscalYearPeriod("", 0)
                    arrCriteria(3) = CommonFxn.GetFiscalYearPeriod("", 1)
                    '----------------------------------------------------------------------

                    setChktCaption("Company|Store|Color|Size|Expiry Date|<span class=errorMessage>Show Value</span>|Show Stock Level<sup>MIN</sup>")
                    '----------------------------------------------------------------------

                    blnSelectItemViaAJAX = True
                    strSelCriteria = "Company|791" _
                        & "~Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Product Category|204~Product Sub-Category|200~Product|205"
                    '----------------------------------------------------------------------

                Case "STK079"          ' Stock Ledger - RM
                    strRepName = "Stock Ledger - RM"
                    '----------------------------------------------------------------------

                    SetDropDownList(2, "Report", "Summary (Consolidated stock positions)~0|Detail (Stock with transactional details)~1")
                    ' strValue = "All~0|Goods received but pending to inspect~50|Goods inspected but pending to accept~51"
                    'SetDropDownList(1, "Action", strValue)
                    strValue = "All~0|Stock below MIN Levels~11|-ve Stock as on date~21|-ve Stock during the period~24|Goods received but pending to inspect~50|Goods inspected but pending to accept~51"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------

                    SetDatePicker("Expired by|For the Period|to|", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|", "0110")
                    arrCriteria(2) = CommonFxn.GetFiscalYearPeriod("", 0)
                    arrCriteria(3) = CommonFxn.GetFiscalYearPeriod("", 1)
                    '----------------------------------------------------------------------

                    setChktCaption("Company|Store|Color|Size|Expiry Date|<span class=errorMessage>Show Value</span>|Show Stock Level<sup>MIN</sup>")
                    '----------------------------------------------------------------------

                    blnSelectMaterialViaAJAX = True
                    strSelCriteria = "Company|791" _
                        & "~Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Material Type|1001~Category|789~Party|1043"
                    '& "~Product Category|204~Product Sub-Category|200~Product|205"
                    '----------------------------------------------------------------------

                Case "STK080"          ' Location wise Stock
                    strRepName = "Stock in-hand (Location wise)"
                    SetDatePicker("|As on Date||", "|dd/MM/yyyy||", "0100")
                    setChktCaption("Company||Color|Size|Expiry Date")
                    '----------------------------------------------------------------------

                    blnSelectItemViaAJAX = True
                    strSelCriteria = "Company|791" _
                        & "~Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Product Category|204~Product Sub-Category|200~Product|205"
                    '----------------------------------------------------------------------

                Case "STK083"          ' Location wise Stock - RM
                    strRepName = "Stock in-hand (Location wise) - RM"
                    SetDatePicker("|As on Date||", "|dd/MM/yyyy||", "0100")
                    setChktCaption("Company||Color|Size|Expiry Date")
                    '----------------------------------------------------------------------

                    blnSelectMaterialViaAJAX = True
                    strSelCriteria = "Company|791" _
                        & "~Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Material Type|1001~Category|789"
                    '& "~Product Category|204~Product Sub-Category|200~Product|205"
                    '----------------------------------------------------------------------

                Case "STK081"          ' Stock - Age Analysis
                    strRepName = "Stock - Age Analysis"
                    SetDatePicker("|As on Date||", "|dd/MM/yyyy||", "0100")
                    setChktCaption("Company|Store|Color|Size|Expiry Date|<span class=errorMessage>Show Value</span>")
                    '----------------------------------------------------------------------

                    blnSelectItemViaAJAX = True : intDaysSlab = 2
                    strSelCriteria = "Company|791" _
                        & "~Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Product Category|204~Product Sub-Category|200~Product|205"
                    '----------------------------------------------------------------------

                Case "STK084"          ' Stock - Age Analysis - RM
                    strRepName = "Stock - Age Analysis - RM"
                    SetDatePicker("|As on Date||", "|dd/MM/yyyy||", "0100")
                    setChktCaption("Company|Store|Color|Size|Expiry Date|<span class=errorMessage>Show Value</span>")
                    '----------------------------------------------------------------------

                    blnSelectMaterialViaAJAX = True
                    intDaysSlab = 2
                    strSelCriteria = "Company|791" _
                        & "~Store|793" & IIf(Val(CommonFxn.Company.Company.Item("StoreCount")) > 1, "", "|H") & "" _
                        & "~Material Type|1001~Category|789"
                    '& "~Product Category|204~Product Sub-Category|200~Product|205"
                    '----------------------------------------------------------------------

                Case "STK090"           ' Material Movement Tracking
                    strRepName = "Material Movement Tracking"

                    strValue = "All~0|Transaction Date~1|Order Date~2"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------

                    setTextCaption("||||||SPO")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------

                    blnSelectMaterialViaAJAX = True

                    strSelCriteria = "Company|791" _
                        & "~Supplier|994" _
                        & "~Material Type|1001~Category|789"
                    '----------------------------------------------------------------------

                    ' ================ End - Stock ==================================================

                    ' ================ Sampling =====================================================
                Case "011"  ' Style Library Nav Advance Search 
                    Dim blnHologram As Boolean = CommonFxn.GetOption("301061031")
                    strRepName = "Advance Search - Style Library"
                    strValue = "All~0|Date of Creation~1|Date of Modification~2|Date Discontinued~3|Date of Recontinued~4" _
                        & "|Date Sample Request Recieved~12|Date PO Recieved~22|Date of Shipment~42" & IIf(blnHologram, "|Hologram Expiry Date~52", "")
                    SetDropDownList(3, "Period", strValue)

                    strValue = "All~0|Approved~1|Not Approved~2|Discontinued~3|Recontinued~4" _
                        & "|Sample Request Recieved~11|Sample in Development~12|Sample Rejected~15|PO Recieved~21|In Production~22|Shipped~41"
                    SetDropDownList(4, "Status", strValue)

                    strValue = "All~0|Loaded~1|Not Loaded~2"
                    SetDropDownList(5, "Image", strValue)

                    SetDropDownList(6, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    SetDropDownList(7, "Usage", "All~0|Not Used~1|Used in Sampling~2|Used in Purchase Order~3|Final Inspection Done~4|Shipped~5")
                    If blnColorCode Then
                        SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(9, "Visibility", "All~9|Public~2|Private~1|Hidden~0")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setTextCaption("||||||Search.")
                    setChktCaption("Sr.No|Artwork Available|Sample Available|Last Created Style on Top" & IIf(blnHologram, "|Hologram Missing", ""))    'Set For Sr.No, Artworkavlble, Sampleavlble
                    strSelCriteria = "Customer|230~Department|10~Vendor|232~Product Category|204~Product Sub Category|200~Product|205" _
                        & "~Collection|954~Size Group|257~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61")) & "|960" _
                        & "~Composition|237" & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) > 0, "|H", "") & "" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~52")) & "|203" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973~Brand|975" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974"


                Case "Ven011"  ' Vendor Style Library - 2
                    strRepName = "Advance Search - Item Master"
                    strValue = "All~0|Date of Creation~1|Date of Modification~2|Date Discontinued~3|Date of Recontinued~4"
                    SetDropDownList(3, "Period", strValue)

                    strValue = "All~0|Approved~1|Not Approved~2|Discontinued~3|Recontinued~4"
                    SetDropDownList(4, "Status", strValue)

                    strValue = "All~0|Loaded~1|Not Loaded~2"
                    SetDropDownList(5, "Image", strValue)

                    SetDropDownList(6, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    SetDropDownList(7, "Usage", "All~0|Not Used~1|Used in Catalouge~2")

                    '-- RowData1,RowData2,RowData3---------
                    strValue = "Product Category~1|Product Sub Category~2|Product ~3|Vendor~4|Buyer~5"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Source|947~Product Category|204~Product Sub Category|200~Product|205"

                    'Case "Ven011"  ' Sample Count - 
                    '    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Count"
                    '    strValue = "All~0|Request Date~1|Original Request Date~2|Required By Date~3|Vendor's Target Date~4|T & A End Date~5" _
                    '        & "|Approved~81|Archieved~82" _
                    '        & "|Any Activity due for~30|Any Activity done~50|Date of Cancellation~60|Date of Recontinued~61" _
                    '        & "|Date Modified~98|Date of Creation~99"
                    '    SetDropDownList(3, "Period", strValue)
                    '    SetDropDownList(4, "Status", "Open~0|Archieve~2|Approve~3|Cancel~4|All~9")
                    '    SetDropDownList(6, "Sample Type", "All~|" + GetGenDef("338", "recEnable=1"))
                    '    setTextCaption("||||||Search|Item Ref.")
                    '    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    '    '-- RowData1,RowData2,RowData3---------
                    '    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    '    If intExporterMode = 2 Then
                    '        strValue &= "|Company~11"
                    '    Else
                    '        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    '    End If
                    '    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                    '       & "|MR~23|LR~25" _
                    '       & "|Season~31|Price Term~32" _
                    '       & "|Product Category~36|Product Sub-Category~37|Product~38"
                    '    SetDropDownList(12, "Row Data 1", strValue)
                    '    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    '    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '    '--------------------------------------
                    '    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|227" & _
                    '                    "~Vendor Contact|233" & _
                    '                    "~Vendor Country|226~Vendor Zone|15" & _
                    '                    "~Product Category|204~Product Sub Category|200~Product|205" & _
                    '                    "~Team|247~M R|248~Q R|249~L R|250~Q P A|251~Season|203~Currency|6~Price Term|7"
                    '    setChktCaption("Sr.No")    'Set For Sr.No

                    'Case "Ven011"  ' PO Count - 
                    '    strRepName = "Advance Search - Item Master"
                    '    strValue = "All~0|Date of Creation~1|Date of Modification~2|Date Discontinued~3|Date of Recontinued~4"
                    '    SetDropDownList(3, "Period", strValue)

                    '    strValue = "All~0|Approved~1|Not Approved~2|Discontinued~3|Recontinued~4"
                    '    SetDropDownList(4, "Status", strValue)

                    '    strValue = "All~0|Loaded~1|Not Loaded~2"
                    '    SetDropDownList(5, "Image", strValue)

                    '    SetDropDownList(6, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    '    SetDropDownList(7, "Usage", "All~0|Not Used~1|Used in Catalouge~2")

                    '    '-- RowData1,RowData2,RowData3---------
                    '    strValue = "Product Category~1|Product Sub Category~2|Product ~3|Vendor~4|Buyer~5"
                    '    SetDropDownList(12, "Row Data 1", strValue)
                    '    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    '    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    '    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '    setChktCaption("Sr.No")    'Set For Sr.No
                    '    strSelCriteria = "Source|947~Product Category|204~Product Sub Category|200~Product|205"

                    ''Commented By NT on 29 Jan'2011

                Case "Q10"  ' Quality Defect Nav
                    strRepName = "Advance Search - Quality Checklist & Defects "
                    SetDropDownList(0, "Status", "All~0|Enable~2|Disable~1")
                    SetDropDownList(4, "Activity", "Any~|" + GetInspectionActivity())
                    SetDropDownList(5, "Type", "Any~|Critical~1|Major~2|Minor~3")
                    strSelCriteria = "Product Category|204~Product Sub Category|200~Product|205~Checklist Group|875"

                Case "010"  ' Sampling Nav
                    strRepName = "Advance Search - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")

                    strValue = "All~0|Request Date~1|Original Request Date~2|Required By Date~3|Vendor's Target Date~4|T & A End Date~5" _
                        & "|Order Projection~41|Shipment Projection~42" _
                        & "|Approved~81|Archieved~82" _
                        & "|Any Activity due for~30|Any Activity done~50|Date of Cancellation~60|Date of Recontinued~61" _
                        & "|Date Modified~98|Date of Creation~99|EDI Import Date~12"
                    SetDropDownList(3, "Period", strValue)

                    strValue = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")
                    strValue = "Open~0|Archieve~2|Approve~3|Cancel~4" _
                        & "|Price Okay, but No " & strValue & "~12|" & strValue & " Received~14" _
                        & "|Have Active " & strValue & "~16" _
                        & "|Season Changed~18|All~9"
                    SetDropDownList(4, "Status", strValue)

                    SetDropDownList(5, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    SetDropDownList(8, "Sample Type", "All~|" + GetGenDef("338", "recEnable=1"))

                    strValue = "||||||Search|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~21")) _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17"))
                    setTextCaption(strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|" & IIf(IsAbbrv, "219", "230") & "~Vendor|" & IIf(IsAbbrv, "218", "232") & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~PO Season|203"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "016"  ' Sampling Listing
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Listing"

                    strValue = "All~0|Request Date~1|Original Request Date~2|Required By Date~3|Vendor's Target Date~4|T & A End Date~5" _
                        & "|Order Projection~41|Shipment Projection~42" _
                        & "|Approved~81|Archieved~82" _
                        & "|Any Activity due for~30|Any Activity done~50|Date of Cancellation~60|Date of Recontinued~61" _
                        & "|Date Modified~98|Date of Creation~99|EDI Import Date~12"
                    SetDropDownList(3, "Period", strValue)

                    strValue2 = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")
                    strValue = "Open~0|Archieve~2|Approve~3|Cancel~4|Total " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & "~7"
                    If CommonFxn.GetOption("301004000") Then strValue &= "|" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Pending to Allocate~49"
                    strValue &= "|Price Okay, but No " & strValue2 & "~12|" & strValue2 & " Received~14" _
                        & "|Have Active " & strValue2 & "~16" _
                        & "|Season Changed~18|All~9"
                    SetDropDownList(4, "Status", strValue)

                    SetDropDownList(5, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    SetDropDownList(6, "Sample Milestones", "None~|" + GetTnaActivity("047"))
                    SetDropDownList(8, "Sample Type", "All~|" + GetGenDef("338", "recEnable=1"))

                    strActivityGenID = "047"

                    '' setTextCaption("||||||Search|Item Ref.")
                    strValue = "||||||Search|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~21")) _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17"))
                    setTextCaption(strValue)

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|" & IIf(IsAbbrv, "219", "230") & "~Vendor|" & IIf(IsAbbrv, "218", "232") & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~PO Season|203~Season + Part|905~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                        "~Base Material Category|215~Base Material|900" & _
                        "~Activity|335~Responsibility|36"
                    setChktCaption("Sr.No|History")    'Set For Sr.No

                Case "012047"  ' SR Exceptions
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Alerts & Exceptions"

                    strValue = "All~0|Sample Request Date~1|Original Request Date~2" _
                        & "|T & A Delivery Target Date~7" _
                        & "|Required by Date~11|Vendor Target Date~12" _
                        & "|Activity Target Date~21|Activity Completion Date~22" _
                        & "|Status Changed~91|Date Modified~98|Date of Creation~99|Activity ActualDate Done on SystemDate~100" ' Activity ActualDate Done on SystemDate~100 Added by Vivek For ACBrother 30-March-2016
                    SetDropDownList(3, "Period", strValue)

                    strValue = "Any Role~9|Alert (Exceptions - Self)~0" & _
                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & " (Exceptions)~1" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & " (Exceptions)~2|Senior Management (Exceptions)~3" & _
                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & " (Intimation)~4" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & " (Intimation)~5|Senior Management (Intimation)~6"
                    SetDropDownList(5, "Role", strValue)

                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10" & _
                        "~Vendor Contact|233~Product Category|204~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6" & _
                        "~Price Term|7" & _
                        "~Activity|335" & _
                        "~Responsibility|19" & IIf(CommonFxn.GetOption("401090025"), "", "|H") & "" & _
                        "~Sub Activity|336"

                Case "PM001"        'Product Development Tracker
                    strRepName = "Selection Criteria - Product Development Tracker"
                    SetDropDownList(3, "Period", "Period")
                    SetDropDownList(4, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    '------------------------------------------------------------------------

                    setTextCaption("|||||||||Search")

                    'SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.GetPreceedingWeekSaturday(4, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.GetCurrentWeekFriday(intDtFormat)
                    End If

                    strSelCriteria = "Customer|230~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" _
                        & "~Project Lead|248~M R|248~Vendor|232"

                Case "301069100"  ' SR EDI Nav
                    strRepName = "Advance Search - EDI Sample Request"
                    strValue = "All~0|Sample Request Date~2" _
                        & "|Date Imported~11|Processed Date~4|Skip Date~15" _
                        & "|Date Modified~98"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(5, "EDI Status", "Pending~0|Not Mapped~2|Mapped, but Not Processed~3|Processed~4|Skiped~15|All~99")
                    SetDropDownList(6, "SR Status", "All~0|New SRs~1|Existing SRs~2")       ' |SR(s) cancelled~50
                    '----------------------------------------------------------------------
                    SetDropDownList(9, "Search", "All~0|SR~11|Customer~12|Vendor~13")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232" & _
                        "~Season|203~Currency|6|H~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251|H"

                    ' ================ End - Sampling ===============================================

                    ' ================ Quality Inspections ==========================================
                Case "018", "018SO", "018PO"  ' Q R PO Item Detais (From QR Nav)
                    If strRepID = "018" Then
                        strPOTypes = ""
                        strRepName = "Advance Search - PO Item Detail "

                        strValue = GetPOTypes("")
                        If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    Else
                        strPOTypes = IIf(strRepID = "018PO", "900012", "900011")
                        strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes)
                    End If
                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0
                    '----------------------------------------------------------------------

                    strValue = "All~0|Target Date~8|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving " & IIf(Val(strPOTypes) = 0, "/ Issue", "") & " Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Activity", "All~|" + GetTnaActivity("045", "", "LocID='SYS'"))
                    '----------------------------------------------------------------------

                    'strValue = "All~99|Open~0" _
                    '    & "|Intial Consolidation not done~78|Shipment Started~71" _
                    '    & "|Closed~50|Cancelled~65"
                    strValue = "All~99" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~50" _
                        & "|Inline Inspection done~31|Mid-line Inspection done~32|Final Inspection done~33|Any Activity not done~30" _
                        & "|Intial Consolidation not done~78|Shipment Started~71"
                    SetDropDownList(5, "Status", strValue)

                    SetDropDownList(6, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    If blnColorCode Then
                        SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))

                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|Team~14")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    If Val(strPOTypes) > 0 Then
                        strSelCriteria = "Customer|230|H~Vendor|232|H~Buyer|231|H~Department|10|H~Customer Country|227|H" & _
                            "~Vendor Contact|233|H~Vendor Country|226|H" & _
                            "~Product Category|204~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                             "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                            "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    Else
                        intExporterMode = CommonFxn.ExporterMode()
                        intCustomerMode = CommonFxn.CustomerMode()
                        strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|227" & _
                            "~Vendor Contact|233~Vendor Country|226" & _
                            "~Product Category|204~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                            "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    End If
                    '----------------------------------------------------------------------

                Case "020"  ' Q R
                    DicCapFxn.LoadDictionaryCaption("51")

                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    ' 0~Not Required|2~Intimation Only|6~Acceptance Required, Intimate with link only|7~Acceptance Required, Intimate with report only|9~Acceptance Required, Intimate with link and report
                    intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, FrontCommon.InspectionActivityGroup.Final)
                    If intVendorAcceptance < 1 Then intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, FrontCommon.InspectionActivityGroup.MidLine)
                    If intVendorAcceptance < 1 Then intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, FrontCommon.InspectionActivityGroup.Initial)
                    If intVendorAcceptance < 1 Then intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, FrontCommon.InspectionActivityGroup.Prelim)

                    strRepName = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~341")

                    strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~02") & "~0|" _
                        & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~256") & "~1|" _
                        & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~342") & "~3"

                    If intVendorAcceptance > 0 Then strValue &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~343") & "~108" _
                        & IIf(intVendorAcceptance < 6, "", "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~344") & "~109")

                    strValue1 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "21~16")) & " " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "00~32"))
                    strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "21~16")) & " " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "00~32"))

                    strValue &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~345") & "~6" _
                        & "|" & strValue1 & IIf(strValue1 <> strValue2, strValue2, "") & "~2"

                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "21~21")) & "~11" _
                            & "|" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "21~22")) & "~12"
                    End If

                    strValue &= "|" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "21~23")) & "~18" _
                        & "|" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "21~24")) & "~13"

                    strValue1 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~378")) & " " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "21~21"))
                    strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~378")) & " " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "21~21"))

                    strValue &= "|" & strValue1 & IIf(strValue1 <> strValue2, strValue2, "") & "~14"

                    strValue1 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~553")) & " " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "21~21"))
                    strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~553")) & " " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "21~21"))

                    strValue &= "|" & strValue1 & IIf(strValue1 <> strValue2, strValue2, "") & "~15" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~346") & "~16" _
                        & "|" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "21~25")) & "~17" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~347") & "~31" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~348") & "~32" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~349") & "~33" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~350") & "~30" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~351") & "~51" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~352") & "~52" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~353") & "~53" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~354") & "~50" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~03") & "~98" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~04") & "~99"

                    SetDropDownList(3, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~05"), strValue)
                    '----------------------------------------------------------------------

                    SetDropDownList(4, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~37"), _
                                    DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~02") & "~|" + GetTnaActivity("045", "", "LocID='SYS'"))

                    strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~06") & "~991" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~27") & "~994" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~355") & "~996" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~356") & "~995" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~571") & "~997" _
                        & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~332") & "~998" _
                        & "|" & GetPOstatus("36") & ""

                    If intVendorAcceptance > 0 Then

                        strValue1 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~379"))
                        strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~379"))
                        If intVendorAcceptance > 5 Then
                            strValue1 = strValue1 & ", " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~380"))
                            strValue2 = strValue2 & ", " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~380"))
                        End If
                        strValue &= "|" & strValue1 & IIf(strValue1 <> strValue2, strValue2, "") & "~906"

                        If intVendorAcceptance > 5 Then
                            iVal = Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration"))
                            If iVal > 0 Then

                                strValue1 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~381")) & " " & iVal & " " _
                                    & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~382"))
                                strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~381")) & " " & iVal & " " _
                                    & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~382"))

                                strValue &= "|" & strValue1 & IIf(strValue1 <> strValue2, strValue2, "") & "~907"

                                strValue1 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~383")) & " " & iVal & " " _
                                    & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~382"))
                                strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~383")) & " " & iVal & " " _
                                    & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~382"))

                                strValue &= "|" & strValue1 & IIf(strValue1 <> strValue2, strValue2, "") & "~909"
                            End If
                            strValue &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~357") & "~916" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~358") & "~917" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~359") & "~919"
                        End If
                    End If
                    strValue &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~02") & "~999"
                    SetDropDownList(5, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~38"), strValue)

                    SetDropDownList(6, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~360"), _
                                    DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~02") & "~|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~361") & "~8" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~25") & "~20" _
                                & IIf(IsPOApprovalEnabled, "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~571") & "~70" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~22") & "~10", "") & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~27") & "~65" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~26") & "~50")

                    SetDropDownList(7, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~11"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~02") & "~0" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~07") & "~1" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~07") & "~2")

                    SetDropDownList(8, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~362"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~02") & "~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then
                        SetDropDownList(9, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~363"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~02") & "~0" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~364") & "~1" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~365") & "~2" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~366") & "~3")
                    End If
                    SetDropDownList(10, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~35"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~09") & "~|" + GetGenDef("360", ""))
                    SetDropDownList(11, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~367"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~02") & "~0" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~368") & "~1" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~369") & "~2")
                    SetDropDownList(12, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~370"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~09") & "~0" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~371") & "~1" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~372") & "~2")
                    SetDropDownList(14, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~132"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~373") & "~9" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~374") & "~1" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~375") & "~2" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~376") & "~3" _
                                & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~02") & "~0")

                    setTextCaption("|||||||" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~41"))
                    SetDatePicker("|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~14") & "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~15"), "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    strSelCriteria = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~30") & IIf(intCustomerMode = 3, "|792", "|230") & "" & _
                        "~" & IIf(intExporterMode = 2, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~31") & "|791", IIf(intExporterMode = 3, "Exporter|790", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~35") & "|232")) & "" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~55") & "|231" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~56") & "|10" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~57") & "|227" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~58") & "|233|H " & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~59") & "|255" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~60") & "|15" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~61") & "|204" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~62") & "|200" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~63") & "|205" & _
                        "~" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "06~01")) & "|247" & _
                        "~" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~01")) & "|248" & _
                        "~" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~03")) & "|249" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~64") & "|349" & _
                        "~" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~02")) & "|250" & _
                        "~" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~04")) & "|251" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~65") & "|203" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~66") & "|905" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~362") & "|778" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~67") & "|799" & _
                        "~" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "11~25")) & "|973" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~68") & "|975" & _
                        "~" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "11~25")) & "|974" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~69") & "|215" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~70") & "|900" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~71") & "|229" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~72") & "|237" & _
                        "~" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "11~51")) & "|238" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~37") & "|330"

                    strValue = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~34")) & "<sup>" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~134")) & "</sup>"
                    strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~34")) & "<sup>" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~134")) & "</sup>"

                    strSelCriteria &= "~" & strValue & IIf(strValue <> strValue2, " " & strValue2, "") & "|272"

                    strValue = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~34")) & "<sup>" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~135")) & "</sup>"
                    strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~34")) & "<sup>" & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~135")) & "</sup>"

                    strSelCriteria &= "~" & strValue & IIf(strValue <> strValue2, " " & strValue2, "") & "|272" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~33") & "|271" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~05") & "|505" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~36") & "|510" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~37") & "|515" & _
                        "~" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~377") & "|875"
                    '----------------------------------------------------------------------

                Case "120"  ' Q R
                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()
                    strRepName = "Selection Criteria - Inspection Report Listing"

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    ' 0~Not Required|2~Intimation Only|6~Acceptance Required, Intimate with link only|7~Acceptance Required, Intimate with report only|9~Acceptance Required, Intimate with link and report
                    intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, FrontCommon.InspectionActivityGroup.Final)
                    If intVendorAcceptance < 1 Then intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, FrontCommon.InspectionActivityGroup.MidLine)
                    If intVendorAcceptance < 1 Then intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, FrontCommon.InspectionActivityGroup.Initial)
                    If intVendorAcceptance < 1 Then intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, FrontCommon.InspectionActivityGroup.Prelim)

                    strValue = "All~0|Inspection Date~1|Date Of Inspection Report Approval~3"
                    If intVendorAcceptance > 0 Then strValue &= "|Intimation Sent Date~108" & IIf(intVendorAcceptance < 6, "", "|Vendor Acceptance Date~109")
                    strValue &= "|PO Receiving Period~6" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"

                    If intVendorAcceptance > 0 Then strValue &= "|Intinmation Sent Date~108" & IIf(intVendorAcceptance < 6, "", "|Vendor Acceptance Date~109")
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------

                    SetDropDownList(4, "Activity", "All~|" + GetTnaActivity("045", "", "LocID='SYS'"))

                    strValue = "Open~991|Close~994|Accepted (w/wo Deviation)~996|Rejected (Resubmit, Hold)~995|Approved~997|Pending for Approval~998|" & GetPOstatus("36") & ""
                    If intVendorAcceptance > 0 Then
                        strValue &= "|Intimation Sent" & IIf(intVendorAcceptance > 5, ", Report yet Not Accepted", "") & "~906"
                        If intVendorAcceptance > 5 Then
                            iVal = Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration"))
                            If iVal > 0 Then
                                strValue &= "|Vendor Acceptance Overdue even after " & iVal & " hrs~907"
                                strValue &= "|Vendor Acceptance Pending, Intimation Sent in less than " & iVal & " hrs~909"
                            End If
                            strValue &= "|Inspection Report Accepted~916|Inspection Report Auto Accepted on behalf of Vendor~917|Inspection Report Accepted by Vendor~919"
                        End If
                    End If
                    strValue &= "|All~999"
                    SetDropDownList(5, "Status", strValue)

                    SetDropDownList(6, "PO Status", "All~|Work In-Progress~8|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50")
                    SetDropDownList(7, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then
                        SetDropDownList(9, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(10, "PO QA Status", "Any~|" + GetGenDef("360", ""))
                    SetDropDownList(11, "Role", "All~0|PO's Having me as a QR~1|Reports having me as Inspector~2")
                    '  SetDropDownList(12, "PO Items", "Any~0|Have Items~1|Have no Items~2")
                    SetDropDownList(14, "Defects", "Have Defects~9|Have Critical Defects~1|Have Major Defects~2|Have Minor Defects~3|All~0")

                    setTextCaption("|||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------
                    strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233|H~Vendor Location|255~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~QA Inspector|349" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Season + Part|905~PO Level|778~Project Name|799" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Activity|330~QL<sup>Major</sup>|272~QL<sup>Minor</sup>|272~Inspection Level|271" & _
                        "~Type of Inspection|505~Inspection Plan|510~Sampling Plan|515" & _
                        "~Defect Group|875"
                    '----------------------------------------------------------------------

                Case "120A"  ' J&J
                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()
                    strRepName = "Selection Criteria - Inspection Report Listing"

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    strValue = "All~0|Inspection Date~1|Approved Date~3|PO Receiving Period~6" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------

                    SetDropDownList(4, "Activity", "All~|" + GetTnaActivity("045", "", "LocID='SYS'"))
                    SetDropDownList(5, "Status", "Open~991|Close~994|Accepted (w/wo Deviation)~996|Approved~997|Pending for Approval~998|" + GetPOstatus("36") & "|All~999")
                    SetDropDownList(6, "PO Status", "All~|Work In-Progress~8|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50")
                    SetDropDownList(7, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then
                        SetDropDownList(9, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(10, "PO QA Status", "Any~|" + GetGenDef("360", ""))
                    '  SetDropDownList(11, "PO Items", "Any~0|Have Items~1|Have no Items~2")
                    SetDropDownList(11, "Role", "All~0|PO's Having me as a QR~1|Reports having me as a <br / >Inspector~2")
                    setTextCaption("|||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------
                    strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Location|255~Zone|15" & _
                        "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Inspection Level|271~Type of Inspection|505~Inspection Plan|510~Sampling Plan|515~QL<sup>Major</sup>|272~QL<sup>Minor</sup>|272~Project Name|799"
                    '----------------------------------------------------------------------

                Case "220"  ' Q R Calendar
                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
                    strRepName = "Selection Criteria - Inspection Calendar"

                    SetDropDownList(3, "Period", "Target")
                    SetDropDownList(4, "Activity", "All~|" + GetActivityAndTaskToDo())
                    SetDropDownList(5, "Status", "All~|Not Planned~10|Planned / Pending~20|Inspected / Completed~30|Aborted / Cancelled~40|Accepted~50|Rejected~60")

                    SetDropDownList(6, "PO Status", "All~|Work In-Progress~8|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50")
                    SetDropDownList(7, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then
                        SetDropDownList(9, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(10, "PO QA Status", "Any~|" + GetGenDef("360", ""))
                    SetDropDownList(11, "Role", "Any~|QR Head~10|Inspector~20")
                    setTextCaption("|||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No|SubTeam member have multiple task on single date.")    'Set For Sr.No

                    '----------------------------------------------------------------------
                    strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Location|255~Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~Q R|249~Inspector|349" & _
                        "~Inspection Level|271~QL<sup>Major</sup>|272~QL<sup>Minor</sup>|272~Department|10~Project Name|799"
                    '----------------------------------------------------------------------
                    ' ================ End - Quality Inspections ====================================
                Case "021"  ' Invoice Nav
                    ' intExporterMode = CommonFxn.ShipperMode(-1)
                    strRepName = "Selection Criteria - Shipping Invoice"

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    strValue = "All~0|Date of Invoice~1|Date of Good Received~2|Date of Document Received~3" _
                        & "|Actual " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~4" _
                        & "|AWB/BL Date~25|ETD~21|ETA~22|Sailed Out~23|In-store~24" _
                        & "|Commission Note Date~31|FCR Date~32|Payment Due Date~33|Document Sent Date~34|Document Receiving Date~35|Payment Date~36"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|PO " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)


                    strValue = "Open~0|Approval Pending~40|Ready~20|Loaded~60|Sailed-out~70"
                    If CommonFxn.User.ContactType < 1 Then strValue &= "|Commission Note Pending~81|Commission Note Raised~82"
                    strValue &= "|Payment Not Received~83|FCR Not Defined~84|Docs Not Sent~85|Docs not Received~86|Cancel~30"
                    strValue &= "|ALL~99"
                    SetDropDownList(4, "Invoice Status", strValue)

                    SetDropDownList(5, "PO Status", "All~|Work In-Progress~8|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50")
                    SetDropDownList(6, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    SetDropDownList(9, "Search", "Invoice|Purchase Order|Item")
                    SetDropDownList(10, "PO Items", "Any~0|Have Items~1|Have no Items~2")
                    SetDropDownList(11, "PO Logistic Status", "Any~|" + GetGenDef("370", ""))
                    SetDropDownList(12, "Enclosures", "All~0|Have Enclosures~1|Have No Enclosures~2")
                    SetDropDownList(13, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~Port of Loading|240~Port of Discharge|240~Payment Term|224~Ship Via|225~Season|203~Project Name|799~Company|791~Product Category|204"
                Case "023"  '  Asso Invoice Nav
                    ' intExporterMode = CommonFxn.ShipperMode(-1)
                    strRepName = "Selection Criteria - Shipping Invoice"

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    strValue = "All~0|Date of Invoice~1|Date of Good Received~2|Date of Document Received~3" _
                        & "|Actual " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~4" _
                        & "|AWB/BL Date~25|ETD~21|ETA~22|Sailed Out~23|In-store~24" _
                        & "|Commission Note Date~31|FCR Date~32|Payment Due Date~33|Document Sent Date~34|Document Receiving Date~35|Payment Date~36"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|PO " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)


                    strValue = "Open~0|Approval Pending~40|Ready~20|Loaded~60|Sailed-out~70"
                    If CommonFxn.User.ContactType < 1 Then strValue &= "|Commission Note Pending~81|Commission Note Raised~82"
                    strValue &= "|Payment Not Received~83|FCR Not Defined~84|Docs Not Sent~85|Docs not Received~86|Cancel~30"
                    strValue &= "|ALL~99"
                    SetDropDownList(4, "Invoice Status", strValue)

                    SetDropDownList(5, "PO Status", "All~|Work In-Progress~8|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50")
                    SetDropDownList(6, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    SetDropDownList(9, "Search", "Invoice|Purchase Order|Item")
                    SetDropDownList(10, "PO Items", "Any~0|Have Items~1|Have no Items~2")
                    SetDropDownList(11, "PO Logistic Status", "Any~|" + GetGenDef("370", ""))
                    SetDropDownList(12, "Enclosures", "All~0|Have Enclosures~1|Have No Enclosures~2")
                    SetDropDownList(13, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    strSelCriteria = "Vendor|232" _
                        & "~Port of Loading|240~Port of Discharge|240~Payment Term|224~Ship Via|225~Season|203~Project Name|799"
                Case "026", "026ALL"  ' Invoice PO Item Help
                    ' intExporterMode = CommonFxn.ShipperMode(-1)
                    strRepName = "Advance Search - PO Item Detail "

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")

                    strValue = "All~0|Receiving Period~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|PO " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "All~99|Open~0|On Hold~20|T & A not made~41" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56" _
                        & "|Intial Consolidation not done~78|Shipment Started~71" _
                        & "|Closed~65|Cancelled~50"
                    SetDropDownList(5, "Status", strValue)

                    SetDropDownList(6, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|Customer~12|Vendor~13|Team~14")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") & IIf(strRepID = "026ALL", "", "|H") & "" & _
                        "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") & IIf(strRepID = "026ALL", "", "|H") & "" & _
                        "~Buyer|231" & IIf(strRepID = "026ALL", "", "|H") & "" & _
                        "~Department|10" & IIf(strRepID = "026ALL", "", "|H") & "" & _
                        "~Customer Country|227" & IIf(strRepID = "026ALL", "", "|H") & "" & _
                        "~Vendor Contact|233" & IIf(strRepID = "026ALL", "", "|H") & "" & _
                        "~Vendor Country|226" & IIf(strRepID = "026ALL", "", "|H") & "" & _
                        "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & IIf(strRepID = "026ALL", "", "|H") & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"

                    '--========================================== Added By Vinay For Monitering CFL ========================================

                Case "CFLPO"  ' Invoice PO Item Help
                    ' intExporterMode = CommonFxn.ShipperMode(-1)
                    strRepName = "Advance Search - PO Item Detail "

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")

                    strValue = "All~0|Receiving Period~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|PO " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "All~99|Open~0|On Hold~20|Closed~65"
                    SetDropDownList(5, "Status", strValue)

                    SetDropDownList(6, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Customer~12|Vendor~13")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    strSelCriteria = "Customer|230~Vendor|232~~Buyer|231Department|10 " & _
                        "~Product Category|204~Product|205~Ship Via|225~Port of Loading|240~Port of Discharge|240"



                Case "023"  ' Shipping Consoliation Nav Advance Search
                    strRepName = "Advance Search - Shipping Consolidation"

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")

                    strValue = "All~0|ETD~21|ETA~22|Sailed Out~23|In-store~24|AWB/BL Date~25" _
                        & "|Invoice Date~26|Shipping Date~27|EP Copy Receipt Date~28" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|PO " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    strValue = "All~99|Initial~11|Final~12|Sailed Out~13"
                    SetDropDownList(5, "Status", strValue)

                    SetDropDownList(6, "Search", "All~0|Vessel~31|PO~11|Item~21|Voyage~22" _
                        & "|AWB/BL No.~32|HAWB No.~33|Invoice~34|Shipping No.~35" _
                        & "|Container No.~36|Customer~12|Vendor~13")
                    SetDropDownList(7, "Comments", "All~0|Have comments unread~1|Have comments~2")

                    setTextCaption("||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~L R|250~Ship Via|225~Port of Loading|240~Port of Discharge|240~Container Type|253"

                Case "024"  ' Inital Consolidation POItemHelp Advance Search
                    strRepName = "Advance Search - PO Item Detail"

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    strValue = "All~0|Receiving Period~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|PO " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Inline Inspection due for~31" _
                        & "|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "All~99|Work In-progress~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|T & A not made~41" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56" _
                        & "|Intial Consolidation not done~78" _
                        & "|Closed~50|Cancelled~65"
                    SetDropDownList(5, "Status", strValue)

                    SetDropDownList(6, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|Customer~12|Vendor~13|Team~14")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~Buyer|231~Department|10" & _
                        "~Customer Country|227~Vendor Contact|233~Vendor Country|226" & _
                        "~Product Category|204~Product|205~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Size Group|257~Project Name|799"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "0280"  ' PO Consoliation Advance Search
                    strRepName = "Selection Criteria - PO Consolidation (Final)"

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")

                    strValue = "All~0|ETD~21|ETA~22|Sailed Out~23|In-store~24|AWB/BL Date~25" _
                        & "|Invoice Date~26|Shipping Date~27|EP Copy Receipt Date~28" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|PO " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(5, "Status", "All~99|Pending~12|Sailed Out~13")
                    SetDropDownList(9, "Search", "All~0|Vessel~31|PO~11|Item~21|Voyage~22" _
                        & "|AWB/BL No.~32|HAWB No.~33|Invoice~34|Shipping No.~35" _
                        & "|Container No.~36|Customer~12" _
                        & "|Vendor~13")
                    SetDropDownList(7, "Comments", "All~0|Have comments unread~1|Have comments~2")

                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~Season|203~L R|250~Ship Via|225~Port of Loading|240~Port of Discharge|240~Container Type|253"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "0282"  ' PO Consoliation (Initail) Advance Search
                    strRepName = "Selection Criteria - PO Consolidation (Initial)"

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")

                    strValue = "All~0|ETD~21|ETA~22|Sailed Out~23|In-store~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|PO " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    'SetDropDownList(5, "Status", "All~99|Pending~12|Sailed Out~13")
                    SetDropDownList(9, "Search", "All~0|Vessel~31|PO~11|Item~21|Voyage~22" _
                        & "|Customer~12" _
                        & "|Vendor~13")
                    SetDropDownList(7, "Comments", "All~0|Have comments unread~1|Have comments~2")

                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~Season|203~L R|250~Ship Via|225~Port of Loading|240~Port of Discharge|240"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "022"  ' Invoice Payment
                    strRepName = "Selection Criteria - Payment"
                    SetDropDownList(3, "Period", "ALL~0|Commission Note Date~19|Date of Invoice~1|AWB Date~11|Sailed-out Date~12|FCR Date~21|Payment Due Date~22|Document Sent Date~23|Document Receiving Date~24|Payment Date~25")
                    'SetDropDownList(3, "Dates", "All|Since|Period") 'Complete
                    SetDropDownList(4, "Payment Status", "Commission Note Pending~18|Commission Note Raised~19|Payment Not Received~0|FCR Not Defined~1|Docs Not Sent~2|Docs not Received~3|ALL~99")
                    SetDropDownList(5, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    SetDropDownList(6, "Search", "Customer~0|Vendor~1|Invoice No.~2|AWB No.~3|PO~4|Item~5")
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    setTextCaption("||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~LR|245~Currency|6"

                Case "022LC"  ' LC Payment
                    strRepName = "Selection Criteria - LC Payment"
                    SetDropDownList(3, "Period", "ALL~0|Date of Invoice~1|AWB Date~11|Sailed-out Date~12|Payment Date~25")
                    'SetDropDownList(3, "Dates", "All|Since|Period") 'Complete
                    SetDropDownList(4, "Payment Status", "Payment Not Received~0|ALL~99")
                    SetDropDownList(5, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    SetDropDownList(6, "Search", "Customer~0|Vendor~1|Invoice No.~2|AWB No.~3|PO~4|Item~5")
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    setTextCaption("||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~LR|245~Currency|6"

                Case "022C"  ' Commision Listing
                    strRepName = "Advance Search - Commission Listing"

                    SetDropDownList(3, "Period", "ALL~0|Commission Note Date~19|Date of Invoice~1|AWB Date~11|Sailed-out Date~12|FCR Date~21|Payment Due Date~22|Document Sent Date~23|Document Receiving Date~24|Payment Date~25")
                    'SetDropDownList(3, "Dates", "All|Since|Period") 'Complete
                    SetDropDownList(4, "Payment Status", "Commission Note Pending~18|Commission Note Raised~19|Payment Not Received~0|FCR Not Defined~1|Docs Not Sent~2|Docs not Received~3|ALL~99")
                    SetDropDownList(5, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    SetDropDownList(6, "Search", "Customer~0|Vendor~1|Invoice No.~2|AWB No.~3|PO~4|Item~5")

                    setTextCaption("||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232~PO Category|788~LR|245~Currency|6"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "025"  ' Claims
                    strRepName = "Selection Criteria - Claim "

                    SetDropDownList(3, "Period", "All|Claim Date~1|Date of Creation~98|Date of Modification~99")

                    strValue = "All~0|Pending~1|Settled~2"
                    If Val(CommonFxn.GetValidationValue(51)) > 0 Then strValue &= "|Pending (Self)~11|Settled (Self)~12|Pending (Vendor)~21|Settled (Vendor)~22"
                    SetDropDownList(4, "Status", strValue)

                    SetDropDownList(5, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No|(Not Included in MIS)")    'Set For Sr.No
                    strSelCriteria = "Customer|792~Vendor|790~Buyer|231~Department|10~Currency|6" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~Claim Type|520"

                Case "QI018"  ' Quality Issue
                    strRepName = "Selection Criteria - Quality Issue "

                    SetDropDownList(3, "Period", "All|Issue Notification Date~1|Issue Receipt Date~2|Issue Entry Date~96|Issue Modification Date~97|Comments On~14")
                    SetDropDownList(4, "Issue Type", "All~0|Initial~1|Repeat~2")
                    SetDropDownList(8, "Comments", "All~0|Have comments unread~1|Have Critical Comment~11|Have Moderate Comment~12|Any Comment~13")

                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Team~14|Comments~29")
                    SetDropDownList(10, "Status", "All~99|Open~0|Close~65")
                    '' setTextCaption("|||||Search|")
                    setTextCaption("|||||Search|Commnet Count", "||||||N")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|792~Vendor|790~Buyer|231~Department|10~Nature of Issue|881~Resolution|880"

                    If Trim(strOptionID) = "401094000" Then setChktCaption("Include Comment Audit Date") ' For Name And Date

                Case "DN01"
                    strRepName = "Advance Search - Commission Note "

                    strValue = "All~0|Debit Note Date~1|Debit Note Due Date~2" _
                        & "|Date of Invoice~11|Date of Good Received~12|Date of Document Received~13|Ex-factory Date~14" _
                        & "|AWB/BL Date~25|ETD~21|ETA~22|Sailed Out~23|In-store~24" _
                        & "|FCR Date~32|Payment Due Date~33|Document Sent Date~34|Document Receiving Date~35|Payment Date~36" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(5, "Status", "Open~0|On Hold~20|Closed~65|Cancelled~50|All~99")

                    strValue = "All~0|Payment Not Received~1|Part Payment Received~2|Short Payment Received~3|Full Payment Received~9"
                    If Val(CommonFxn.GetValidationValue(51)) > 0 Then strValue &= "|Claims Settled~7"
                    SetDropDownList(6, "Action", strValue)

                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233~Vendor Country|2072~Vendor Zone|15" & _
                        "~Currency|6"
                    setChktCaption("Sr.No")    'Set For Sr.No



                

                Case "DN02"
                    strRepName = "Advance Search - Commission Receipt "

                    strValue = "All~0|Commission Receipt Date~1" _
                        & "Debit Note Date~41|Debit Note Due Date~42" _
                        & "|Date of Invoice~11|Date of Good Received~12|Date of Document Received~13|Ex-factory Date~14" _
                        & "|AWB/BL Date~25|ETD~21|ETA~22|Sailed Out~23|In-store~24" _
                        & "|FCR Date~32|Payment Due Date~33|Document Sent Date~34|Document Receiving Date~35|Payment Date~36" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(5, "Status", "Open~0|On Hold~20|Closed~65|Cancelled~50|All~99")

                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232~Currency|6"
                    setChktCaption("Sr.No")    'Set For Sr.No
                    ' ================ End - Logistics ==============================================

                    ' ================ Associate ====================================================
                    '    '------------------------------Associate Count----------------------------------------
                    'Case "ASS0"
                    '    strRepName = "Associate Count"
                    '    strValue = "All~0|Date of Creation~1|Date of Modification~2|Date Discontinued~3|Date of Recontinued~4" _
                    '        & "|Date Sample Request Recieved~12|Date PO Recieved~22|Date of Shipment~42"
                    '    SetDropDownList(3, "Period", strValue)

                    '    strValue = "All~0|Approved~1|Not Approved~2|Discontinued~3|Recontinued~4" _
                    '        & "|Sample Request Recieved~11|Sample in Development~12|Sample Rejected~15|PO Recieved~21|In Production~22|Shipped~41"
                    '    SetDropDownList(4, "Status", strValue)

                    '    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '    setChktCaption("Sr.No")    'Set For Sr.No

                    '    '-- RowData1,RowData2,RowData3---------
                    '    strValue = "Product~38|Customer~1|Vendor~11"
                    '    '' & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54|Quota Category~55"
                    '    SetDropDownList(12, "Row Data 1", strValue)
                    '    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    '    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    '    strSelCriteria = "Customer|230~Vendor|200~Product|205"
                    '    '----------------------------------------------------------------------
                Case "301019000"  ' Group Testing Nav
                    strRepName = "Advance Search - Group Testing Nav"
                    strValue = "All~0|Group Testing Generation Date~2"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(5, "Status", "All~99|Open~0|Closed~65")
                    '----------------------------------------------------------------------
                    'SetDropDownList(9, "Search", "All~0|PO~11")
                    'setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232"
                Case "VPODN01"
                    strRepName = "Advance Search - Vendor Debit Note "

                    strValue = "All~0|Debit Note Date~1"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(5, "Status", "Open~0|On Hold~20|Closed~65|Cancelled~50|All~99")

                    strValue = "All~0|Payment Not Received~1"

                    SetDropDownList(6, "Action", strValue)

                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Supplier|994~Processor|993~JobWorker|995"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "ASSO03"                  ' Customer Department wise taxes
                    strValue = "Group Company~11|Introduced by~12|Associate Category~13" _
                        & "|Product~31|Department~32" _
                        & "|Currency~21|Price Terms~22|Payment Terms~23|Ship Via~24" _
                        & "|" & getUDPData("01")
                    strRepName = "Selection Criteria - Customer"
                    SetDropDownList(0, "Period", "All|Customer created|Customer modified|Customer approved")
                    SetDropDownList(3, "Dates", "All|From Date")
                    SetDropDownList(4, "Status", "All~0|Approved~11|Unapproved~12|Active~9|Enable~4|Disabled~5")
                    'SetDropDownList(13, "Order by", "Customer|Country|Customer + Country|Country + Customer")

                    SetDropDownList(5, "Search", "Any Address|" + getCustomerData("33", "01"))
                    'SetDropDownList(6, "And", "Any Contact|" + getCustomerData("34", "01"))
                    'SetDropDownList(7, "And", strValue)
                    'SetDropDownList(8, "And", strValue)
                    'SetDropDownList(9, "And", strValue)

                    'SetDropDownList(10, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    If blnColorCode Then
                        SetDropDownList(11, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(12, "Status", "All Customers~0|Active Customers (Having PO's or SR)~1")
                    setTextCaption("|Search|And|And|And|And")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Customer|208~Country|5~Zone|15~Category|731~Division|247|H"
                    '------------------------------------------------------------------------

                Case "ASSO01"                  ' Customer Listing
                    strValue = "Group Company~11|Introduced by~12|Associate Category~13" _
                        & "|Product~31|Department~32" _
                        & "|Currency~21|Price Terms~22|Payment Terms~23|Ship Via~24" _
                        & "|" & getUDPData("01")
                    strRepName = "Selection Criteria - Customer"
                    SetDropDownList(0, "Period", "All|Customer created|Customer modified|Customer approved")
                    SetDropDownList(3, "Dates", "All|Since|Period")
                    SetDropDownList(4, "Status", "All~0|Approved~11|Unapproved~12|Active~9|Enable~4|Disabled~5")
                    'SetDropDownList(13, "Order by", "Customer|Country|Customer + Country|Country + Customer")

                    SetDropDownList(5, "Search", "Any Address|" + getCustomerData("33", "01"))
                    SetDropDownList(6, "And", "Any Contact|" + getCustomerData("34", "01"))
                    SetDropDownList(7, "And", strValue)
                    SetDropDownList(8, "And", strValue)
                    SetDropDownList(9, "And", strValue)

                    SetDropDownList(10, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    If blnColorCode Then
                        SetDropDownList(11, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(12, "Status", "All Customers~0|Active Customers (Having PO's or SR)~1")
                    setTextCaption("|Search|And|And|And|And")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Customer|208~Country|5~Zone|15~Category|731~Division|247|H"
                    '------------------------------------------------------------------------
                Case "ASSO02"                  ' Vendor Listing
                    strValue = "Group Company~11|Introduced by~12|Associate Category~13" _
                        & "|Product~31|Year of Establishment~71|Year of Turnover~72|Turnover in US $~73|Turnover in Rs.~74|Main Client(s)~75" _
                        & "|" & getUDPData("02")
                    strRepName = "Selection Criteria - Vendor"
                    SetDropDownList(0, "Period", "All|Vendor created|Vendor modified|Vendor approved")
                    SetDropDownList(3, "Dates", "All|Since|Period")
                    SetDropDownList(4, "Status", "All~0|Approved~11|Unapproved~12|Active~9|Enable~4|Disabled~5")
                    SetDropDownList(5, "Search", "Any Address|" + getCustomerData("33", "02"))
                    SetDropDownList(6, "And", "Any Contact|" + getCustomerData("34", "02"))
                    'SetDropDownList(6, "And", "Main Client(s)")

                    SetDropDownList(7, "And", strValue)
                    SetDropDownList(8, "And", strValue)
                    SetDropDownList(9, "And", strValue)

                    SetDropDownList(10, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    If blnColorCode Then
                        SetDropDownList(11, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(12, "Compliance", "All Vendors~0|Inital Compliance Pending~11")
                    setTextCaption("|Search|And|And|And|And")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Vendor|209~Country|5~Zone|15~Category|732~Division|247"
                    '------------------------------------------------------------------------

                Case "ASSO16"                  ' Supplier Listing
                    strValue = "Group Company~11|Introduced by~12|Associate Category~13" _
                        & "|Product~31|Year of Establishment~71|Year of Turnover~72|Turnover in US $~73|Turnover in Rs.~74|Main Client(s)~75" _
                        & "|" & getUDPData("17")
                    strRepName = "Selection Criteria - Supplier"
                    SetDropDownList(0, "Period", "All|Supplier created|Supplier modified|Supplier approved")
                    SetDropDownList(3, "Dates", "All|Since|Period")
                    SetDropDownList(4, "Status", "All~0|Approved~11|Unapproved~12|Active~9|Enable~4|Disabled~5")
                    SetDropDownList(5, "Search", "Any Address|" + getCustomerData("33", "16"))
                    SetDropDownList(6, "And", "Any Contact|" + getCustomerData("34", "16"))
                    'SetDropDownList(6, "And", "Main Client(s)")

                    SetDropDownList(7, "And", strValue)
                    SetDropDownList(8, "And", strValue)
                    SetDropDownList(9, "And", strValue)

                    SetDropDownList(10, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    If blnColorCode Then
                        SetDropDownList(11, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(12, "Compliance", "All Supplier~0|Inital Compliance Pending~11")
                    setTextCaption("|Search|And|And|And|And")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Supplier|994~Country|5~Zone|15~Category|732~Division|247"
                    '------------------------------------------------------------------------
                Case "ASSO17"                  ' Processor Listing
                    strValue = "Group Company~11|Introduced by~12|Associate Category~13" _
                        & "|Product~31|Year of Establishment~71|Year of Turnover~72|Turnover in US $~73|Turnover in Rs.~74|Main Client(s)~75" _
                        & "|" & getUDPData("17")
                    strRepName = "Selection Criteria - Processor"
                    SetDropDownList(0, "Period", "All|Processor created|Processor modified|Processor approved")
                    SetDropDownList(3, "Dates", "All|Since|Period")
                    SetDropDownList(4, "Status", "All~0|Approved~11|Unapproved~12|Active~9|Enable~4|Disabled~5")
                    SetDropDownList(5, "Search", "Any Address|" + getCustomerData("33", "17"))
                    SetDropDownList(6, "And", "Any Contact|" + getCustomerData("34", "17"))
                    'SetDropDownList(6, "And", "Main Client(s)")

                    SetDropDownList(7, "And", strValue)
                    SetDropDownList(8, "And", strValue)
                    SetDropDownList(9, "And", strValue)

                    SetDropDownList(10, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    If blnColorCode Then
                        SetDropDownList(11, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(12, "Compliance", "All Processor~0|Inital Compliance Pending~11")
                    setTextCaption("|Search|And|And|And|And")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Processor|993~Country|5~Zone|15~Category|732~Division|247"
                    '------------------------------------------------------------------------

                Case "ASSO18"                  ' Jobworker Listing
                    strValue = "Group Company~11|Introduced by~12|Associate Category~13" _
                        & "|Product~31|Year of Establishment~71|Year of Turnover~72|Turnover in US $~73|Turnover in Rs.~74|Main Client(s)~75" _
                        & "|" & getUDPData("18")
                    strRepName = "Selection Criteria - Jobworker"
                    SetDropDownList(0, "Period", "All|Jobworker created|Jobworker modified|Jobworker approved")
                    SetDropDownList(3, "Dates", "All|Since|Period")
                    SetDropDownList(4, "Status", "All~0|Approved~11|Unapproved~12|Active~9|Enable~4|Disabled~5")
                    SetDropDownList(5, "Search", "Any Address|" + getCustomerData("33", "18"))
                    SetDropDownList(6, "And", "Any Contact|" + getCustomerData("34", "18"))
                    'SetDropDownList(6, "And", "Main Client(s)")

                    SetDropDownList(7, "And", strValue)
                    SetDropDownList(8, "And", strValue)
                    SetDropDownList(9, "And", strValue)

                    SetDropDownList(10, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    If blnColorCode Then
                        SetDropDownList(11, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(12, "Compliance", "All Jobworker~0|Inital Compliance Pending~11")
                    setTextCaption("|Search|And|And|And|And")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    strSelCriteria = "Jobworker|995~Country|5~Zone|15~Category|732~Division|247"
                    '------------------------------------------------------------------------


                Case "ASSO21"                  ' Liasion Agencies
                    strRepName = "Selection Criteria - Liasion Agencies"
                    SetDropDownList(3, "Dates", "All|Since|Period")
                    SetDropDownList(0, "Period", "All|Liasion Agencies created|Information modified")
                    SetDropDownList(4, "Status", "All~0|Approved~11|Unapproved~12|Enable~4|Disabled~5")
                    ' SetDropDownList(5, "Search", "Any Address|" + getCustomerData("33", "91"))
                    ' SetDropDownList(6, "And", "Any Contact|" + getCustomerData("34", "91"))

                    ' SetDropDownList(7, "And", strValue)
                    ' SetDropDownList(8, "And", strValue)
                    ' SetDropDownList(9, "And", strValue)

                    ' SetDropDownList(10, "Comments", "All~0|Have comments unread~1|Have comments~2")

                    setTextCaption("|Search|And|And|And|And")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Liasion Agencies|214~Country|5~Zone|15~Category|742~Division|247"
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '------------------------------------------------------------------------

                Case "ASSO81"                  ' Yellow Pages Listing
                    strValue = "Group Company~11|Introduced by~12|Associate Category~13|" & getUDPData("81")
                    strRepName = "Selection Criteria - Yellow Pages"
                    SetDropDownList(4, "Status", "All~0|Approved~11|Unapproved~12|Enable~4|Disabled~5")
                    SetDropDownList(3, "Dates", "All|Since|Period")
                    SetDropDownList(0, "Period", "All|Yellow Pages created|Yellow Pages modified")
                    SetDropDownList(5, "Search", "Any Address|" + getCustomerData("33", "81"))
                    SetDropDownList(6, "And", "Any Contact|" + getCustomerData("34", "81"))

                    SetDropDownList(7, "And", strValue)
                    SetDropDownList(8, "And", strValue)
                    SetDropDownList(9, "And", strValue)
                    SetDropDownList(10, "Comments", "All~0|Have comments unread~1|Have comments~2")

                    setTextCaption("|Search|And|And|And|And")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Yellow Pages|212~Country|5~Zone|15~Category|741~Division|247|H"
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '------------------------------------------------------------------------

                Case "ASSO82"                  ' Personal Address Book Listing
                    strValue = "Group Company~11|Introduced by~12|Associate Category~13|" & getUDPData("82")
                    strRepName = "Selection Criteria - Personal Address Book"
                    SetDropDownList(4, "Status", "All~0|Approved~11|Unapproved~12|Enable~4|Disabled~5")
                    SetDropDownList(3, "Dates", "All|Since|Period")
                    SetDropDownList(0, "Period", "All|Personal Address Book created|Personal Address Book modified")
                    SetDropDownList(5, "Search", "Any Address|" + getCustomerData("33", "82"))
                    SetDropDownList(6, "And", "Any Contact|" + getCustomerData("34", "82"))

                    SetDropDownList(7, "And", strValue)
                    SetDropDownList(8, "And", strValue)
                    SetDropDownList(9, "And", strValue)

                    SetDropDownList(10, "Comments", "All~0|Have comments unread~1|Have comments~2")

                    setTextCaption("|Search|And|And|And|And")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Personal Address Book|213~Country|5~Zone|15~Category|742~Division|247|H"
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '------------------------------------------------------------------------

                Case "ASSO91"                  ' Company Information
                    strRepName = "Selection Criteria - Company Information"
                    SetDropDownList(4, "Status", "All~0|Approved~11|Unapproved~12|Enable~4|Disabled~5")
                    SetDropDownList(3, "Dates", "All|Since|Period")
                    SetDropDownList(0, "Period", "All|Company created|Company Information modified")
                    ' SetDropDownList(5, "Search", "Any Address|" + getCustomerData("33", "91"))
                    ' SetDropDownList(6, "And", "Any Contact|" + getCustomerData("34", "91"))

                    ' SetDropDownList(7, "And", strValue)
                    ' SetDropDownList(8, "And", strValue)
                    ' SetDropDownList(9, "And", strValue)

                    ' SetDropDownList(10, "Comments", "All~0|Have comments unread~1|Have comments~2")

                    setTextCaption("|Search|And|And|And|And")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Company Information|214~Country|5~Zone|15~Category|742~Division|247"
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '------------------------------------------------------------------------

                Case "AADD01", "AADD02", "AADD21", "AADD81", "AADD82", "AADD91"               ' Associate Address Listing
                    If strRepID = "AADD01" Then
                        strRepName = "Selection Criteria - Customer Address Listing "
                    ElseIf strRepID = "AADD02" Then
                        strRepName = "Selection Criteria - Vendor Address Listing "
                    ElseIf strRepID = "AADD21" Then
                        strRepName = "Selection Criteria - Liasion Agencies' Address Listing "
                    ElseIf strRepID = "AADD81" Then
                        strRepName = "Selection Criteria - Yellow Pages Address Listing "
                    ElseIf strRepID = "AADD82" Then
                        strRepName = "Selection Criteria - Personal Book Address Listing "
                    ElseIf strRepID = "AADD91" Then
                        strRepName = "Selection Criteria - Company Address Listing "
                    End If
                    SetDropDownList(13, "Address", "Any Address~|" + getCustomerData("33", Trim(arrMoreCriteria(0)), "SubID"))
                    setTextCaption("||||||Search")
                    SetDatePicker()
                    strSelCriteria = "Country|5~Zone|15"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "ACON01", "ACON02", "ACON21", "ACON81", "ACON82", "ACON91"                  ' Associate Contact Listing

                    If strRepID = "ACON01" Then
                        strRepName = "Selection Criteria - Customer Contact Listing "
                    ElseIf strRepID = "ACON02" Then
                        strRepName = "Selection Criteria - Vendor Contact Listing "
                    ElseIf strRepID = "ACON21" Then
                        strRepName = "Selection Criteria - Liasion Agencies' Contact Listing "
                    ElseIf strRepID = "ACON81" Then
                        strRepName = "Selection Criteria - Yellow Pages Contact Listing "
                    ElseIf strRepID = "ACON82" Then
                        strRepName = "Selection Criteria - Personal Book Contact Listing "
                    ElseIf strRepID = "ACON91" Then
                        strRepName = "Selection Criteria - Company Contact Listing "
                    End If
                    'SetDropDownList(3, "Period", "All~|Any Occasion~11|Date of Birth~12|Anniversary~13")
                    SetDropDownList(13, "Contact", "Any Contact~|" + getCustomerData("34", Trim(arrMoreCriteria(0)), "SubID"))
                    If (strRepID = "ACON01" Or strRepID = "ACON02") Then
                        SetDropDownList(14, "Status", "All~|Disabled~0|Active~1")
                    End If
                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Country|5~Zone|15~Residence Country|5"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "CUSTDEPT"                  ' Customer Department Listing
                    strRepName = "Selection Criteria - Department Listing"
                    SetDropDownList(14, "Status", "All|Approved|Unapproved")
                    setTextCaption("||||||Search")
                    SetDatePicker()
                    strSelCriteria = "Customer|208~Country|5~Zone|15~Department|258~Group Company|16~Category|281"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "ASSOCIATEPROFILE"     'Printing Criteria for Associate
                    If Trim(strMoreCriteria) = "01" Then     'Customer
                        strRepName = "Selection Criteria - Customer Profile "
                        setChktCaption("Address|Contact Persons|More Details|Comments|Mandatory Enclousres|Enclosuers|Product|Department|Compliance")
                    ElseIf Trim(strMoreCriteria) = "02" Then     'Vendor
                        strRepName = "Selection Criteria - Vendor Profile "
                        setChktCaption("Address|Contact Persons|More Details|Comments|Mandatory Enclousres|Enclosuers|Product|Clients")
                    ElseIf Trim(strMoreCriteria) = "81" Then     'Yellow Pages
                        strRepName = "Selection Criteria - Yellow Pages "
                        setChktCaption("Address|Contact Persons|More Details|Comments|Mandatory Enclousres|Enclosuers")
                    ElseIf Trim(strMoreCriteria) = "82" Then     'Personal Address Book
                        strRepName = "Selection Criteria - Personal Address Book "
                        setChktCaption("Address|Contact Persons|More Details|Comments|Mandatory Enclousres|Enclosuers")
                    End If
                    ' ================ End - Associates =============================================

                    ' ================ Compliance ===================================================
                Case "027"  ' Compliance Audit Nav Advance Search 
                    strRepName = "Advance Search - Compliance Audit"

                    SetDropDownList(3, "Period", "All~0|Audit Date~1|Reaudit Date~2|Date Modified~98|Date of Creation~99")
                    SetDropDownList(4, "Audit Type", "All|" + GetAuditType())
                    SetDropDownList(5, "Status", "All~99|In-Progress~0|Approve~1")
                    SetDropDownList(6, "Action", "All~0|Reaudit Pending~1")
                    SetDropDownList(7, "Data", "All~0|Only Recent Audits~2")
                    SetDropDownList(8, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    '------------------------------------------------------------------------

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    strSelCriteria = "Customer|230~Vendor|232~Location|255~Compliance|254~Auditor|19"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "127"  ' Compliance Audit Nav Advance Search 
                    strRepName = "Selection Criteria - Compliance Audit"

                    SetDropDownList(3, "Period", "All~0|Audit Date~1|Reaudit Date~2|Date Modified~98|Date of Creation~99")
                    SetDropDownList(4, "Audit Type", "All~|" + GetAuditType())
                    SetDropDownList(5, "Status", "All~99|In-Progress~0|Approve~1")
                    SetDropDownList(6, "Action", "All~0|Reaudit Pending~1")
                    SetDropDownList(7, "Data", "All~0|Only Recent Audits~2")
                    SetDropDownList(8, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232~Location|255~Compliance|254~Auditor|19"
                    setChktCaption("Sr.No")    'Set For Sr.No

                    ' ================ End - Compliance =============================================

                    ' ================ Administration ===============================================
                Case "071"  'Report Configuration Advance seacrh and Report Configuration Listing
                    strRepName = "Selection Criteria-Report Configuration"
                    strValue = "All~0|Date of Creation or Modification~1|Due Date~2"
                    SetDropDownList(3, "Period", strValue)

                    strValue = "All~0|Login In User~1"
                    SetDropDownList(4, "Type", strValue)

                    strValue = "All~0|Enable~1|Disable~2"
                    SetDropDownList(5, "Report Status", strValue)

                    strValue = "All Employee~0"
                    If Val(CommonFxn.ApplicationValues.Item("NoOfCustomers")) >= 0 Then strValue &= "|Customer~1"
                    If Val(CommonFxn.ApplicationValues.Item("NoOfVendors")) >= 0 Then strValue &= "|Vendor~2"
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~100" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~101" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~102" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~103" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~104" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~02~05")) & "~105" & _
                        "|Other Employee~106"

                    strValue &= "|All~999"
                    SetDropDownList(8, "On Demand", strValue)

                    strValue = "All~0|Daily~1|Monthly~2|Weekly~3"
                    SetDropDownList(9, "On Email", strValue)

                    setTextCaption("||||On Demand User Search|Email Address Search|Search||")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230|H~Vendor|232|H~Buyer|231|H" & _
                       "~Department|10|H~Vendor Zone|15|H" & _
                       "~Report Name|774~Report Group Name|38" & _
                       "~User|19|H"
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "071A"  'Report Configuration Advance seacrh and Report Configuration Listing
                    strRepName = "Selection Criteria-Report Configuration User List"
                    strValue = "All~0|Date of Creation or Modification~1|Due Date~2"
                    SetDropDownList(3, "Period", strValue)

                    strValue = "All~0|Login In User~1"
                    SetDropDownList(4, "Type", strValue)

                    strValue = "All~0|Enable~1|Disable~2"
                    SetDropDownList(5, "Report Status", strValue)

                    strValue = "Active~1|Disable~2|All~0"
                    SetDropDownList(6, "Include User", strValue)

                    strValue = "All Employee~0"
                    If Val(CommonFxn.ApplicationValues.Item("NoOfCustomers")) >= 0 Then strValue &= "|Customer~1"
                    If Val(CommonFxn.ApplicationValues.Item("NoOfVendors")) >= 0 Then strValue &= "|Vendor~2"
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~100" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~101" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~102" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~103" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~104" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~02~05")) & "~105" & _
                        "|Other Employee~106"
                    SetDropDownList(8, "User Type", strValue)

                    setTextCaption("||||On Demand User Search||Search||")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230" & IIf(Val(CommonFxn.ApplicationValues.Item("NoOfCustomers")) >= 0, "", "|H") & _
                        "~Vendor|232" & IIf(Val(CommonFxn.ApplicationValues.Item("NoOfVendors")) >= 0, "", "|H") & _
                        "~Buyer|231" & IIf(Val(CommonFxn.ApplicationValues.Item("NoOfCustomers")) >= 0, "", "|H") & _
                        "~Department|10" & IIf(Val(CommonFxn.ApplicationValues.Item("NoOfCustomers")) >= 0, "", "|H") & _
                        "~Vendor Zone|15" & IIf(Val(CommonFxn.ApplicationValues.Item("NoOfVendors")) >= 0, "", "|H") & _
                        "~Report Name|774~Report Group Name|38" & _
                        "~User|19"
                    'setChktCaption("Sr.No")    'Set For Sr.No

                Case "012048"  ' Task to-do
                    strRepName = "Selection Criteria - Task to-do"
                    SetDropDownList(3, "Period", "Target~0|Completed~1")
                    SetDropDownList(4, "Task Category", "All~99|All Shared Task(s)~98|All Personal Task(s)~97|" + GetGenDef("048", "recEnable=1"))
                    SetDropDownList(5, "Status", "All~|Pending~10|Overdue~20|Completed~30|Cancelled~40")
                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = IIf(CommonFxn.GetOption("401091025"), "User|19", "")
                    setChktCaption("Sr.No")    'Set For Sr.No

                Case "ADMDA1"      ' DATA AUDIT
                    strRepName = "Selection Criteria - Data Audit"
                    SetDropDownList(3, "Period", "Period")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    strValue = "All~0" + GetUserString()
                    SetDropDownList(7, "User(s)", strValue)
                    strValue = "All~0" + GetOptionString()
                    SetDropDownList(8, "Option Name", strValue)
                    'setRadioCaption("ORDER BY|User(s)|OptionName")

                Case "096"
                    strRepName = "Selection Criteria - Comment Log"
                    SetDropDownList(3, "Date", "All~0|Comment Date~1")
                    SetDropDownList(4, "Status", "All~0|Comments Read~1|Comments Unread~2")
                    SetDropDownList(5, "For", "All~0|My Team~1")
                    SetDropDownList(6, "Validity", "All~0|One Week~1|Two Weeks~2|One Month~3|Three Months~4|Six Months~5")
                    SetDropDownList(7, "Visibility", "All~0|Starred~1|Unstarred~1")
                    SetDropDownList(9, "Search", "Comments~1")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Context Type|775~User|19"
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '-----------------------------------------------------------------------

                Case "018POL"  ' Product Offer Listing
                    strRepName = "Selection Criteria - " & "Product Offer"
                    'IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0
                    IsPOApprovalEnabled = True

                    '----------------------------------------------------------------------

                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))

                    strValue = "All~0|Offer Date~96|Offer Valid Date~97|Date Modified~98|Date of Creation~99" _
                        & "|Shipment Date~19"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    '----------------------------------------------------------------------

                    strValue = "All~99" & IIf(IsPOApprovalEnabled, "|Approved~20|Work~0", "") & "|Closed~65" _
                        & ""
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------

                    If blnColorCode Then SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~2")

                    '----------------------------------------------------------------------
                    'SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14|Packing~24")
                    setTextCaption("||||||Search")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    '----------------------------------------------------------------------

                    'If Val(strPOTypes) = 900012 Then
                    '    strSelCriteria = "Company|791~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|2071|H" & _
                    '        "~Vendor Contact|233~Vendor Country|2072~Vendor Zone|15"
                    'Else
                    '    intExporterMode = CommonFxn.ExporterMode()
                    '    strSelCriteria = "Customer|230" & _
                    '        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                    '        "~Buyer|231~Department|10~Customer Country|2071" & _
                    '        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                    '        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                    '        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""
                    'End If
                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230~Vendor|232" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~M R|248" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                            "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                            "~Port of Loading|240~Port of Discharge|240~Size Group|257" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973"
                    '----------------------------------------------------------------------
                Case "016SIL"  ' Sample Invoice Listing
                    strRepName = "Selection Criteria - " & "Sample Invoice"
                    'IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0
                    IsPOApprovalEnabled = True

                    '----------------------------------------------------------------------

                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))

                    strValue = "All~0|Invoice Date~96|Offer Valid Date~97|Date Modified~98|Date of Creation~99" _
                        & "|Shipment Date~19"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    '----------------------------------------------------------------------

                    strValue = "All~99" & IIf(IsPOApprovalEnabled, "|Approved~20|Work~0", "") & "|Closed~65" _
                        & ""
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------

                    If blnColorCode Then SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~2")

                    '----------------------------------------------------------------------
                    'SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14|Packing~24")
                    'setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    '----------------------------------------------------------------------

                    'If Val(strPOTypes) = 900012 Then
                    '    strSelCriteria = "Company|791~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|2071|H" & _
                    '        "~Vendor Contact|233~Vendor Country|2072~Vendor Zone|15"
                    'Else
                    '    intExporterMode = CommonFxn.ExporterMode()
                    '    strSelCriteria = "Customer|230" & _
                    '        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                    '        "~Buyer|231~Department|10~Customer Country|2071" & _
                    '        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                    '        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                    '        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""
                    'End If
                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230~Vendor|232" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~M R|248" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                            "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                            "~Port of Loading|240~Port of Discharge|240~Size Group|257" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973"
                    '----------------------------------------------------------------------
                    ' ================ End - Administration =========================================

                Case "PI01" ' PI Nav
                    strPOTypes = "900011"
                    strRepName = "Advance Search - Performa Invoice"

                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))
                    '----------------------------------------------------------------------
                    strValue = "All~0|Receiving Period~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & "~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Date~99|PI Sent Date~82|PO Verified On~89" _
                        & "|PI Modified On~98"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    SetDropDownList(5, "Status", "All~0|Work In-Progress~1|On Hold~2" & IIf(IsPOApprovalEnabled, "|Approved~3|Pending~4", ""))
                    '----------------------------------------------------------------------

                    strValue = "All~0|POs Not Confirmed~44" _
                        & "|PI Not Sent~81|PI Sent~82|PI Sent, but LC not Received~85"

                    strValue &= "|Intial Consolidation not done~78" _
                        & "|Invoice not made~61|Invoice not made though pending to Ship~60" _
                        & "|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                        & "|Invoice Ready, but not Loaded~66" _
                        & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"

                    SetDropDownList(6, "Action", strValue)
                    '----------------------------------------------------------------------

                    If blnColorCode Then SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    '----------------------------------------------------------------------

                    strValue = "All~0|PO~11|PI~30|Item~21|Customer~12|Vendor~13|Team~14"
                    SetDropDownList(9, "Search", strValue)

                    setTextCaption("|||||Search|PI No.|Item Ref.")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    SetDropDownList(10, "Item", "All~0|New~1|Repeat~2")
                    '----------------------------------------------------------------------
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())

                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230" _
                        & "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" _
                        & "~Buyer|231~Department|10~Customer Country|2071" _
                        & "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" _
                        & "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" _
                        & "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" _
                        & "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" _
                        & "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" _
                        & "~Ship Via|225~Port of Loading|240~Port of Discharge|240" _
                        & "~Project Name|799~Activity|328|H~Team Coordinator|247|H" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H~Season + Part|905"
                    '----------------------------------------------------------------------


                    '-PO Types Supplier,Job Work,Internal Work And Processor Order Start---By Deepak(30 Sep,2014) "302041000", "302044000", "302046000", "302048000"
                Case "VPOID_01", "VPOID_11", "VPOID_31", "VPOID_36"
                    Dim strCaptionMainID, strSearchCtrlList As String

                    strSearchCtrlList = ""
                    strCaptionMainID = ""
                    If strRepID = "VPOID_01" Then
                        strCaptionMainID = "32"
                        strSearchCtrlList = "~Supplier|994"
                    ElseIf strRepID = "VPOID_11" Then
                        strCaptionMainID = "34"
                        strSearchCtrlList = "~Processor|993"
                    ElseIf strRepID = "VPOID_31" Then
                        strCaptionMainID = "36"
                        strSearchCtrlList = "~Job Worker|995"
                    ElseIf strRepID = "VPOID_36" Then
                        strCaptionMainID = "38"
                        strSearchCtrlList = "~Production Unit|996"
                    End If
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & strCaptionMainID & "~08")) > 0
                    strCaptionConfigPrefix = "76~" & strCaptionMainID & "~"
                    strRepName = "Advance Search - " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "01"))
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))
                    strValue = "All~0|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16") & " Date") & "~1" _
                     & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~2"
                    SetDropDownList(3, "Period", strValue)
                    strValue = "In-Progress~00|Ready~20" _
                        & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancel~50" _
                        & "|All~99"
                    SetDropDownList(5, "Status", strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    SetDropDownList(9, "Search", Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.~0" & "|MRP No.~1")
                    'setTextCaption("|||||Search|" & )
                    setTextCaption("|||||Search")
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())

                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria &= strSearchCtrlList
                    '-PO Types Supplier,Job Work,Internal Work And Processor Order End----By Deepak

                    'Payment Details - VPO Types, Supplier, JobWorker, Internal JobWorker And Processor Order Start- By Amit(24 Feb,2015)
                Case "VPO_PaymentDetails"
                    strRepName = SelectionHeading("VPO_PaymentDetails")
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL")) '-- For Company
                    strValue = "All~0|Payment Date~1|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    strValue = "Supplier Order~01|Processor Order~11|Jobworker Order~31|Internal Work Order~36|Vendor PO~41|General Order~46"
                    SetDropDownList(4, "Status", "All~0|In-Progress~01|On Hold~18|Cancel~50|Approved~70|Close~65")
                    SetDropDownList(5, "Order Type", "All~|" & strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    setTextCaption("|||||Search|Search")
                    strSelCriteria = "Party|1043~Production Unit|996~Payment Mode|1037~Currency|6"

                    'Invoice Nav(Production Module) - PO Types, Supplier, JobWorker And Processor - Order Start- By Amit(13 Mar,2015)
                Case "VPO_InvoiceNav"
                    Dim strSearchCtrlList As String

                    strSearchCtrlList = ""

                    'strSearchCtrlList = "~Supplier|994~Processor|993~Job Worker|995~Production Unit|996~Material Type|1001~Material Category|789~Production Activity|343"
                    strSearchCtrlList = "~Supplier|994~Processor|993~Job Worker|995~Production Unit|996"

                    strRepName = "Advance Search - Invoice Details"
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    'SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))

                    strValue = "All~0|Invoice Date~1|PO Date~2|Date Modified~98|Date of Creation~99"

                    SetDropDownList(3, "Period", strValue)
                    strValue = "Supplier Purchase Order~01|Process Order~11|Jobworker Order~31|Internal Jobworker Order~36|General Invoice~00"
                    SetDropDownList(4, "Order Type", "All~|" & strValue)

                    'strValue = "Open~0|Approval Pending~40|Ready~20|Loaded~60|Sailed-out~70"
                    'If CommonFxn.User.ContactType < 1 Then strValue &= "|Commission Note Pending~81|Commission Note Raised~82"
                    'strValue &= "|Payment Not Received~83|FCR Not Defined~84|Docs Not Sent~85|Docs not Received~86|Cancel~30"
                    'strValue &= "|ALL~99"
                    SetDropDownList(5, "Invoice Status", "All~|Work In-Progress~8|On Hold~20|Closed~65|Cancelled~50|Approved~70|Approved but not paid~80")

                    SetDropDownList(6, "PO Status", "All~|Work In-Progress~8|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50")
                    SetDropDownList(9, "Search", "Invoice|Purchase Order|Item")
                    SetDropDownList(10, "PO Items", "Any~0|Have Items~1|Have no Items~2")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria &= strSearchCtrlList
                    'Invoice Nav(Production Module) - PO Types, Supplier, JobWorker And Processor - Order End- By Amit(13 Mar,2015)

                Case "VPO_InvL"     ' Case added by Mohit on 11 Dec 2015 for Toram
                    Dim strSearchCtrlList As String
                    strRepName = SelectionHeading("VPO_InvL")
                    strSearchCtrlList = ""

                    'strSearchCtrlList = "~Supplier|994~Processor|993~Job Worker|995~Production Unit|996~Material Type|1001~Material Category|789~Production Activity|343"
                    strSearchCtrlList = "~Supplier|994~Processor|993~Job Worker|995~Production Unit|996"

                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    'SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))

                    strValue = "All~0|Invoice Date~1|PO Date~2|Date Modified~98|Date of Creation~99"

                    SetDropDownList(3, "Period", strValue)
                    strValue = "Supplier Purchase Order~01|Process Order~11|Jobworker Order~31|Internal Jobworker Order~36|General Invoice~00"
                    SetDropDownList(4, "Order Type", "All~|" & strValue)

                    'strValue = "Open~0|Approval Pending~40|Ready~20|Loaded~60|Sailed-out~70"
                    'If CommonFxn.User.ContactType < 1 Then strValue &= "|Commission Note Pending~81|Commission Note Raised~82"
                    'strValue &= "|Payment Not Received~83|FCR Not Defined~84|Docs Not Sent~85|Docs not Received~86|Cancel~30"
                    'strValue &= "|ALL~99"
                    SetDropDownList(5, "Invoice Status", "All~|Work In-Progress~8|On Hold~20|Closed~65|Cancelled~50|Approved~70|Approved but not paid~80")

                    SetDropDownList(6, "PO Status", "All~|Work In-Progress~8|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50")
                    SetDropDownList(9, "Search", "Invoice|Purchase Order|Item")
                    SetDropDownList(10, "PO Items", "Any~0|Have Items~1|Have no Items~2")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria &= strSearchCtrlList
                    'Invoice Nav(Production Module) - PO Types, Supplier, JobWorker And Processor - Order End- By Amit(13 Mar,2015)

                    'Case added By Mohit on 16-10-2014
                Case "VPO_01L", "VPO_11L", "VPO_31L", "VPO_36L"         'Vendor PO Listing - 01 Supplier PO, 11 Process Order, 31 Job Work Order, 36 Internal Work Order 
                    Dim strCaptionMainID, strSearchCtrlList As String

                    strSearchCtrlList = ""
                    strCaptionMainID = ""
                    If strRepID = "VPO_01L" Then
                        strCaptionMainID = "32"
                        strSearchCtrlList = "~Supplier|994~Material Type|1001~Material Category|789~Currency|6"
                    ElseIf strRepID = "VPO_11L" Then
                        strCaptionMainID = "34"
                        strSearchCtrlList = "~Processor|993~Material Type|1001~Material Category|789~Currency|6"
                    ElseIf strRepID = "VPO_31L" Then
                        strCaptionMainID = "36"
                        strSearchCtrlList = "~Job Worker|995~Material Type|1001~Material Category|789~Currency|6~Production Activity|343"
                    ElseIf strRepID = "VPO_36L" Then
                        strCaptionMainID = "38"
                        strSearchCtrlList = "~Production Unit|996~Material Type|1001~Material Category|789~Production Activity|343"
                    End If
                    blnSelectMaterialViaAJAX = True

                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & strCaptionMainID & "~08")) > 0
                    strCaptionConfigPrefix = "76~" & strCaptionMainID & "~"
                    strRepName = "Selection Criteria - " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "01"))
                    '-- Company ----------------------------------------------------
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))
                    '-- Period -----------------------------------------------------
                    strValue = "All~0|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16") & " Date") & "~1" _
                     & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~2" _
                    & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '-- Status Added By Amit On 15-May-2015 For Toram -----------------------------------------------------
                    If strRepID = "VPO_01L" Then
                        strValue = "All~99|In-Progress~00|Ready~20" _
                            & IIf(IsPOApprovalEnabled, "|Approved~70", "") & "|Closed~65|Cancel~50|Material Not Received~2|Material Partially Received~1|Material Fully Received~0|Rate Greater Than MRP Rate~6|Order Qty Greater Than MRP Qty~7"
                    ElseIf strRepID = "VPO_11L" Then
                        strValue = "All~99|In-Progress~00|Ready~20" _
                            & IIf(IsPOApprovalEnabled, "|Approved~70", "") & "|Closed~65|Cancel~50|Material Not Issued~2|Material Partially Issued~1|Material Fully Issued~0|Material Not Received~3|Material Partially Received~4|Material Fully Received~5|Order Qty Greater Than MRP Qty~7"
                    ElseIf strRepID = "VPO_31L" Then
                        strValue = "All~99|In-Progress~00|Ready~20" _
                            & IIf(IsPOApprovalEnabled, "|Approved~70", "") & "|Closed~65|Cancel~50|Material Not Issued~2|Material Partially Issued~1|Material Fully Issued~0|Material Not Received~3|Material Partially Received~4|Material Fully Received~5|Rate Greater Than MRP Rate~6"
                    ElseIf strRepID = "VPO_36L" Then
                        strValue = "All~99|In-Progress~00|Ready~20" _
                            & IIf(IsPOApprovalEnabled, "|Approved~70", "") & "|Closed~65|Cancel~50|Material Not Issued~2|Material Partially Issued~1|Material Fully Issued~0|Material Not Received~3|Material Partially Received~4|Material Fully Received~5|Rate Greater Than MRP Rate~6"
                    End If

                    SetDropDownList(5, "Status", strValue)
                    '-- Fiscal Year ------------------------------------------------
                    SetDropDownList(6, "Fiscal Year", "All~|" & GetFiscalYear())
                    SetDropDownList(7, "Payment Status", "All~0|Paid~1|Unpaid~2")
                    'Select Case Trim(strRepID)
                    '    Case "VPO_01L"
                    '        SetDropDownList(9, "Search", "All~0| Buyer PO No~11|Customer Ref No~21|Customer Item Descr~31|MRP Ref No~32")
                    '        setTextCaption("|||||Search")
                    '    Case "VPO_11L"
                    SetDropDownList(9, "Search", "All~0" & IIf(Trim(strRepID) = "VPO_11L", "|Process Name~9", "") & "|Buyer PO No~11|Customer Ref No~21|Customer Item Descr~31|MRP Ref No~32")
                    setTextCaption("|||||Search")
                    '    Case "VPO_31L", "VPO_36L"
                    '        SetDropDownList(9, "Search", "All~0| Buyer PO No~11|Customer Ref No~21|Customer Item Descr~31|MRP Ref No~32")
                    '        setTextCaption("|||||Search")
                    'End Select
                    '---------------------------------------------------------------
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setTextCaption("|||||Search|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.")

                    intExporterMode = CommonFxn.ExporterMode()
                    setChktCaption("Sr.No")    'Set For Sr.No

                    '-- Right Side Selection Criteria ------------------------------
                    strSelCriteria &= strSearchCtrlList
                    '---------------------------------------------------------------
                Case "PROD_FeedBack" ' Production FeedBack------------------By DeepaK 29 NOV 2014
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
                    strRepName = "Advance Search - Production Feedback "
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL")) '-- For Company
                    strValue = "All~0|PO Receipt Date~1" _
                    & "|PO Create Date~2"
                    SetDropDownList(3, "Period", strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    strValue = "Work In-Progress~0|On Hold~20" _
                        & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|All~99"
                    SetDropDownList(5, "Status", strValue)
                    setTextCaption("|||||Search|PO No.|||||Item No.|||||MRP No.")
                    ' setTextCaption("|||||Search|MRP No.")
                    strSelCriteria &= "~Production Activity|343"

                Case "TaskCalendar"
                    strRepName = SelectionHeading("TaskCalendar")
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL")) '-- For Company
                    SetDropDownList(4, "Task Type", "All~-1|TNA~0|To-Do~1")
                    strValue = "All~0|Initial Date~1" _
                      & "|Target Date~2|Actual Date~3"
                    SetDropDownList(3, "Period", strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    setTextCaption("|||||Search|Task Detail")
                    strSelCriteria &= "~Team Head|245~User Name|36"
                    'Item|234
                Case "PO_MATALL"
                    strRepName = SelectionHeading("POMATALLOCATION")
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL")) '-- For Company
                    strValue = "All~0|Allocation Date~1|PO Date~2|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    SetDropDownList(4, "Allocation Status ", "All~-1|In Progress~00|Ready~20|On Hold~18|Cancelled~50|Approved & Locked~70|Released All~80|Deallocated All~85") '-- For Allocation Status 
                    setTextCaption("|||||Search|Search|||||Item Search")

                    strSelCriteria = "Customer|230~Vendor|232" & _
                          "~Buyer|231~Department|10~Customer Country|2071" & _
                          "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                          "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                          "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~M R|248" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                            "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                            "~Port of Loading|240~Port of Discharge|240~Size Group|257" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973"

                Case "MatAllocL"
                    strRepName = SelectionHeading("MatAllocL")
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL")) '-- For Company
                    strValue = "All~0|Allocation Date~1|PO Date~2|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    SetDropDownList(4, "Allocation Status ", "All~-1|In Progress~00|Ready~20|On Hold~18|Cancelled~50|Approved & Locked~70|Released All~80|Deallocated All~85") '-- For Allocation Status 
                    setTextCaption("|||||Search|Search|||||Item Search")

                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|328|H~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H~Season + Part|905"

                Case "EMAILLOG"
                    strRepName = SelectionHeading("EMAILLOG")
                    SetDropDownList(3, "Date", "All~0|Email Date~1")
                    SetDropDownList(4, "Status", "All~0|Email Sent~1|Email Sent Failied~2")
                    'SetDropDownList(5, "For", "All~0|My Team~1")
                    SetDropDownList(5, "Validity", "All~0|One Week~1|Two Weeks~2|One Month~3|Three Months~4|Six Months~5")
                    SetDropDownList(9, "")
                    setTextCaption("|||||Search|Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Log Type|1031~Associate Email|1032~Associate Address|1033~Associate Contact|1034~User Email|1035"

                Case "OFFLINELOG"
                    strRepName = SelectionHeading("OFFLINELOG")
                    SetDropDownList(3, "Date", "All~0|Synchronization Date~1")
                    SetDropDownList(4, "Synchronization Status", "All~0|Success~1|Failed~2")
                    SetDropDownList(5, "Log Type", "All~0|Sent Data To BuyerEase~S|Get Data From BuyerEase~G")
                    SetDropDownList(6, "Validity", "All~0|One Week~1|Two Weeks~2|One Month~3|Three Months~4|Six Months~5")
                    SetDropDownList(9, "")
                    setTextCaption("|||||Search|Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "User|1036"

                Case "COSTSHEET"
                    strRepName = SelectionHeading("COSTSHEET")
                    SetDropDownList(2, "Company", GetAssoHeader("91"))
                    SetDropDownList(3, "Fiscal Year", GetFiscalYear())

                Case "ACNOTE"
                    strRepName = SelectionHeading("ACNOTE")
                    SetDropDownList(2, "Company", GetAssoHeader("91"))
                    SetDropDownList(3, "Period", "All~0|Tranx Date~1|Date Modified~98|Date of Creation~99")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    SetDropDownList(4, "Status", "All~0|Work In-Progress~1|On Hold~18|Cancel~50|Approved~70|Close~65")
                    setTextCaption("|||||Search|Search")
                    strSelCriteria &= "Agent|1040"

                Case "ACPAYMENT"
                    strRepName = SelectionHeading("ACPAYMENT")
                    SetDropDownList(2, "Company", GetAssoHeader("91"))
                    SetDropDownList(3, "Period", "All~0|Tranx Date~1|Date Modified~98|Date of Creation~99")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    SetDropDownList(4, "Status", "All~0|Work In-Progress~1|On Hold~18|Cancel~50|Approved~70|Close~65")
                    setTextCaption("|||||Search|Search")
                    strSelCriteria &= "Agent|1040"

                Case "TnAPending"  ' TnA Alert List
                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()
                    strPOTypes = ""
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes("")
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    ''----------------------------------------------------------------------
                    strRepName = "Selection Criteria - Purchase Order Alerts & Exceptions"
                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")

                    strValue = "All~0|Receiving Period~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Activity Target Date~21|Activity Completion Date~22" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    'strValue = "Any Role~9|Alert (Exceptions - Self)~0" & _
                    '    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & " (Exceptions)~1" & _
                    '        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & " (Exceptions)~2" & _
                    '        "|Senior Management (Exceptions)~3"

                    'SetDropDownList(5, "Role", strValue)
                    SetDropDownList(6, "Status", "Open~0|On Hold~20|Closed~65|Cancelled~50|All~99")
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then
                        SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Customer~12|Vendor~13|Team~14")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    'setChktCaption("Sr.No")    'Set For Sr.No
                    ''----------------------------------------------------------------------
                    strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6" & _
                        "~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240"

                    strSelCriteria &= "~Activity|328"

                Case "ShipTrack"  ' Shipment Tracking (Indian Inc)

                    ''----------------------------------------------------------------------
                    strRepName = "Selection Criteria - Shipment Tracking"

                    strValue = "All~0|Date of Invoice~1|Date of Good Received~2|Date of Document Received~3" _
                        & "|AWB/BL Date~25|ETD~21|ETA~22|Sailed Out~23|In-store~24" _
                        & "|Document Sent Date~34|Document Receiving Date~35|Payment Date~36" _
                        & "|Date Modified~98|Date of Creation~99"

                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(6, "Status", "Open Invoices (Not Sailed Out Or Not available in system)~0|" & _
                                    "Open Invoices (Not Sailed Out)~1|Open Invoices (Not available in system)~2|Sailed Out~3|Closed~4|All~99")
                    SetDropDownList(7, "Stage", "All~|" + GetGenDef("610", "recEnable=1"))

                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    ''----------------------------------------------------------------------
                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~Port of Loading|240~Port of Discharge|240~Payment Term|224~Ship Via|225"

               
                Case "LIS_ST"  ' Shipment Tracking Listing (Indian Inc)

                    ''----------------------------------------------------------------------
                    strRepName = "Selection Criteria - Shipment Tracking"

                    strValue = "All~0|Date of Invoice~1|Date of Good Received~2|Date of Document Received~3" _
                        & "|AWB/BL Date~25|ETD~21|ETA~22|Sailed Out~23|In-store~24" _
                        & "|Document Sent Date~34|Document Receiving Date~35|Payment Date~36" _
                        & "|Date Modified~98|Date of Creation~99"

                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(6, "Status", "Open Invoices (Not Sailed Out Or Not available in system)~0|" & _
                                    "Open Invoices (Not Sailed Out)~1|Open Invoices (Not available in system)~2|Sailed Out~3|Closed~4|All~99")
                    SetDropDownList(7, "Stage", "All~|" + GetGenDef("610", "recEnable=1"))

                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    ''----------------------------------------------------------------------
                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~Port of Loading|240~Port of Discharge|240~Payment Term|224~Ship Via|225"

                Case "EFiling"  ' EFiling
                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()
                    strPOTypes = ""
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes("")
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    ''----------------------------------------------------------------------
                    strRepName = "Selection Criteria - E-Filing"
                    strCaptionConfigPrefix = "76~21~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")

                    strValue = "All~0|"
                    strValue &= GetSysData("76", "65,66")
                    SetDropDownList(2, "Action", strValue)

                    strValue = "All~0|Receiving Period~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Activity Target Date~21|Activity Completion Date~22" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    'strValue = "Any Role~9|Alert (Exceptions - Self)~0" & _
                    '    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & " (Exceptions)~1" & _
                    '        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & " (Exceptions)~2" & _
                    '        "|Senior Management (Exceptions)~3"

                    'SetDropDownList(5, "Role", strValue)
                    SetDropDownList(6, "Status", "Open~0|On Hold~20|Closed~65|Cancelled~50|All~99")
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then
                        SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Customer~12|Vendor~13|Team~14")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    'setChktCaption("Sr.No")    'Set For Sr.No
                    ''----------------------------------------------------------------------
                    strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6" & _
                        "~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240"

                    strSelCriteria &= "~Activity|328"



                Case "HologramRequest"  ' Hologram Request
                    
                    strRepName = "Selection Criteria - Hologram Request"

                    strValue = "All~0|Request Date~1|Expiry Date~2"
                    
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(6, "Status", "All~99|Pending~0|Skipped~1|Processed~2")
                    
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    strSelCriteria = "User|36~Item|1007"

                Case "VPO_PDTL"
                    strRepName = SelectionHeading("VPO_PDTL")
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL")) '-- For Company
                    strValue = "All~0|Payment Date~1|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    strValue = "Supplier Order~01|Processor Order~11|Jobworker Order~31|Internal Work Order~36|Vendor PO~41|General Order~46"
                    SetDropDownList(4, "Status", "All~0|In-Progress~01|On Hold~18|Cancel~50|Approved~70|Close~65")
                    SetDropDownList(5, "Order Type", "All~|" & strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    setTextCaption("|||||Search|Search")
                    strSelCriteria = "Party|1043~Production Unit|996~Payment Mode|1037~Currency|6"

                Case "ARTICLE39", "ARTICLE40", "ARTICLE39L", "ARTICLE40L"
                    strRepName = SelectionHeading(strRepID)
                    SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL")) '-- For Company
                    strValue = "All~0|Article Date~1|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    SetDropDownList(4, "Status", "All~0|In-Progress~01|On Hold~18|Ready~20|Approved~70|Cancel~50|Close~65")
                    SetDropDownList(5, "Associate Type", "All~0|Customer~01|Vendor~02")
                    SetDropDownList(6, "Purpose", "All~0|General~G|Development~D")
                    setTextCaption("|||||Search|Search")
                    strSelCriteria = "Customer|208~Buyer|231~Vendor|354~Contact Person|154"
                Case "MRP_14"
                    strRepName = SelectionHeading(strRepID)
                    '-- Period-------------------------------------------------------------
                    strValue = "All~0|MRP Date~1|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '-- MRP Status ----------------------------------------------
                    strValue = "All~99|Open~0|Approved~70|Verified~75|On-Hold~20|Closed~65"
                    SetDropDownList(6, "MRP Status", strValue)

                    '----------------------------------------------------------------------
                    setTextCaption("||||||Search.")

                    strSelCriteria = "Customer|230~Vendor|232" & _
                          "~Buyer|231~Department|10"

                    strSelCriteria &= "~Jobworker|995" & _
                        "~Production Activity|343"

                Case "TaskToDoAdv"  ' Task To Do
                    strRepName = SelectionHeading("TaskToDoAdv")
                    strValue = "All~0|Task Date~1"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Task Category", "All~99|" + GetGenDef("048", "recEnable=1"))
                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Department|10~Task|1056" & IIf(CommonFxn.GetOption("301090023"), "~User|36", "")

                Case "Enq"  ' Enquiry Details
                    strRepName = "Selection Criteria - " & "Enquiry Details"

                    strValue = "All~0|Enquiry Date~1"
                    SetDropDownList(3, "Period", strValue)

                    'strValue = "All~99|Open~00|Closed~50"
                    'SetDropDownList(4, "Status", strValue)

                    strValue = "All~|" & GetGenDef("580", "recEnable=1")
                    SetDropDownList(5, "Mode Of Communication", strValue)
                    '----------------------------------------------------------------------

                    setTextCaption("||||||Search")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    ' Right Side Selection Criteria
                    strSelCriteria = "Customer|230~Department|10~Customer Country|2071~M R|248"

                Case "EnqL"  ' Enquiry Listing
                    strRepName = "Selection Criteria - " & "Enquiry Listing"

                    strValue = "All~0|Enquiry Date~1|FollowUp Date~2|Next FollowUp Date~3"
                    SetDropDownList(3, "Period", strValue)

                    strValue = "All~99|Open~00|Closed~50"
                    SetDropDownList(4, "Status", strValue)

                    strValue = "All~|" & GetGenDef("580", "recEnable=1")
                    SetDropDownList(5, "Mode Of Communication", strValue)

                    strValue = "Any Role~9|Alert (Exceptions - Self)~0" & _
                       "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & " (Exceptions)~1" & _
                           "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & " (Exceptions)~2" & _
                           "|Senior Management (Exceptions)~3"
                    SetDropDownList(6, "Role", strValue)
                    '----------------------------------------------------------------------

                    setTextCaption("||||||Search")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    ' Right Side Selection Criteria
                    strSelCriteria = "Customer|230~Department|10~Customer Country|2071~M R|248"

                Case Else
                    strRepName = "Feature not Implemented yet"
            End Select
        End Sub


        Private Sub SetObjectsMIS()
            Dim strValue, strValue2, strPOTypes As String
            Dim intExporterMode As Int16
            Dim intCustomerMode As Int16

            If Mid(strRepID, 1, 3) <> "MIS" Then Exit Sub
            blnFullSelText = False

            Select Case strRepID
                Case "MIS092"                    ' 092 - Payment Ageing
                    strRepName = "Selection Criteria - Payment Ageing "

                    SetDropDownList(3, "Period", "Payment Due Date")
                    SetDatePicker("|For the Period|to|", "|dd/MM/yyyy|dd/MM/yyyy|", "0110")
                    arrCriteria(2) = CommonFxn.GetFiscalYearPeriod("", 0)
                    arrCriteria(3) = CommonFxn.GetFiscalYearPeriod("", 1)
                    '----------------------------------------------------------------------

                    '-- Report-----------------------------
                    strValue = "All~0|Payment Received~1|Payment Pending~2"
                    SetDropDownList(5, "Payment Type", strValue)
                    '--------------------------------------

                    intDaysSlab = 2

                    '-- RowData1,RowData2,RowData3---------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                       & "|MR~23|LR~25|" _
                       & "|Season~31|Price Term~32|Payment Term~7" _
                       & "|Product Category~36|Product Sub-Category~37|Product~38"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '--------------------------------------


                    setTextCaption("||||")
                    strSelCriteria = "Customer|230" & _
                         "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                         "~Buyer|231~Department|10~Customer Country|2071" & _
                         "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                         "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                         "~Vendor Zone|15" & _
                         "~Product Category|204~Product Sub Category|200~Product|205" & _
                         "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~M R|248~L R|250" & _
                         "~Season|203~Currency|6~Price Term|7"

                    '---------------------------IteMMst-------------------------------------------
                Case "MISItemMst"  ' Style Library 
                    strRepName = "Advance Search - Style Library"

                    strValue = "All~0|Date of Creation~1|Date of Modification~2|Date Discontinued~3|Date of Recontinued~4" _
                        & "|Date Sample Request Recieved~12|Date PO Recieved~22|Date of Shipment~42"
                    SetDropDownList(3, "Period", strValue)

                    strValue = "All~0|Approved~1|Not Approved~2|Discontinued~3|Recontinued~4" _
                        & "|Sample Request Recieved~11|Sample in Development~12|Sample Rejected~15|PO Recieved~21|In Production~22|Shipped~41"
                    SetDropDownList(4, "Status", strValue)
                    SetDropDownList(9, "Visibility", "All~9|Public~2|Private~1|Hidden~0")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No|Artwork Available|Sample Available")    'Set For Sr.No, Artworkavlble, Sampleavlble

                    '-- RowData1,RowData2,RowData3---------
                    strValue = "Product Category~36|Product Sub-Category~37|Product~38|Customer~1|Vendor~11"
                    '' & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54|Quota Category~55"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    strSelCriteria = "Customer|230~Vendor|232~Product Category|204~Product Sub Category|200~Product|205~Collection|954"
                    '' "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237~Quota Category|238"
                    '& "~Size Group|257" _
                    '& "~Composition|237" & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) > 0, "|H", "") & "" _
                    '& "~Quota Category|238"

                    '----------------------------------------------------------------------
                    '---------------------------Agent Commission Note-------------------------------------------
                Case "MISACNL01"
                    strRepName = "Advance Search - Agent Commission Note "

                    strValue = "All~0" _
                        & "|PO Date~1|Date of Invoice~2|Date of Document Received~13|Ex-factory Date~14" _
                        & "|AWB/BL Date~25|ETD~21|ETA~22|Sailed Out~23|In-store~24" _
                        & "|FCR Date~32|Payment Due Date~33|Document Sent Date~34|Document Receiving Date~35|Payment Date~36" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)


                    strValue = "Details~0|Summary~1"

                    SetDropDownList(6, "Action", strValue)

                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233~Vendor Country|2072~Vendor Zone|15" & _
                        "~Currency|6~Agent|1040"

                    '----------------------------------------------------------------------

                    '---------------------------Commission Note For Customer T Merchandizer-------------------------------------------
                Case "MISCCL01"
                    strRepName = "Advance Search - Commission Note For Customer"

                    strValue = "All~0|Debit Note Date~1|Debit Note Due Date~2" _
                        & "|Date of Invoice~11|Date of Good Received~12|Date of Document Received~13|Ex-factory Date~14" _
                        & "|AWB/BL Date~25|ETD~21|ETA~22|Sailed Out~23|In-store~24" _
                        & "|FCR Date~32|Payment Due Date~33|Document Sent Date~34|Document Receiving Date~35|Payment Date~36" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(5, "Status", "Open~0|On Hold~20|Closed~65|Cancelled~50|All~99")

                    strValue = "All~0|Payment Not Received~1|Part Payment Received~2|Short Payment Received~3|Full Payment Received~9"
                    If Val(CommonFxn.GetValidationValue(51)) > 0 Then strValue &= "|Claims Settled~7"
                    SetDropDownList(6, "Action", strValue)

                    setTextCaption("||||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233~Vendor Country|2072~Vendor Zone|15" & _
                        "~Currency|6"
                    setChktCaption("Sr.No")

                    '----------------------------------------------------------------------

                    '----------Associate Count Added By Amit Tiwari On 11-Nov-2014---------
                Case "MISASS0"
                    strRepName = SelectionHeading("MISASS0")

                    strValue = "All~0|Date of Creation~1|Date of Modification~2"

                    SetDropDownList(3, "Period", strValue)

                    strValue = "All~0|Approved~1|Not Approved~2"

                    SetDropDownList(4, "Status", strValue)

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    '-- RowData1, RowData2 ---------

                    strValue = "Customer~1|Vendor~11|Supplier~31|Processor~16|Jobworker~36"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", strValue)
                    'SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Jobworker|995" & _
                        "~Supplier|994" & _
                        "~Processor|993"

                    '----------------------------------------------------------------------

                    ' Vendor Quotation Listing
                Case "MIS_VenQuot"
                    strRepName = "Vendor Quotation Listing"

                    strValue = "All~0|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    'SetDropDownList(5, "Status", "Open~0|Approved~70|Cancel~50|All~99")
                    '----------------------------------------------------------------------

                    strValue = "All~0|Quotation No.~11|Enquiry No.~21|Item~31"
                    SetDropDownList(9, "Search", strValue)
                    setTextCaption("|||||Search|")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    '----------------------------------------------------------------------
                    ''----------------------------------------------------------------------
                    strSelCriteria = "Vendor|232"

                    '---------Production Unit Output Report Added By Amit Tiwari On 27-Nov-2014--------
                Case "MISPUList"
                    strRepName = SelectionHeading("MISPUList")

                    strValue = "All~0|JWO Date~1|Delivery Date~2|Date Modified~3|Date Of Creation~4"

                    SetDropDownList(3, "Period", strValue)

                    strValue = "All~0|In-Process~00|Ready~20|Closed~65|Cancel~50"

                    SetDropDownList(4, "Status", strValue)
                    SetDropDownList(5, "Fiscal Year", "All~|" & GetFiscalYear())

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    '-- RowData1, RowData2 ---------

                    strValue = "Jobworker~1|Production Activity~11"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", strValue)
                    'SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    strSelCriteria = "Jobworker|995" & _
                        "~Production Activity|343"

                    '----------------------------------------------------------------------


                    '--------- Customer, Supplier And Material Wise Purchase Requirement Added By Amit Tiwari On 05-DEC-2014--------
                Case "MISCSMWisePurReq"
                    strRepName = SelectionHeading("MISCSMWisePurReq")

                    strValue = "All~0|Date Modified~3|Date Of Creation~4"

                    SetDropDownList(3, "Period", strValue)

                    strValue = "All~0|In-Process~00|Ready~20|Closed~65|Cancel~50|Approved~70"

                    SetDropDownList(4, "Status", strValue)
                    SetDropDownList(5, "Fiscal Year", "All~|" & GetFiscalYear())

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    '-- RowData1, RowData2, RowData3 ---------

                    strValue = "Customer~1|Supplier~11|Material~21"
                    SetDropDownList(12, "Row Data 1", "None~0|" & strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "Material~21")

                    blnSelectMaterialViaAJAX = True
                    strSelCriteria = "Customer|230" & _
                        "~Supplier|994" & _
                        "~Material Type|1001~Category|789" & _
                        "~Customer Country|2071" & _
                        "~Supplier Country|2072"
                    '----------------------------------------------------------------------

                    '--------- Purchase Rate Comparison Report Added By Amit Tiwari On 10-DEC-2014--------
                Case "MISPurRateComparison"
                    strRepName = SelectionHeading("MISPurRateComparison")

                    SetDropDownList(3, "Columns", "Monthly~1|Yearly~11")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    SetDropDownList(5, "Type", "Select~0|Finish Goods~1|Raw Material~2")
                    setChktCaption("Sr.No")    'Set For Sr.No

                    '-- RowData1, RowData2, RowData3 ---------

                    strValue = "None~0"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", strValue)
                    'SetDropDownList(14, "Row Data 3", "Material~21")

                    'blnSelectItemViaAJAX = True
                    'blnSelectMaterialViaAJAX = True
                    strSelCriteria = "Vendor|232" & _
                        "~Supplier|994" & _
                        "~Material Type|1001~Category|789" & _
                        "~Vendor Country|2071" & _
                        "~Supplier Country|2072" & _
                        "~Product Category|204" & _
                        "~Product Sub-Category|200" & _
                        "~Product|205"

                    '----------------------------------------------------------------------


                Case "MIS016"                    ' MIS016 - Vendor (Sample Request) Quotation Analysis
                    strRepName = "Selection Criteria - Vendor" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Quotation Analysis"

                    strValue = "All~0|Request Date~1|Original Request Date~2|Required By Date~3|Vendor's Target Date~4|T & A End Date~5" _
                       & "|Approved~81|Archieved~82" _
                       & "|Any Activity due for~30|Any Activity done~50|Date of Cancellation~60|Date of Recontinued~61" _
                       & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Status", "Open~0|Archieve~2|Approve~3|Cancel~4|All~9")
                    '' SetDropDownList(5, "Comments", "All~0|Have comments unread~1|Have comments~2")
                    '' SetDropDownList(6, "Sample Milestones", "None~|" + GetTnaActivity("047"))
                    SetDropDownList(8, "Sample Type", "All~|" + GetGenDef("338", "recEnable=1"))

                    '' setTextCaption("||||||Search|Item Ref.")
                    strValue = "||||||Search|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~21")) _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17"))
                    setTextCaption(strValue)

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973"
                    setChktCaption("Sr.No")    'Set For Sr.No

                    '----------------------------------------------------------------------

                    '----------------------------------------------------------------------
                Case "MIS017"                    ' MIS017 - Sample Request Statistical Analysis
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Statistical Analysis"

                    '-- Set Date Time Picker ----------------------------------------------
                    SetDatePicker("Activity Period|For the Period|to|To", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -3, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, 0, intDtFormat)
                    End If
                    If Trim(arrCriteria(1)) = "" Then
                        arrCriteria(1) = CommonFxn.DateCheck.SetADate(1, 0, intDtFormat)
                        arrCriteria(4) = CommonFxn.DateCheck.SetADate(9, 1, intDtFormat)
                    End If
                    '----------------------------------------------------------------------

                    '-- Set Drop Down -----------------------------------------------------
                    strValue = "All~0|Request Date~1|Original Request Date~2|Required By Date~3|Vendor's Target Date~4|T & A End Date~5" _
                       & "|Approved~81|Archieved~82" _
                       & "|Any Activity due for~30|Any Activity done~50|Date of Cancellation~60|Date of Recontinued~61" _
                       & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(5, "Planning", "None~0|Monthly~1|Weekly~3")
                    SetDropDownList(6, "Activity", "None~|" + GetTnaActivity("047"))

                    strValue = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")
                    strValue = "Open~0|Archieve~2|Approve~3|Cancel~4|Price Okay, but No " & strValue & "~12|" & strValue & " Received~14|Season Changed~18|All~9"
                    SetDropDownList(8, "SR Status", strValue)
                    '----------------------------------------------------------------------

                    '-- RowData1, RowData2, RowData3 --------------------------------------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6" & _
                        "|Vendor~11|Vendor Zone~16" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|MR~23" & _
                        "|Season~31|Season + Part~30" & _
                        "|Product Category~36|Product Sub-Category~37|Product~38" & _
                        "|Brand~46|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~47" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~48" & _
                        "|Base Material Category~51|Base Material~52"

                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    strValue = "None~0|Department~2|Buyer~3|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|MR~23|Product Category~36"
                    SetDropDownList(18, "Column Data", strValue)
                    '----------------------------------------------------------------------

                    '-- Selection Criteria ------------------------------------------------
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233|H~Vendor Country|226~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251|H" & _
                        "~Season|203~Currency|6|H~Price Term|7|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~PO Season|203~Season + Part|905~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                        "~Base Material Category|215~Base Material|900" & _
                        "~Activity|335|H~Responsibility|36|H"
                    '----------------------------------------------------------------------

                Case "MIS018"           ' MIS018 - Product Development Activity Ageing
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Activity Ageing"

                    '-- Set Drop Down -----------------------------------------------------
                    SetDropDownList(2, "Activity Status", "All~0|Done~1|Pending~2")
                    strValue = "All~0|Request Date~1|Original Request Date~2|Required By Date~3|Vendor's Target Date~4|T & A End Date~5" _
                        & "|Order Projection~41|Shipment Projection~42|Approved~81|Archieved~82" _
                        & "|Date of Cancellation~60|Date of Recontinued~61" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    strValue2 = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")
                    strValue = "Open~0|Archieve~2|Approve~3|Cancel~4|Total " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & "~7"
                    If CommonFxn.GetOption("301004000") Then strValue &= "|" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Pending to Allocate~49"
                    strValue &= "|Price Okay, but No " & strValue2 & "~12|" & strValue2 & " Received~14" _
                        & "|Have Active " & strValue2 & "~16" _
                        & "|Season Changed~18|All~9"
                    SetDropDownList(4, "Status", strValue)
                    SetDropDownList(5, "Count Type", "SMS~0|Item~1")
                    SetDropDownList(6, "Criteria", "On Target Date or Approval Date~0|On Submission Date~1|On Approval Date, only if Submitted~2")
                    intDaysSlab = 1
                    '----------------------------------------------------------------------

                    '-- Set Date Time Picker ----------------------------------------------
                    SetDatePicker("|For the Period|To", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    '----------------------------------------------------------------------

                    '-- RowData1, RowData2, RowData3 --------------------------------------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6" & _
                       "|Vendor~11|Vendor Zone~16" & _
                       "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|MR~23" & _
                       "|Season~31|Season + Part~30" & _
                       "|Product Category~36|Product Sub-Category~37|Product~38" & _
                       "|Brand~46|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~47" & _
                       "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~48" & _
                       "|Base Material Category~51|Base Material~52|Activity~81|Responsibility~29"

                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    SetDropDownList(18, "Column Data", "None~0|" & strValue)

                    setChktCaption("Percentage|Total")
                    '----------------------------------------------------------------------

                    '-- Selection Criteria ------------------------------------------------
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~PO Season|203~Season + Part|905~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                        "~Base Material Category|215~Base Material|900" & _
                        "~Activity|335~Responsibility|36"
                    '----------------------------------------------------------------------                

                Case "MIS018N"           ' MIS018N - Product Development Pending to Process
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Pending to Process"
                    '-- Set Drop Down -----------------------------------------------------
                    strValue = "All~0|Request Date~1|Original Request Date~2|Required By Date~3|Vendor's Target Date~4|T & A End Date~5" _
                        & "|Order Projection~41|Shipment Projection~42|Approved~81|Archieved~82" _
                        & "|Date of Cancellation~60|Date of Recontinued~61" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    'strValue2 = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")
                    'strValue = "Open~0|Archieve~2|Approve~3|Cancel~4|Total " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & "~7"
                    'If CommonFxn.GetOption("301004000") Then strValue &= "|" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Pending to Allocate~49"
                    'strValue &= "|Price Okay, but No " & strValue2 & "~12|" & strValue2 & " Received~14" _
                    '    & "|Have Active " & strValue2 & "~16" _
                    '    & "|Season Changed~18|All~9"
                    'SetDropDownList(4, "Status", strValue)
                    SetDropDownList(5, "Count Type", "SMS~0|Item~1")
                    '----------------------------------------------------------------------

                    '-- Set Date Time Picker ----------------------------------------------
                    SetDatePicker("|For the Period|To", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    '----------------------------------------------------------------------

                    strValue = "" : strValue2 = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02")
                    strValue &= CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Pending to Allocate"
                    strValue &= "|" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - TnA Not Generated"
                    strValue &= "|Price Okay, but No " & strValue2 & "|" & strValue2 & " Received, But Overdue"
                    strValue &= "|" & strValue2 & " pending to receive"
                    setChktCaption(strValue)

                    '-- RowData1, RowData2, RowData3 --------------------------------------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6" & _
                       "|Vendor~11|Vendor Zone~16" & _
                       "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|MR~23" & _
                       "|Season~31|Season + Part~30" & _
                       "|Product Category~36|Product Sub-Category~37|Product~38" & _
                       "|Brand~46|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~47" & _
                       "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~48" & _
                       "|Base Material Category~51|Base Material~52"  '|Activity~81|Responsibility~29

                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    SetDropDownList(18, "Column Data", "None~0|" & strValue)
                    strActivityGenID = "047"
                    '----------------------------------------------------------------------

                    '-- Selection Criteria ------------------------------------------------
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~PO Season|203~Season + Part|905~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                        "~Base Material Category|215~Base Material|900" & _
                        "~Activity|335|H~Responsibility|36|H"

                    '----------------------------------------------------------------------

                Case "MIS019"           ' MIS019 - Product Development Rejection Count
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Rejection Count"

                    '-- Set Drop Down -----------------------------------------------------
                    SetDropDownList(2, "Activity Status", "All~0|Done~1|Pending~2")
                    strValue = "All~0|Request Date~1|Original Request Date~2|Required By Date~3|Vendor's Target Date~4|T & A End Date~5" _
                        & "|Order Projection~41|Shipment Projection~42|Approved~81|Archieved~82" _
                        & "|Date of Cancellation~60|Date of Recontinued~61" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)

                    strValue2 = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")
                    strValue = "Open~0|Archieve~2|Approve~3|Cancel~4|Total " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & "~7"
                    If CommonFxn.GetOption("301004000") Then strValue &= "|" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Pending to Allocate~49"
                    strValue &= "|Price Okay, but No " & strValue2 & "~12|" & strValue2 & " Received~14" _
                        & "|Have Active " & strValue2 & "~16" _
                        & "|Season Changed~18|All~9"
                    SetDropDownList(4, "Status", strValue)
                    SetDropDownList(5, "Count Type", "SMS~0|Item~1")
                    '----------------------------------------------------------------------

                    '-- Set Date Time Picker ----------------------------------------------
                    SetDatePicker("|For the Period|To", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    '----------------------------------------------------------------------

                    '-- RowData1, RowData2, RowData3 --------------------------------------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6" & _
                       "|Vendor~11|Vendor Zone~16" & _
                       "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|MR~23" & _
                       "|Season~31|Season + Part~30" & _
                       "|Product Category~36|Product Sub-Category~37|Product~38" & _
                       "|Brand~46|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~47" & _
                       "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~48" & _
                       "|Base Material Category~51|Base Material~52|Activity~81|Responsibility~29"

                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    setChktCaption("Submit Count|Rejection Count|No. Of Time Rejection|Pass Count")
                    '----------------------------------------------------------------------

                    '-- Selection Criteria ------------------------------------------------
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|227" & _
                         "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15" & _
                         "~Product Category|204~Product Sub Category|200~Product|205" & _
                         "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                         "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                         "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                         "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                         "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                         "~Season|203~Currency|6~Price Term|7" & _
                         "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                         "~PO Season|203~Season + Part|905~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                         "~Base Material Category|215~Base Material|900" & _
                         "~Activity|335~Responsibility|36"
                    '----------------------------------------------------------------------

                Case "MIS020"                    ' MIS020 - Sample Request Hit Rate
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Hit Rate"

                    '-- Set Date Time Picker ----------------------------------------------
                    SetDatePicker("|For the Period|To", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    '----------------------------------------------------------------------

                    '-- Set Drop Down -----------------------------------------------------
                    strValue = "All~0|Request Date~1|Original Request Date~2|Required By Date~3|Vendor's Target Date~4|T & A End Date~5" _
                       & "|Approved~81|Archieved~82" _
                       & "|Any Activity due for~30|Any Activity done~50|Date of Cancellation~60|Date of Recontinued~61" _
                       & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    strValue = "Style in PO~0|No. Of PO~1" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~6" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~7"
                    SetDropDownList(5, "Cell Data", strValue)
                    '----------------------------------------------------------------------

                    '-- RowData1, RowData2, RowData3 --------------------------------------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6" & _
                        "|Vendor~11|Vendor Zone~16" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|MR~23" & _
                        "|Season~31|Season + Part~30" & _
                        "|Product Category~36|Product Sub-Category~37|Product~38" & _
                        "|Brand~46|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~47" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~48" & _
                        "|Base Material Category~51|Base Material~52"

                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    strValue = "None~0|Department~2|Buyer~3|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|MR~23" & _
                        "|Season~31|Season + Part~30|Product Category~36"
                    SetDropDownList(18, "Column Data", strValue)
                    '----------------------------------------------------------------------

                    '-- Selection Criteria ------------------------------------------------
                    strSelCriteria = "Customer|230~Vendor|232~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233|H~Vendor Country|226~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251|H" & _
                        "~Season|203~Currency|6|H~Price Term|7|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~PO Season|203~Season + Part|905~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                        "~Base Material Category|215~Base Material|900" & _
                        "~Activity|335|H~Responsibility|36|H"
                    '----------------------------------------------------------------------

                Case "MIS021"                    ' 021 - Sampling Periodic Comparison
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Periodic Comparison"

                    '----------------------------------------------------------------------
                    '-- Report-----------------------------
                    strValue = "Sample Received~1|Pending Samples~2|Activity Done~3|Sample Rejected~4"
                    SetDropDownList(0, "Report", strValue)
                    '--------------------------------------

                    '-- Period-----------------------------
                    strValue = "" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~21") & "~1|Original Request Date~2|" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~22") & "~3|Vendor's Target Date~4|T & A End Date~5"
                    SetDropDownList(3, "Period", strValue)
                    '--------------------------------------

                    '-- Columns----------------------------
                    SetDropDownList(4, "Columns", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3")
                    '--------------------------------------

                    '-- Mile Stone Activity----------------
                    SetDropDownList(5, "Sample Milestone", "" + GetTnaActivity("047", "", "numVal2 = 1"))
                    '--------------------------------------

                    '-- Count/Cost-------------------------
                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2" & _
                        "|Count ~11"
                    SetDropDownList(9, "Cell Data", strValue)
                    '--------------------------------------
                    '-- RowData1,RowData2,RowData3---------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '--------------------------------------

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & _
                            "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                            "~Season|203~Currency|6~Price Term|7"
                    '----------------------------------------------------------------------

                Case "MIS022"                    ' 022 - Sampling Through Put
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Throughput"

                    '----------------------------------------------------------------------
                    strValue = "" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~21") & "~1" _
                       & "|Original Request Date~2|" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~22") & "~3" _
                       & "|Vendor's Target Date~4|T & A End Date~5"
                    SetDropDownList(3, "Period", "" & strValue)
                    SetDropDownList(4, "Sample Milestone", "" + GetTnaActivity("047", "", "numVal2 = 1"))
                    strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                        "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                        "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                        "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                        "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    SetDropDownList(8, "Precision", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2"
                    SetDropDownList(9, "Cell Data", strValue)

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & _
                            "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                            "~Season|203~Currency|6~Price Term|7"
                    '----------------------------------------------------------------------
                Case "MIS028"         ' 028 - Sampling Alert Summary
                    strRepName = "Selection Criteria -" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Alert Summary"

                    strValue = "" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~21") & "~1|Original Request Date~2|" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~22") & "~3|Vendor's Target Date~4|T & A End Date~5"
                    SetDropDownList(3, "Period", strValue)

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    SetDatePicker("|Due till", "|dd/MM/yyyy")

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7"

                    '----------------------------------------------------------------------
                Case "MIS022C"                    ' MIS022C - Commission Statement - MIS
                    strRepName = "Selection Criteria - Commission Statement"
                    SetDropDownList(3, "Period", "ALL~0|Commission Note Date~19|Date of Invoice~1|AWB Date~11|Sailed-out Date~12|FCR Date~21|Payment Due Date~22|Document Sent Date~23|Document Receiving Date~24|Payment Date~25")
                    SetDropDownList(4, "Payment Status", "Commission Note Pending~18|Commission Note Raised~19|Payment Not Received~0|FCR Not Defined~1|Docs Not Sent~2|Docs not Received~3|ALL~99")
                    '----------------------------------------------------------------------

                    strValue = "Customer~1|Customer Department*~2|Buyer*~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact*~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "*~21" _
                        & "|MR*~23|LR~25" _
                        & "|Season*~31|Price Term~32|Payment Term*~33" _
                        & "|Product Category*~36|Product Sub-Category*~37|Product*~38" _
                        & "|PO Level*~57"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------

                    setTextCaption("||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232~PO Category|788~LR|245~Currency|6~PO Level|778"

                    '----------------------------------------------------------------------
                Case "MIS023C"                    ' MIS023C - Commission Statement - Po Wise
                    strRepName = "Selection Criteria - PO Wise Commission Statement"
                    SetDropDownList(3, "Period", "AWB Date~11|Sailed-out Date~12|FCR Date~21|Date of Invoice~1|Document Sent Date~23|Document Receiving Date~24")
                    SetDropDownList(8, "Debit Party", "Customer~0|Vendor~1|All~9")
                    '----------------------------------------------------------------------

                    strValue = "Customer~1|Customer Group~78|Customer Department*~2|Buyer*~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Group~79|Vendor Contact*~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "*~21" _
                        & "|MR*~23|LR~25" _
                        & "|Season*~31|Price Term~32|Payment Term*~33" _
                        & "|Product Category*~36|Product Sub-Category*~37|Product*~38" _
                        & "|PO Level*~57"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------

                    setTextCaption("||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Vendor|232~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~PO Category|788~LR|245~Currency|6~PO Level|778~Project Name|799"
                    '    strValue 

                Case "MIS024C"                    ' MIS024C - Commission Fund Flow - Periodic Comparison
                    strRepName = "Selection Criteria - Commission Periodic Comparison"
                    strPOTypes = "900011"
                    intExporterMode = CommonFxn.ExporterMode()
                    strValue = GetPOTypes(strPOTypes)

                    If Trim(strValue) <> "" Then SetDropDownList(1, "PO Types", strValue)

                    SetDropDownList(3, "Columns", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    '----------------------------------------------------------------------
                    SetDropDownList(4, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2"
                    SetDropDownList(5, "Cell Data", strValue)
                    '----------------------------------------------------------------------
                    setChktCaption(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~36")) & " Commission %age|Vendor Commission %age|" & _
                                   "Include [Others] when Top N is defined")

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "~39|Item Repeat Status~40" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(17, "Report", "Summary~0|Detailed~7")

                    '----------------------------------------------------------------------

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    '----------------------------------------------------------------------
                    setTextCaption("|||||||Top N", "|||||||N")
                    '===============Added by vinay rai for Divine=============================
                Case "MIS026C"                    ' MIS026C - Commission Receipt Periodic comparison
                    strRepName = "Selection Criteria - Commission Receipt Periodic comparison"
                    strPOTypes = "900011"
                    intExporterMode = CommonFxn.ExporterMode()
                    strValue = GetPOTypes(strPOTypes)

                    If Trim(strValue) <> "" Then SetDropDownList(1, "PO Types", strValue)

                    SetDropDownList(3, "Columns", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    '----------------------------------------------------------------------
                    SetDropDownList(4, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2"
                    SetDropDownList(5, "Cell Data", strValue)
                    '----------------------------------------------------------------------
                    Dim blnAgentCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~95")) > 0
                    setChktCaption("%age|Variance|Include [Others] when Top N is defined")
                    'IIf(blnAgentCommission, "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~54")) & " Commission %age", "") & _

                    strValue = "Customer~1|Customer Department~2|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Shipment Terms~34" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Order Type~56|PO Level~57|Customer Group~78|Vendor Group~79"
                    SetDropDownList(12, "Row Data", strValue)
                    'SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    'SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(17, "Report", "Summary~0|Detailed~7")
                    If blnAgentCommission Then
                        SetDropDownList(18, "Commission Type", "All~0|Invoice Commission~1" & _
                                "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~54")) & " Commission~2")
                    End If

                    '----------------------------------------------------------------------

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Department|10~Customer Country|2071" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Shipment Term|220" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240"
                    '----------------------------------------------------------------------
                    setTextCaption("|||||||Top N", "|||||||N")

                Case "MIS025C"                    ' MIS025C - Commission Fund Flow - Periodic Projection for Divine
                    strRepName = "Selection Criteria - Commission Periodic Projection"
                    strPOTypes = "900011"
                    intExporterMode = CommonFxn.ExporterMode()
                    strValue = GetPOTypes(strPOTypes)

                    If Trim(strValue) <> "" Then SetDropDownList(1, "PO Types", strValue)

                    SetDropDownList(3, "Period", "Order Booking Date - Receipt Period~1|Delivery Date~2" & IIf(CommonFxn.GetValidationValue(107) > 0, "|Commission Date~3", ""))

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    SetDropDownList(2, "Columns", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3")

                    '----------------------------------------------------------------------
                    SetDropDownList(4, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2"
                    SetDropDownList(5, "Cell Data", strValue)
                    '----------------------------------------------------------------------
                    Dim blnAgentCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~95")) > 0
                    setChktCaption(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~36")) & " Commission %age|Vendor Commission %age|%age|Variance" & _
                                   IIf(blnAgentCommission, "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~54")) & " Commission %age", "") & _
                                   "|Include [Others] when Top N is defined")

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "~39|Item Repeat Status~40" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58|Customer Group~78|Vendor Group~79"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(17, "Report", "Summary~0|Summary (With Commission Type Breakup)~1|Detailed~7")

                    '----------------------------------------------------------------------

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799~Factory|960"
                    '----------------------------------------------------------------------
                    setTextCaption("|||||||Top N", "|||||||N")
                Case "MIS085"                    ' MIS085 - Customer PO Columnar - MIS
                    ' intExporterMode = CommonFxn.ExporterMode()
                    strCaptionConfigPrefix = "76~21~"
                    strRepName = "Selection Criteria - Customer Order Status - Columnar"

                    strValue = "Total Business (Shipped + Balance to Ship)~0|Open Orders (Open or On Hold, which are balance to ship)~11" & _
                        "|Orders actually Shipped~65|Orders Cancelled~50|Short Shipped~80|Order Booking~75"
                    SetDropDownList(0, "Report", strValue)

                    SetDropDownList(3, "Period", "Shippment Target~0|Order Booking~1")

                    strValue = "Order Receipt Date~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~16")) & " Date~2" _
                        & "|Order Entry Date~99"
                    SetDropDownList(4, "Order Booking", strValue)

                    strValue = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17"

                    SetDropDownList(5, "Shipment Target", strValue)

                    strValue = "Vessel Sailed-out~0|Invoice Loaded (BL/AWB defined)~1" _
                        & "|Invoice Ready~2|Invoice Made (Ex-factory Date)~3" _
                        & "|Invoice Made (Goods Receiving Date)~4" _
                        & "|Invoice Made (Documents Receiving Date)~5"
                    SetDropDownList(6, "Shipped Date", strValue)

                    '========================added by vijay 2015-07-07===========
                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                       "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2" & _
                       "|Default Currency~3"
                    SetDropDownList(9, "Cell Data", strValue)
                    '========================added by vijay 2015-07-07===========

                    strValue = "Customer~1|Customer Group~78|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Group~79|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------

                    strValue = "Customer Country~6|Vendor Zone~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(18, "Column Data", strValue)
                    '----------------------------------------------------------------------

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    'arrCriteria(2) = CommonFxn.GetFiscalYearPeriod("", 0)
                    'arrCriteria(3) = CommonFxn.GetFiscalYearPeriod("", 1)

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    '----------------------------------------------------------------------

                Case "MIS217"    ' PO Tracking Advanced
                    '-- Set Default Values ------------------------------------------------
                    strPOTypes = "900011"
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " Tracking (Advance)"
                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") OrElse Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
                    '----------------------------------------------------------------------

                    '-- PO Type & Format Types -------------------------------------------- 
                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)

                    strValue = GetMISFormatTypes()
                    If Trim(strValue) <> "" Then SetDropDownList(18, "Format Types", strValue)
                    '----------------------------------------------------------------------

                    '-- Action ------------------------------------------------------------
                    strValue = "All~0"
                    If CommonFxn.GetOption("301014000") Then strValue &= "|POs Pending to Allocate~49"
                    strValue &= "|POs Not Confirmed~44|T & A not made (Any PO)~41|T & A not made by me~42|Less Shipment Days Allowed~80" _
                        & "|PI Not Sent~81|PI Sent~82|LC not Received~86|LC Received~87|PI Sent, but LC not Received~85" _
                        & "|T & A needs Revision. i.e., Activity is planned beyond End Date~36" _
                        & "|PO needs Extension. i.e., Activity is planned beyond Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " Date~37" _
                        & "|POs having Material missing~46|POs having Less Material defined~47" _
                        & "|Cannot Generate TnA~90" _
                        & "|Cannot Generate TnA as Team is missing~91" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & " is missing~92" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & " is missing~93" _
                        & "|Cannot Generate TnA as Production Route is missing~94" _
                        & "|Cannot Generate TnA as Bill of Material is missing though required~95" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56"
                    If Val(strPOTypes) = 900012 Then
                        ' strValue &= "|Goods not received~81|Goods received, but QC pending~82|Goods received and QC done~83"
                    Else
                        strValue &= "|Intial Consolidation not done~78" _
                            & "|Invoice not made~61|Invoice not made though pending to Ship~60" _
                            & "|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                            & "|Invoice Ready, but not Loaded~66" _
                            & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    End If
                    SetDropDownList(2, "Action", strValue)
                    strActivityGenID = "045"
                    '----------------------------------------------------------------------

                    '-- Period ------------------------------------------------------------
                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Sent Date~82|LC Receipt Date~87" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7|T & A Generation Date~9" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------

                    '-- PO Type -----------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    '----------------------------------------------------------------------

                    '-- Status ------------------------------------------------------------
                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~97|All~99"
                    SetDropDownList(5, "Status", strValue)

                    If Val(strPOTypes) = 900012 Then
                        ' strValue = "All~0|Not Received~1|Receiving Started~2|Balance to Receive~4|Part Received~3|Short Received~7|Completely Received~9"
                        ' SetDropDownList(6, "Receipt Status", strValue)
                    Else
                        strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                        SetDropDownList(6, "Ship Status", strValue)
                    End If
                    '----------------------------------------------------------------------

                    '-- PO Level, Color Code, TnA Target, Item & Visibility ---------------
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(10, "TnA Target", "Target Date~0|Plan Date~1|Plan Date or Target Date")
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~3")
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    '----------------------------------------------------------------------

                    '-- Search, Sr. NO. ---------------------------------------------------
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14|Packing~24")
                    setTextCaption("|||||Search")
                    ' setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    '-- Set Date ----------------------------------------------------------
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    '----------------------------------------------------------------------

                    '-- Selection Criteria ------------------------------------------------
                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|227|H" & _
                            "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15"
                    Else
                        intExporterMode = CommonFxn.ExporterMode()
                        strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|227" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""
                    End If

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|328~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H~Season + Part|905"
                    '----------------------------------------------------------------------

                Case "MIS217ITEM"   ' PO Tracking Statement(Item Wise)
                    strPOTypes = "900011"
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " Tracking Statement(Item Wise)"
                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0"
                    If CommonFxn.GetOption("301014000") Then strValue &= "|POs Pending to Allocate~49"
                    strValue &= "|POs Not Confirmed~44|T & A not made (Any PO)~41|T & A not made by me~42|Less Shipment Days Allowed~80" _
                        & "|PI Not Sent~81|PI Sent~82|LC not Received~86|LC Received~87|PI Sent, but LC not Received~85" _
                        & "|T & A needs Revision. i.e., Activity is planned beyond End Date~36" _
                        & "|PO needs Extension. i.e., Activity is planned beyond Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " Date~37" _
                        & "|POs having Material missing~46|POs having Less Material defined~47" _
                        & "|Cannot Generate TnA~90" _
                        & "|Cannot Generate TnA as Team is missing~91" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & " is missing~92" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & " is missing~93" _
                        & "|Cannot Generate TnA as Production Route is missing~94" _
                        & "|Cannot Generate TnA as Bill of Material is missing though required~95" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56"
                    If Val(strPOTypes) = 900012 Then
                        ' strValue &= "|Goods not received~81|Goods received, but QC pending~82|Goods received and QC done~83"
                    Else
                        strValue &= "|Intial Consolidation not done~78" _
                            & "|Invoice not made~61|Invoice not made though pending to Ship~60" _
                            & "|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                            & "|Invoice Ready, but not Loaded~66" _
                            & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    End If
                    SetDropDownList(2, "Action", strValue)
                    strActivityGenID = "045"
                    '----------------------------------------------------------------------

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Sent Date~82|LC Receipt Date~87" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7|T & A Generation Date~9" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    '----------------------------------------------------------------------

                    strValue = "Open POs (As Well items)~0|Open Only (POs as well as Item)~11|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~97|All~99"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------

                    If Val(strPOTypes) = 900012 Then
                        ' strValue = "All~0|Not Received~1|Receiving Started~2|Balance to Receive~4|Part Received~3|Short Received~7|Completely Received~9"
                        ' SetDropDownList(6, "Receipt Status", strValue)
                    Else
                        strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                        SetDropDownList(6, "Ship Status", strValue)
                    End If
                    '----------------------------------------------------------------------

                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(10, "TnA Target", "Target Date~0|Plan Date~1|Plan Date or Target Date")
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~3")
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    '----------------------------------------------------------------------
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14|Packing~24")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|227|H" & _
                            "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15"
                    Else
                        intExporterMode = CommonFxn.ExporterMode()
                        strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|227" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""
                    End If
                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|328~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H~Season + Part|905"
                    '----------------------------------------------------------------------

                Case "MIS065"    ' PO Tracking Advanced New -- Addedd By Niraj
                    '-- Set Default Values ------------------------------------------------
                    strPOTypes = "900011"
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " Tracking (Advance)"
                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") OrElse Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
                    '----------------------------------------------------------------------

                    '-- PO Type & Format Types -------------------------------------------- 
                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)

                    'strValue = GetMISFormatTypes()
                    'If Trim(strValue) <> "" Then SetDropDownList(18, "Format Types", strValue)
                    '----------------------------------------------------------------------

                    '-- Action ------------------------------------------------------------
                    strValue = "All~0"
                    If CommonFxn.GetOption("301014000") Then strValue &= "|POs Pending to Allocate~49"
                    strValue &= "|POs Not Confirmed~44|T & A not made (Any PO)~41|T & A not made by me~42|Less Shipment Days Allowed~80" _
                        & "|PI Not Sent~81|PI Sent~82|LC not Received~86|LC Received~87|PI Sent, but LC not Received~85" _
                        & "|T & A needs Revision. i.e., Activity is planned beyond End Date~36" _
                        & "|PO needs Extension. i.e., Activity is planned beyond Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & " Date~37" _
                        & "|POs having Material missing~46|POs having Less Material defined~47" _
                        & "|Cannot Generate TnA~90" _
                        & "|Cannot Generate TnA as Team is missing~91" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & " is missing~92" _
                        & "|Cannot Generate TnA as " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & " is missing~93" _
                        & "|Cannot Generate TnA as Production Route is missing~94" _
                        & "|Cannot Generate TnA as Bill of Material is missing though required~95" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56"
                    If Val(strPOTypes) = 900012 Then
                        ' strValue &= "|Goods not received~81|Goods received, but QC pending~82|Goods received and QC done~83"
                    Else
                        strValue &= "|Intial Consolidation not done~78" _
                            & "|Invoice not made~61|Invoice not made though pending to Ship~60" _
                            & "|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                            & "|Invoice Ready, but not Loaded~66" _
                            & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    End If
                    SetDropDownList(2, "Action", strValue)
                    strActivityGenID = "045"
                    '----------------------------------------------------------------------

                    '-- Period ------------------------------------------------------------
                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Sent Date~82|LC Receipt Date~87" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7|T & A Generation Date~9" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------

                    '-- PO Type -----------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    '----------------------------------------------------------------------

                    '-- Status ------------------------------------------------------------
                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~97|All~99"
                    SetDropDownList(5, "Status", strValue)

                    If Val(strPOTypes) = 900012 Then
                        ' strValue = "All~0|Not Received~1|Receiving Started~2|Balance to Receive~4|Part Received~3|Short Received~7|Completely Received~9"
                        ' SetDropDownList(6, "Receipt Status", strValue)
                    Else
                        strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                        SetDropDownList(6, "Ship Status", strValue)
                    End If
                    '----------------------------------------------------------------------

                    '-- PO Level, Color Code, TnA Target, Item & Visibility ---------------
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    If blnColorCode Then SetDropDownList(8, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    '' SetDropDownList(10, "TnA Target", "Target Date~0|Plan Date~1|Plan Date or Target Date")
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~3")
                    If blnPOItemVisibility Then SetDropDownList(12, "Visibility", GetPOItemVisibility())
                    '----------------------------------------------------------------------

                    '-- Search, Sr. NO. ---------------------------------------------------
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21|Voyage~22|" & IIf(Val(strPOTypes) = 900012, "Company~16", "Customer~12") & "|Vendor~13|Team~14|Packing~24")
                    setTextCaption("|||||Search")
                    ' setChktCaption("Sr.No")    'Set For Sr.No
                    '----------------------------------------------------------------------

                    '-- Set Date ----------------------------------------------------------
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    '----------------------------------------------------------------------

                    '-- Selection Criteria ------------------------------------------------
                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|227|H" & _
                            "~Vendor Contact|233~Vendor Country|226~Vendor Zone|15"
                    Else
                        intExporterMode = CommonFxn.ExporterMode()
                        strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|227" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|226" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""
                    End If

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|328~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H~Season + Part|905"
                    '----------------------------------------------------------------------


                Case "MIS219N"      ' MIS219N Customer PO Not Allocated / TNA Not Generated Count
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " - Pending to Process"
                    strCaptionConfigPrefix = "76~21~"
                    strPOTypes = "900011"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "PO Types", strValue)
                    '----------------------------------------------------------------------


                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(4, "Order Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                      & "|Business (Open, Shipped, Hold)~98|Open POs~97|Not Cancelled POs and Items~96|All~99"
                    SetDropDownList(5, "Status", strValue)
                    SetDropDownList(6, "Count Type", "PO~0|Order Line(PO+Item)~1|Item~2")
                    '----------------------------------------------------------------------

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    setChktCaption("PO Not Allocated|PO TNA Not Generated|PI Not Sent|PI Send, LC Not Received|Not Shipped|Shipped")
                    strActivityGenID = "045"
                    '----------------------------------------------------------------------

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6|Vendor~11|Vendor Zone~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Base Material Category~51|Base Material~52|PO Level~57"

                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    SetDropDownList(18, "Column Data", "None~0|" & strValue)

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|328|H~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19|H"

                Case "MIS219"         ' MIS219 - PO Activity Ageing
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Activity Ageing"
                    strCaptionConfigPrefix = "76~21~"
                    strPOTypes = "900011"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "PO Types", strValue)

                    SetDropDownList(2, "Activity Status", "All~0|Done~1|Pending~2")

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(4, "Order Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                      & "|Business (Open, Shipped, Hold)~98|Open POs~97|Not Cancelled POs and Items~96|All~99"
                    SetDropDownList(5, "Status", strValue)
                    SetDropDownList(6, "Count Type", "PO~0|Order Line(PO+Item)~1|Item~2")
                    SetDropDownList(7, "Criteria", "On Target Date or Approval Date~0|On Submission Date~1|On Approval Date, only if Submitted~2")

                    intDaysSlab = 1

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    setChktCaption("Percentage|Total")

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6|Vendor~11|Vendor Zone~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Team~14" _
                        & "|Season~31|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Base Material Category~51|Base Material~52|PO Level*~57|Activity~81|Responsibility~29"

                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    SetDropDownList(18, "Column Data", "None~0|" & strValue)

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|328~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19" & IIf(CommonFxn.GetOption("401089025"), "", "|H")

                Case "MIS220"         ' 220 - PO Rejection Count
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Rejection Count"
                    strCaptionConfigPrefix = "76~21~"
                    strPOTypes = "900011"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "PO Types", strValue)

                    SetDropDownList(2, "Activity Status", "All~0|Done~1|Pending~2")

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(4, "Order Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                      & "|Business (Open, Shipped, Hold)~98|Open POs~97|Not Cancelled POs and Items~96|All~99"
                    SetDropDownList(5, "Status", strValue)

                    SetDropDownList(6, "Count Type", "PO~0|Order Line(PO+Item)~1|Item~2")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6|Vendor~11|Vendor Zone~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Team~14" _
                        & "|Season+Part~30|Season~31|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Base Material Category~51|Base Material~52|PO Level*~57|Responsibility~29"

                    SetDropDownList(12, "Row Data 1", "None~0|" & strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    SetDropDownList(18, "Column Data", "None~0|" & strValue)

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|332~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19" & IIf(CommonFxn.GetOption("401089025"), "", "|H") & "" & _
                        "~Season + Part|905"
                    setChktCaption("Submit Count|Rejection Count|No. Of Time Rejection|Pass Count")

                Case "MIS230"         ' MIS230 - PO Production Planning
                    strRepName = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Production Planning"
                    strCaptionConfigPrefix = "76~21~"
                    strPOTypes = "900011"
                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") OrElse Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    SetDropDownList(3, "Report Type", "Vendor Level~1|Style Level~2|PO Level~3")
                    SetDropDownList(4, "Activity", " " & GetGenDef("045", "recEnable=1 And numval3=3", "MainDescr"))

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    setTextCaption("||||||Search")

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240" & _
                        "~Project Name|799~Activity|343|H~Team Coordinator|247|H" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Size Group|257~Responsibility|19" & IIf(CommonFxn.GetOption("401089025"), "", "|H")

                Case "MIS061", "MIS062"     ' 061 - Quality Analysis; 062 - Quality Throughput
                    strRepName = "Selection Criteria -" & IIf(strRepID = "MIS061", " Quality Analysis", " Quality Throughput")

                    strValue = "Weekly~3|Fornight~12|Monthly~1"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Activity", " " + GetInspectionActivity())
                    If strRepID = "MIS061" Then
                        SetDropDownList(6, "Count", "Po Count~0|SKU Count~1")
                    End If

                    '----------------------------------------------------------------------
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    SetDropDownList(17, "Report", "Summary~0")
                    '----------------------------------------------------------------------

                    strSelCriteria = "Customer|792" & _
                        "~Exporter|790~Location|255~Zone|15" & _
                        "~Product Category|204~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~M R|248~L R|250~Q R|249"
                    '----------------------------------------------------------------------

                Case "MIS071", "MIS072"          ' 071 - PO Periodic Comparison; 072 - PO Growth Comparison - via Crystal Report
                    strRepName = "Selection Criteria - PO " & IIf(strRepID = "MIS072", "Growth", "Periodic") & " Comparison"

                    strValue = "Total Business (Shipped + Balance to Ship)~0|Open Orders (Open or On Hold, which are balance to ship)~11" & _
                        "|Orders actually Shipped~65|Orders Cancelled or Short Shipped~50"
                    SetDropDownList(0, "Report", strValue)
                    strValue = "Shippment - Target/Actual~0|Order Booking - Receipt Period~1"
                    SetDropDownList(3, "Period", strValue)

                    If strRepID <> "MIS072" Then
                        SetDropDownList(4, "Columns", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3")
                    End If

                    SetDropDownList(5, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    If blnColorCode Then
                        SetDropDownList(6, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(7, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))

                    strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                        "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                        "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                        "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                        "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    SetDropDownList(8, "Precision", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2" & _
                        "|Qty~6"
                    SetDropDownList(9, "Cell Data", strValue)

                    strValue = "Customer~1|Customer Department~2|Buyer~3" _
                        & "|Vendor~11|Vendor Contact~12" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    setTextCaption("||||||Search")
                    If strRepID = "MIS072" Then
                        SetDatePicker("Compare With|For the Period|to|to", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy")
                        If Trim(arrCriteria(2)) = "" Then
                            arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                            arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)

                            arrCriteria(1) = CommonFxn.DateCheck.SetADate(1, -12, intDtFormat)
                            arrCriteria(4) = CommonFxn.DateCheck.SetADate(9, -7, intDtFormat)
                        End If
                    Else
                        SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                        If Trim(arrCriteria(2)) = "" Then
                            arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                            arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                        End If
                    End If

                    strSelCriteria = "Customer|230~Vendor|232" _
                        & "~Buyer|231~Department|10~Customer Country|227~Vendor Contact|233~Vendor Country|226" _
                        & "~Product Category|204~Product|205" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" _
                        & "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220~Ship Via|225~" _
                        & "Port of Loading|240~Port of Discharge|240"

                Case "MIS068"         ' 068 - PO Alert Summary
                    strRepName = "Selection Criteria -" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Alert Summary"
                    strCaptionConfigPrefix = "76~21~"
                    strPOTypes = "900011"
                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "PO Types", strValue)


                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                       & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~17" _
                        & "|Ship Date~19|PI Sent Date~82|LC Receipt Date~87" _
                        & "|T & A Start Date~6|T & A Delivery Target Date~7|T & A Generation Date~9" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(2, "Period", strValue)

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else : strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58|Activity~81"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    setTextCaption("||||")
                    SetDatePicker("Due till|For the Period|To", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy")


                    strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                            "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                            "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799~Activity|328"

                Case "MIS054", "MIS054PO"           ' Purchase Order Statement
                    strPOTypes = IIf(strRepID = "MIS054PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " Statement"
                    strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(strPOTypes) = 900012, "302015", "301015") & "044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|POs Not Confirmed~44|T & A not made~41" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56"
                    If Val(strPOTypes) = 900012 Then
                        ' strValue &= "|Goods not received~81|Goods received, but QC pending~82|Goods received and QC done~83"
                    Else
                        strValue &= "|Intial Consolidation not done~78" _
                            & "|Invoice not made~61|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                            & "|Invoice Ready, but not Loaded~66" _
                            & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"
                    End If
                    SetDropDownList(2, "Action", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & "~17" _
                        & "|Ship Date~19" _
                        & "|TnA End Date~26|TnA Start Date~27|TnA Generation Date~29" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    '----------------------------------------------------------------------


                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~97|All~99"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------
                    If Val(strPOTypes) = 900012 Then
                        strValue = "All~0|Not Received~1|Receiving Started~2|Balance to Receive~4|Part Received~3|Short Received~7|Completely Received~9"
                        SetDropDownList(6, "Receipt Status", strValue)
                    Else
                        strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                        SetDropDownList(6, "Ship Status", strValue)
                    End If
                    '----------------------------------------------------------------------

                    If blnColorCode Then SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    SetDropDownList(10, "Fiscal Year", "All~|" & GetFiscalYear())
                    SetDropDownList(11, "Item", "All~0|New~1|Repeat~2")

                    '----------------------------------------------------------------------
                    SetDropDownList(9, "Search", "PO~11|Item~21|All~0")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strValue = "Activity Dates|Latest Delivery Date|Department|||Buyer PO Date|Vendor Refrence No|Qty"
                    If blnShowCommercialInfo Then
                        strValue &= "|Price|Value"
                    Else : strValue &= "||"
                    End If
                    strValue &= "||SKU No.|Item Description|Final Status|Sub Total|Grand Total|Item Remarks|PO Remarks"
                    setChktCaption(strValue)
                    '----------------------------------------------------------------------

                    strValue = ""
                    If Val(strPOTypes) = 900012 Then
                        strValue &= "Company~1|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    Else
                        strValue &= "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                        If intExporterMode = 2 Then
                            strValue &= "|Company~11"
                        Else
                            strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                        End If
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    SetDropDownList(15, "Row Data 4", "None~0|Order Booking~1|Original Delivery Date~11|Latest Delivery Date~12|Shipment Date~31|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "~6")
                    SetDropDownList(16, "Value", "Balance to Ship~0|Shipped~1|Order~2")

                    strValue = "None~0|Quantities~11" _
                        & "|Inspection Summaries~21|Inspection Summaries w/ Penalties~26" _
                        & "|Inspection Details~22|Inspection Details w/ Penalties~27" _
                        & "|Shipment Details~31|Shipment Penalties~41"
                    SetDropDownList(17, "Ship To Column", strValue)
                    '----------------------------------------------------------------------
                    If blnPOItemVisibility Then SetDropDownList(18, "Visibility", GetPOItemVisibility())

                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|2071|H" & _
                            "~Vendor Contact|233~Vendor Country|2072~Vendor Zone|15"
                    Else
                        strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15"
                    End If
                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Size Group|257~Project Name|799"
                    '----------------------------------------------------------------------

                Case "MIS074"           ' Purchase Order Status Summary
                    strPOTypes = "900011"       ' IIf(strRepID = "MIS083PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " Status Summary"
                    '----------------------------------------------------------------------
                    strValue = "Shippment - Target/Actual~0" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~2" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~3" _
                        & "|Order Booking - Receipt Period~1"
                    SetDropDownList(3, "Period", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                       "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2" & _
                       "|Qty~6|PO Count~11|Item Count~12"
                    SetDropDownList(4, "Cell Data", strValue)


                    strValue = "Customer~1|Customer Group~78|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Group~79|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38|Item Repeat Status~40" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    '----------------------------------------------------------------------

                Case "MIS083"           ' PO Shipment Summary
                    strPOTypes = "900011"       ' IIf(strRepID = "MIS083PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " Shipment Summary"

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "Shippment - Target/Actual~0" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~2" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~3" _
                        & "|Order Booking - Receipt Period~1"
                    SetDropDownList(3, "Period", strValue)
                    '' SetDropDownList(5, "Data", "Year-to-date~|Fiscal Year~1")

                    strValue = "Customer~1|Customer Group~78|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Group~79|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38|Item Repeat Status~40" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------

                    setTextCaption("||||")
                    SetDatePicker("Shipment|From|To|", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|")
                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    '----------------------------------------------------------------------
                Case "MIS076"
                    strPOTypes = "900011"
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Customer PO Performance Report "

                    SetDropDownList(1, "Period", "Order Booking Date � Receipt Period~1|Original " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & " Date~2|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & " Date~3|Actual Shipment Date~4")
                    SetDatePicker("|From|To", "|dd/MM/yyyy|dd/MM/yyyy")

                    strValue = "Original " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~1|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~2"
                    SetDropDownList(4, "Shipment Target", strValue)

                    SetDropDownList(5, "Performance on", "Shipment~1|Inspection~2")

                    SetDropDownList(11, "Report", "Summary PO Wise~0|Summary Item Wise~-1|Detail w/ Delayed POs~1|Detail w/ All POs~2")
                    strValue = "Customer~1|Customer Group~78|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Group~79|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    strValue = "Pending~1|Shipped~2"
                    SetDropDownList(15, "Status", "All~0|" & strValue)
                    'strValue = "Activity Dates|||||Buyer PO Date|Vendor Refrence No|Qty"
                    'If blnShowCommercialInfo Then
                    '    strValue &= "|Price|Value"
                    'Else : strValue &= "||"
                    'End If
                    'strValue &= "|Item Remarks"
                    'setChktCaption(strValue)
                    strValue = "Latest Delivery Date||||||Customer|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|MR|QR|Include Report Header|Sub Total|Grand Total|Actual Shipment Date|PO Date|Final Inspection Date"
                    setChktCaption(strValue)
                    '----------------------------------------------------------------------
                    blnSelectItemViaAJAX = True
                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    '----------------------------------------------------------------------

                Case "MIS077"
                    strPOTypes = "900011"
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Delivery Performance - Delay Analysis"
                    '----------------------------------------------------------------------

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    'Add Vendor Shipment Dt For VOGUESERV Customization----------20July15(By DK)
                    SetDropDownList(6, "On-time on", "Original " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~1|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~25")) & "~2")
                    SetDatePicker("|Shipment Period|To", "|dd/MM/yyyy|dd/MM/yyyy")
                    setTextCaption("||||")
                    '----------------------------------------------------------------------


                    strValue = "Customer~1|Customer Group~78|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Group~79|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------

                    blnSelectItemViaAJAX = False : intDaysSlab = 2

                    setChktCaption("Partial Shipment")

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    '----------------------------------------------------------------------

                Case "MIS084", "MIS084A", "MIS084B", "MIS084C", "MIS084D", "MIS084E"           ' Business Snapshot
                    strPOTypes = "900011"       ' IIf(strRepID = "MIS083PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    '  strRepName = "Selection Criteria - " & POFxn.GetPOTypeDescr(strPOTypes) & " MIS"

                    Select Case strRepID
                        Case "MIS084A"           ' Business Revenue Growth Comparison
                            strRepName = "Selection Criteria - Business Revenue Growth Comparison"
                        Case "MIS084B"           ' On-Time Deliveries Comparison
                            strRepName = "Selection Criteria - On-Time Deliveries Comparison"
                        Case "MIS084C"           ' Claims Comparison
                            strRepName = "Selection Criteria - Claims Comparison"
                        Case "MIS084D"           ' Inspection Summaries
                            strRepName = "Selection Criteria - Inspection Summaries"
                        Case "MIS084E"           ' Compliance Status
                            strRepName = "Selection Criteria - Compliance Status"
                        Case "MIS084"            ' Business Snapshot
                            strRepName = "Selection Criteria - Business Snapshot"
                            setChktCaption("Business Revenue|On-time Deliveries|Claims Comparison|Inspections Summaries|Compliance Status")
                    End Select
                    '----------------------------------------------------------------------

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    '' strValue = "Month of~"
                    strValue = "Actual Shipped Date~0" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~2" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~3" _
                        & "|Order Booking - Receipt Period~1"
                    If strRepID = "MIS084B" Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~21")) & "~4"
                    End If
                    SetDropDownList(3, "Period", strValue)

                    SetDatePicker("|From|To|", "|dd/MM/yyyy|dd/MM/yyyy|")
                    ''SetDatePicker("|Month of", "|dd/MM/yyyy")
                    setTextCaption("||||")
                    '----------------------------------------------------------------------

                    If strRepID = "MIS084E" Then           ' Compliance Status
                        strValue = "Customer~1|Vendor~11"
                        SetDropDownList(12, "Row Data", strValue)

                        strSelCriteria = "Customer|230~Vendor|232"
                    Else
                        '' SetDropDownList(5, "Data", "Year-to-date~|Fiscal Year~1")
                        If strRepID = "MIS084" Or strRepID = "MIS084B" Then           ' On-Time Deliveries
                            'SetDropDownList(6, "On-time on", "Original " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~1")
                            '=============Added By Vinay Rai on 05-Aug-2015=====================================
                            SetDropDownList(6, "On-time on", "Original " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~1|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~25")) & "~2")
                        End If
                        If strRepID = "MIS084" Or strRepID = "MIS084D" Then           ' Inspection Summaries
                            SetDropDownList(7, "Activity", "All~|" & GetGenDef("045", "LocID='SYS'"))
                        End If

                        If strRepID = "MIS084" Or strRepID = "MIS084C" Then           ' Claim Summaries
                            strValue = "All~0|Pending~1|Settled~2"
                            If Val(CommonFxn.GetValidationValue(51)) > 0 Then strValue &= "|Pending (Self)~11|Settled (Self)~12|Pending (Vendor)~21|Settled (Vendor)~22"
                            SetDropDownList(8, "Claim Status", strValue)
                            SetDropDownList(9, "Claim Type", "All~|" & GetGenDef("352", "numVal1 < 1"))
                            SetDropDownList(10, "Claim To", "All~0|Vendor Only~1|Self Only~2")
                        End If

                        strValue = "Company~60|Customer~1|Customer Group~78|Customer Department~2|Buyer~3|Customer Country~6"
                        If intExporterMode = 2 Then
                            strValue &= "|Company~11"
                        Else : strValue &= "|Vendor~11|Vendor Group~79|Vendor Contact~12|Vendor Zone~16"
                        End If
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                            & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                            & "|Product Category~36|Product Sub-Category~37|Product~38|Item Repeat Status~40" _
                            & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                            & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                            & "|Order Type~56|PO Level~57|Color Code~58"
                        SetDropDownList(12, "Row Data 1", strValue)
                        SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                        SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                        '----------------------------------------------------------------------

                        strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                            "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                            "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799~Company|791"
                    End If
                    '----------------------------------------------------------------------
                Case "MIS884"   'Agent Edit
                    strRepName = "Selection Criteria - Manage Agent Snapshot"
                    strValue = GetAgentCriteria()
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)

                Case "MIS885"   'Agent Commission
                    strRepName = "Selection Criteria - Manage Agent Commission Snapshot"
                    strValue = GetAgentCommissionCriteria()
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)

                Case "MIS886"   'Agent Commission Transactions
                    strRepName = "Selection Criteria - Manage Agent Commission Snapshot"
                    strValue = GetAgentTransactionsCriteria()
                    If Trim(strValue) <> "" Then SetDropDownList(2, "Types", strValue)


                Case "MIS887"   'Agent Report Name
                    strRepName = "Selection Criteria - Manage Agent Commission Snapshot"
                    strValue = GetAgentCommissionCriteriaReport()
                    If Trim(strValue) <> "" Then SetDropDownList(2, "Types", strValue)

                Case "MIS064"         ' MIS064 - Inspection Periodic Summary 
                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()

                    strRepName = "Selection Criteria - Inspection Periodic Summary"

                    strValue = "Monthly~1|Quarterly~2|Yearly~11|Weekly~3"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    '----------------------------------------------------------------------
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode <> 2 Then strValue &= "|Vendor~11|Vendor Location~14|Vendor Zone~16"
                    strValue &= "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|Team Coordinator~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|QR Inspector~28" _
                        & "|Season~31|Season + Part~30|PO Level~57|Project Name~59" _
                        & "|Brand~47|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~46" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~48" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Activity~81|QL<sup>Major</sup>~91|QL<sup>Minor</sup>~92|Inspection Level~93" _
                        & "|Type of Inspection~96|Inspection Plan~97|Sampling Plan~98"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(17, "Report", "Summary~0|Detailed~7")
                    '----------------------------------------------------------------------
                    setChktCaption("Accepted|Rejected|Aborted|Total|Count|Percentage")
                    '----------------------------------------------------------------------
                    strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233|H~Vendor Location|255~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~QA Inspector|349" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Season + Part|905~PO Level|778~Project Name|799" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Activity|331~QL<sup>Major</sup>|272~QL<sup>Minor</sup>|272~Inspection Level|271" & _
                        "~Type of Inspection|505~Inspection Plan|510~Sampling Plan|515" & _
                        "~Defect Group|875|H"
                    '----------------------------------------------------------------------

                Case "MIS066"         ' 084P - Inspection Defect Summary 
                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()

                    strRepName = "Selection Criteria - Inspection Defect Summary"

                    strValue = "Monthly~1|Quarterly~2|Yearly~11|Weekly~3"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(5, "Cell Data", "Is Defect~0|Defective Pieces~1")
                    '----------------------------------------------------------------------
                    '----------------------------------------------------------------------
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode <> 2 Then strValue &= "|Vendor~11|Vendor Location~14|Vendor Zone~16"
                    strValue &= "|Product Category~36|Product Sub-Category~37|Product~38|Item~39" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|Team Coordinator~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|QR Inspector~28" _
                        & "|Season~31|Season + Part~30|PO Level~57|Project Name~59" _
                        & "|Brand~47|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~46" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~48" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Activity~81|QL<sup>Major</sup>~91|QL<sup>Minor</sup>~92|Inspection Level~93" _
                        & "|Type of Inspection~96|Inspection Plan~97|Sampling Plan~98" _
                        & "|Defect Group~88|Defect~89"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    setChktCaption("Critical|Major|Minor|Total|%age Defect|%age Total")


                    '----------------------------------------------------------------------
                    strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233|H~Vendor Location|255~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~QA Inspector|349" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Season + Part|905~PO Level|778~Project Name|799" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Activity|330~QL<sup>Major</sup>|272~QL<sup>Minor</sup>|272~Inspection Level|271" & _
                        "~Type of Inspection|505~Inspection Plan|510~Sampling Plan|515" & _
                        "~Defect Group|875~Item|1007"
                    '----------------------------------------------------------------------

                Case "MIS070"         ' MIS070 - Inspection Planning
                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()

                    strRepName = "Selection Criteria - Inspection Planning"

                    'strValue = "Monthly~1|Quarterly~2|Yearly~11|Weekly~3"
                    'SetDropDownList(3, "Period", strValue)
                    SetDropDownList(5, "Count Type", "PO~0|Order Line(PO+Item)~1|Item~2")
                    SetDropDownList(10, "TnA Target", "Target Date~0|Plan Date~1|Plan Date or Target Date")

                    '----------------------------------------------------------------------
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    setChktCaption("Schedule|Done, But not Completed|Complete")

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode <> 2 Then strValue &= "|Vendor~11|Vendor Location~14|Vendor Zone~16"
                    strValue &= "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|Team Coordinator~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|QR Inspector~28" _
                        & "|Season~31|Season + Part~30|PO Level~57|Project Name~59" _
                        & "|Brand~47|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~46" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~48" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Activity~81|QL<sup>Major</sup>~91|QL<sup>Minor</sup>~92|Inspection Level~93" _
                        & "|Type of Inspection~96|Inspection Plan~97|Sampling Plan~98"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    SetDropDownList(17, "Report", "Summary~0|Detailed~7")
                    '----------------------------------------------------------------------

                    '----------------------------------------------------------------------
                    strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233|H~Vendor Location|255~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~QA Inspector|349" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Season + Part|905~PO Level|778~Project Name|799" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Activity|331~QL<sup>Major</sup>|272~QL<sup>Minor</sup>|272~Inspection Level|271" & _
                        "~Type of Inspection|505~Inspection Plan|510~Sampling Plan|515" & _
                        "~Defect Group|875|H"
                    '----------------------------------------------------------------------

                Case "MIS172"         ' MIS172 - Technician Work Status
                    intExporterMode = CommonFxn.ExporterMode()
                    intCustomerMode = CommonFxn.CustomerMode()

                    strRepName = "Selection Criteria - Technician Work Status"

                    SetDropDownList(5, "Count Type", "PO~0|Order Line(PO+Item)~1|Item~2")
                    'SetDropDownList(10, "TnA Target", "Target Date~0|Plan Date~1|Plan Date or Target Date")

                    '----------------------------------------------------------------------
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    setChktCaption("Review Pending|Review, But not Sent|Sent, But not Approved")

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode <> 2 Then strValue &= "|Vendor~11|Vendor Location~14|Vendor Zone~16"
                    strValue &= "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|Team Coordinator~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|QR Inspector~28" _
                        & "|Season~31|Season + Part~30|PO Level~57|Project Name~59" _
                        & "|Brand~47|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~46" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~48" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Activity~81|QL<sup>Major</sup>~91|QL<sup>Minor</sup>~92|Inspection Level~93" _
                        & "|Type of Inspection~96|Inspection Plan~97|Sampling Plan~98"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    SetDropDownList(17, "Report", "Summary~0|Detailed~7")
                    '----------------------------------------------------------------------

                    '----------------------------------------------------------------------
                    strSelCriteria = "" & IIf(intCustomerMode = 3, "Customer|792", "Customer|230") & "" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|227" & _
                        "~Vendor Contact|233|H~Vendor Location|255~Vendor Zone|15" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~QA Inspector|349" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Season + Part|905~PO Level|778~Project Name|799" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973" & _
                        "~Brand|975~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "|974" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Activity|337~QL<sup>Major</sup>|272~QL<sup>Minor</sup>|272~Inspection Level|271" & _
                        "~Type of Inspection|505~Inspection Plan|510~Sampling Plan|515" & _
                        "~Defect Group|875|H"
                    '----------------------------------------------------------------------

                Case "MIS088", "MIS089"          ' 071 - PO Periodic Comparison; 072 - PO Growth Comparison
                    strPOTypes = "900011"       ' IIf(strRepID = "MIS088PO" Or strRepID = "MIS089PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = IIf(strRepID = "MIS088", "Selection Criteria - Purchase Order Periodic Comparison", "Selection Criteria - Purchase Order Growth Comparison")
                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------
                    'strValue = "Total Business (Shipped + Balance to Ship)~0|Open Orders (Open or On Hold, which are balance to ship)~11" & _
                    '   "|Orders actually Shipped~65|Orders Cancelled~50|Short Shipped~80|Order Booking~75"
                    strValue = "Total Business (Shipped + Balance to Ship)~0|Open Orders (Open or On Hold, which are balance to ship)~11" & _
                        "|Orders actually Shipped~65|Orders Cancelled~50|Short Shipped~80|Order Booking~75"
                    SetDropDownList(0, "Report", strValue)

                    strValue = "Shippment - Target/Actual~0" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~8" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~9" _
                        & "|Order Booking - Receipt Period~1"
                    If strRepID = "MIS088" Then strValue &= "|Sampling Period~2"
                    strValue &= "|Ex-Factory~3"
                    strValue &= "|Delivery Date~10"
                    SetDropDownList(3, "Period", strValue)

                    intAmountSlab = 1 ''Amount Slab For ABAZE Cutomization By DK 12OCT2015

                    If strRepID = "MIS088" Then
                        SetDropDownList(4, "Columns", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3|Consolidated~0")
                        SetDropDownList(11, "Item", "All~0|New~1|Repeat~2")
                        'Add Vendor Shipment Dt For VOGUESERV Customization----------20July15(By DK)
                        SetDropDownList(10, "On-time on", "Original " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~1|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~25")) & "~2")
                    End If

                    SetDropDownList(5, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    SetDropDownList(19, "Price ", "Order Price~55|Retail Price~66")


                    If blnColorCode Then
                        SetDropDownList(6, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(7, "PO Level", "All~|" & GetGenDef("350", "recEnable=1"))

                    strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                        "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                        "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                        "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                        "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    SetDropDownList(8, "Precision", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2" & _
                        "|Qty~6|PO Count~11|Item Count~12"
                    If strRepID = "MIS088" Then
                        strValue &= "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & " with Shipment Count" & "~15"
                    End If
                    SetDropDownList(9, "Cell Data", strValue)
                    '----------------------------------------------------------------------

                    If (Trim(strRepID) = "MIS088") Then
                        setChktCaption("%age|Shipment BreakUp|Include [Others] when Top N is defined|Item Description")
                    Else : setChktCaption("%age|Shipment BreakUp")
                    End If


                    'setChktCaption("Customer Commission %age|Vendor Commission %age")

                    strValue = "Company~60|Customer~1|Customer Group~78|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Group~79|Vendor Contact~12|Vendor Zone~16|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61")) & " ~111"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "~39" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "  with Item Description~65" _
                        & "|Item Repeat Status~40" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------

                    If strRepID = "MIS089" Then
                        '' SetDropDownList(18, "Column Data", "None~0|Item Repeat Status~40")
                        setTextCaption("||||||Search", "|||||||")
                    Else
                        SetDropDownList(17, "Report", "Summary~0|Detailed~7")
                        setTextCaption("||||||Search|Top N", "|||||||N")
                        blnSelectItemViaAJAX = True
                    End If

                    If strRepID = "MIS089" Then
                        SetDatePicker("Compare With|For the Period|to|to|CY Orders Till|LY Orders Till", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy")
                        If Trim(arrCriteria(2)) = "" Then
                            arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                            arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)

                            arrCriteria(1) = CommonFxn.DateCheck.SetADate(1, -12, intDtFormat)
                            arrCriteria(4) = CommonFxn.DateCheck.SetADate(9, -7, intDtFormat)
                        End If
                    Else
                        SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                        If Trim(arrCriteria(2)) = "" Then
                            arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                            arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                        End If
                    End If
                    '----------------------------------------------------------------------

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799~Company|791~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61")) & "|960"
                    '----------------------------------------------------------------------

                Case "MIS095"          ' Customer PO 5 Year Comparison
                    strPOTypes = "900011"       ' IIf(strRepID = "MIS088PO" Or strRepID = "MIS089PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Selection Criteria - Customer PO 5 Year Comparison"
                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------
                    
                    strValue = "Total Business (Shipped + Balance to Ship)~0|Open Orders (Open or On Hold, which are balance to ship)~11" & _
                        "|Orders actually Shipped~65|Orders Cancelled~50|Short Shipped~80|Order Booking~75"
                    SetDropDownList(0, "Report", strValue)

                    strValue = "Shippment - Target/Actual~0" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~8" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~9" _
                        & "|Order Booking - Receipt Period~1"
                    If strRepID = "MIS088" Then strValue &= "|Sampling Period~2"
                    strValue &= "|Ex-Factory~3"
                    strValue &= "|Delivery Date~10"
                    SetDropDownList(3, "Period", strValue)

                    'intAmountSlab = 1 ''Amount Slab For ABAZE Cutomization By DK 12OCT2015

                    If strRepID = "MIS088" Then
                        SetDropDownList(4, "Columns", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3|Consolidated~0")
                        SetDropDownList(11, "Item", "All~0|New~1|Repeat~2")
                        SetDropDownList(10, "On-time on", "Original " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~1|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~25")) & "~2")
                    End If

                    SetDropDownList(5, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    SetDropDownList(19, "Price ", "Order Price~55|Retail Price~66")


                    If blnColorCode Then
                        SetDropDownList(6, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(7, "PO Level", "All~|" & GetGenDef("350", "recEnable=1"))

                    strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                        "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                        "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                        "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                        "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    SetDropDownList(8, "Precision", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2" & _
                        "|Qty~6|PO Count~11|Item Count~12"
                    If strRepID = "MIS088" Then
                        strValue &= "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & " with Shipment Count" & "~15"
                    End If
                    SetDropDownList(9, "Cell Data", strValue)
                    '----------------------------------------------------------------------

                    If (Trim(strRepID) = "MIS088") Then
                        setChktCaption("%age|Shipment BreakUp|Include [Others] when Top N is defined|Item Description")
                    Else : setChktCaption("%age|Shipment BreakUp")
                    End If


                    'setChktCaption("Customer Commission %age|Vendor Commission %age")

                    strValue = "Company~60|Customer~1|Customer Group~78|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Group~79|Vendor Contact~12|Vendor Zone~16|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61")) & " ~111"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "~39" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "  with Item Description~65" _
                        & "|Item Repeat Status~40" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    '----------------------------------------------------------------------

                    If strRepID = "MIS089" Then
                        '' SetDropDownList(18, "Column Data", "None~0|Item Repeat Status~40")
                        setTextCaption("||||||Search", "|||||||")
                    Else
                        SetDropDownList(17, "Report", "Summary~0|Detailed~7")
                        setTextCaption("||||||Search|Top N", "|||||||N")
                        blnSelectItemViaAJAX = True
                    End If

                    If strRepID = "MIS089" Then
                        SetDatePicker("Compare With|For the Period|to|to|CY Orders Till|LY Orders Till", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy")
                        If Trim(arrCriteria(2)) = "" Then
                            arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                            arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)

                            arrCriteria(1) = CommonFxn.DateCheck.SetADate(1, -12, intDtFormat)
                            arrCriteria(4) = CommonFxn.DateCheck.SetADate(9, -7, intDtFormat)
                        End If
                    Else
                        SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                        If Trim(arrCriteria(2)) = "" Then
                            arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                            arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                        End If
                    End If
                    '----------------------------------------------------------------------

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799~Company|791~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61")) & "|960"
                    '----------------------------------------------------------------------
                Case "MIS090"          ' Vendor Evaluation
                    strPOTypes = "900011"       ' IIf(strRepID = "MIS088PO" Or strRepID = "MIS089PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Vendor Evaluation"
                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------
                    
                    strValue = "Total Business (Shipped + Balance to Ship)~0|Open Orders (Open or On Hold, which are balance to ship)~11" & _
                        "|Orders actually Shipped~65|Orders Cancelled~50|Short Shipped~80|Order Booking~75"
                    SetDropDownList(0, "Report", strValue)
                    SetDropDownList(4, "CY Report", strValue)

                    strValue = "Shippment - Target/Actual~0" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~8" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~9" _
                        & "|Order Booking - Receipt Period~1"

                    strValue &= "|Ex-Factory~3"
                    strValue &= "|Delivery Date~10"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(5, "Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    SetDropDownList(19, "Price ", "Order Price~55|Retail Price~66")
                    SetDropDownList(18, "On-Time Rating on ", "On time Inspection Performance (Buyer) ~1|" & _
                                    "On time Inspection Performance (Vendor)~2|" & _
                                    "PO On Time Shipping (Actual Shipment Date - Latest Delivery Date) %~3")

                    If blnColorCode Then
                        SetDropDownList(6, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    End If
                    SetDropDownList(7, "PO Level", "All~|" & GetGenDef("350", "recEnable=1"))

                    strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                        "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                        "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                        "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                        "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    SetDropDownList(8, "Precision", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2"
                    
                    SetDropDownList(9, "Cell Data", strValue)
                    '----------------------------------------------------------------------

                    setChktCaption("%age|Shipment BreakUp|On time Inspection Performance (Buyer)|" & _
                                   "On time Inspection Performance (Vendor)|" & _
                                   "PO On Time Shipping (Actual Shipment Date - Latest Delivery Date) %")

                    strValue = "Company~60|Customer~1|Customer Group~78|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Group~79|Vendor Contact~12|Vendor Zone~16|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61")) & " ~111"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "~39" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "  with Item Description~65" _
                        & "|Item Repeat Status~40" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------


                    '' SetDropDownList(18, "Column Data", "None~0|Item Repeat Status~40")
                    setTextCaption("||||||Search", "|||||||")


                    SetDatePicker("Compare With|For the Period|to|to|CY Orders From|to", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)

                        arrCriteria(1) = CommonFxn.DateCheck.SetADate(1, -12, intDtFormat)
                        arrCriteria(4) = CommonFxn.DateCheck.SetADate(9, -7, intDtFormat)
                    End If

                    '----------------------------------------------------------------------

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799~Company|791~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61")) & "|960"
                    '----------------------------------------------------------------------


                Case "MISPOS"           ' PO Periodic Status Summary
                    strPOTypes = "900011"       ' IIf(strRepID = "MIS083PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Comprehensive Business Status Report"
                    '----------------------------------------------------------------------
                    strValue = "Order Booking - Receipt Period~1"

                    SetDropDownList(3, "Period", strValue)

                    'SetDropDownList(4, "Rows", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3")

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                       "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2" & _
                       ""
                    SetDropDownList(5, "Cell Data", strValue)

                    strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                       "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                       "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                       "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                       "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    SetDropDownList(8, "Precision", strValue)

                    strValue = "Year~95|Month~96|Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38|Item Repeat Status~40" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    ''----------------------------------------------------------------------

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    '----------------------------------------------------------------------



                Case "MISPOAGE"           ' PO Periodic Status Summary
                    strPOTypes = "900011"       ' IIf(strRepID = "MIS083PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Selection Criteria - Ageing Analysis of Pending POs"
                    '----------------------------------------------------------------------
                    strValue = "Order Booking - Receipt Period~1"

                    SetDropDownList(3, "Period", strValue)

                    'SetDropDownList(4, "Rows", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3")

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                       "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2" & _
                       ""
                    SetDropDownList(5, "Cell Data", strValue)
                    SetDropDownList(4, "Status", "Open~0|On Hold~20|Open & On Hold~40|Cancelled~50")

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38|Item Repeat Status~40" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    ''----------------------------------------------------------------------

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    intDaysSlab = 2

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    '----------------------------------------------------------------------
                Case "MIS099"          ' SKU Yearly Statement
                    strPOTypes = "900011"       ' IIf(strRepID = "MIS088PO" Or strRepID = "MIS089PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Selection Criteria - SKU Yearly Statement"
                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "PO Creation Date~0" _
                        & "|Order Booking - Receipt Period~1|Buyer PO Date~2"
                    SetDropDownList(3, "Period", strValue)

                    'strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                    '    "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                    '    "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                    '    "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                    '    "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    'SetDropDownList(8, "Precision", strValue)

                    strValue = "Vessel Sailed-out~0|Invoice Loaded (BL/AWB defined)~1" _
                        & "|Invoice Ready~2|Invoice Made (Ex-factory Date)~3" _
                        & "|Invoice Made (Goods Receiving Date)~4" _
                        & "|Invoice Made (Documents Receiving Date)~5" _
                        & "|Commission Note Date~6"
                    SetDropDownList(6, "Shipped Date", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2"

                    SetDropDownList(9, "Cell Data", strValue)
                    '----------------------------------------------------------------------



                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    SetDatePicker("Ignore PO Before|From|To|", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    '----------------------------------------------------------------------

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799~Company|791~Factory|960"
                    '----------------------------------------------------------------------


                Case "MIS098"          ' WorkCompetionDetail 
                    strPOTypes = "900011"       ' IIf(strRepID = "MIS088PO" Or strRepID = "MIS089PO", "900012", "900011")
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Selection Criteria - Work Completion Detail"
                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "PO Creation Date~0" _
                        & "|Order Booking - Receipt Period~1|Buyer PO Date~2"
                    SetDropDownList(3, "Period", strValue)

                    strValue = "SKU in hand at the begining of the period~0" _
                        & "|SKU received during the period~1" _
                        & "|SKU received before the period and shipped during the period~2" _
                        & "|SKU received during the period and shipped during the period~3" _
                        & "|SKU received before the period and cancelled during the period~4" _
                        & "|SKU received during the period and cancelled during the period~5" _
                        & "|SKU in hand at the end of the period (received before the period)~6" _
                        & "|SKU in hand at the end of the period (received during the period)~7" _
                        & "|SKU in hand at the end of the period~8"
                    SetDropDownList(4, "Report Type", strValue)

                    strValue = "All~0" _
                        & "|All Work Done~1" _
                        & "|Some Work Done~2" _
                        & "|No Work Done~3"
                    SetDropDownList(5, "Work Completion Status", strValue)

                    'strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                    '    "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                    '    "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                    '    "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                    '    "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    'SetDropDownList(8, "Precision", strValue)

                    strValue = "Vessel Sailed-out~0|Invoice Loaded (BL/AWB defined)~1" _
                        & "|Invoice Ready~2|Invoice Made (Ex-factory Date)~3" _
                        & "|Invoice Made (Goods Receiving Date)~4" _
                        & "|Invoice Made (Documents Receiving Date)~5" _
                        & "|Commission Note Date~6"
                    SetDropDownList(6, "Shipped Date", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2"

                    SetDropDownList(9, "Cell Data", strValue)
                    '----------------------------------------------------------------------

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    SetDatePicker("Ignore PO Before|From|To|", "dd/MM/yyyy|dd/MM/yyyy|dd/MM/yyyy|")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    '----------------------------------------------------------------------

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799~Company|791~Factory|960"
                    '----------------------------------------------------------------------


                Case "MIS081"        ' 081 - PO Analysis New
                    strRepName = "Selection Criteria - Order Analysis"

                    strValue = "Monthly~1|Quarterly~2|Yearly~11|Weekly~3"
                    SetDropDownList(3, "Period", strValue)
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                        "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                        "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                        "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                        "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    SetDropDownList(8, "Precision", strValue)
                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2" & _
                        "|Qty~6"
                    SetDropDownList(9, "Cell Data", strValue)

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240"
                    '----------------------------------------------------------------------
                    '   setChktCaption("Sr.No")    'Set For Sr.No

                Case "MISQVSPO"                    ' QVSPO - Quotation VS Customer PO Comparison
                    strRepName = "Selection Criteria - Quotation VS " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Count"
                    strPOTypes = "900011"
                    strValue = GetPOTypes(strPOTypes)
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    '-- Period-------------------------------------------------------------
                    strValue = "All~0|Date of Creation~1"
                    SetDropDownList(3, "Period", strValue)

                    '-- PO Type --------------------------------------------------
                    SetDropDownList(4, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    '-- Customer PO Status ------------------------------------------------                    
                    strValue = "Work In-Progress (Open or On Hold)~0|Open Only (POs as well as Item)~11|On Hold~20" _
                       & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                       & "|Open POs~95|Not Cancelled POs and Items~96" _
                       & "|All~99"
                    SetDropDownList(5, "PO Status", strValue)

                    '-- Product Offer Status ----------------------------------------------
                    strValue = "All~99|Approved~20|Work~0|Closed~65"
                    SetDropDownList(6, "Product Offer Status", strValue)
                    SetDropDownList(10, "Fiscal Year", "All~|" & GetFiscalYear())

                    '-- RowData1, RowData2, RowData3---------------------------------------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|Season~31|Price Term~32" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38|Customer Group~78|Vendor Group~79"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '--------------------------------------

                    blnSelectItemViaAJAX = True

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230~Vendor|232" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~M R|248" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                            "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                            "~Port of Loading|240~Port of Discharge|240~Size Group|257" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973"
                    '----------------------------------------------------------------------

                Case "MIS082"        ' 082 - Order Analysis Summary
                    Dim sel, strYear, strMon, strFdate As String
                    Dim Rep As ReportFxn
                    Dim strdate1, strdate2 As Date
                    Rep = New ReportFxn(CommonFxn)
                    sel = ""
                    strRepName = "Selection Criteria - "
                    sel = IIf(intDisplayColNo = 1, "Open Order", IIf(intDisplayColNo = 2, "New Orders Received", IIf(intDisplayColNo = 22, "Total of New Orders Received", IIf(intDisplayColNo = 25, "Total of Shipment Targeted", IIf(intDisplayColNo = 26, "Total Of Orders Shipped", IIf(intDisplayColNo = 27, "Total Of Cancelled Shipment", IIf(intDisplayColNo = 3, "Total Orders To Execute", IIf(intDisplayColNo = 4, "Shipment Backlog", IIf(intDisplayColNo = 5, "Shipment Targeted", IIf(intDisplayColNo = 6, "Order Shipped", IIf(intDisplayColNo = 7, "Cancelled Shipment", IIf(intDisplayColNo = 8, "Balance Shipment", "Pending Orders To Execute"))))))))))))
                    strRepName &= sel

                    If strToDate = "" Or strFromDate = "" Then
                        strYear = strFromDate.Substring(0, 4)
                        strMon = strFromDate.Substring(4, 2)
                        strFdate = "1" + "-" + strMon + "-" + strYear
                        strdate1 = Rep.GetDate(strFdate, intDtFormat)
                        strdate1 = CommonFxn.DateCheck.GetLastDateOfMonth(strdate1)
                        strToDate = CommonFxn.DateCheck.DateToString(strdate1, intDtFormat)
                        strToDate = CommonFxn.DateCheck.GetNearestDate(strToDate, intDtFormat)
                        strFdate = "1" + "-" + strMon + "-" + strYear
                        strdate2 = Rep.GetDate(strFdate, intDtFormat)
                        strdate2 = CommonFxn.DateCheck.GetFirstDateOfMonth(strdate2)
                        'strdate2 = Format(strdate2, "dd/MMM/yyyy")
                        strFromDate = CommonFxn.DateCheck.DateToString(strdate2, intDtFormat)
                        strFromDate = CommonFxn.DateCheck.GetNearestDate(strFromDate, intDtFormat)
                    End If
                    If intDisplayColNo = 2 Or intDisplayColNo = 3 Or intDisplayColNo = 5 Or intDisplayColNo = 6 Or intDisplayColNo = 7 Or intDisplayColNo = 22 Or intDisplayColNo = 25 Or intDisplayColNo = 26 Or intDisplayColNo = 27 Then
                        strValue = strFromDate & "~" & strFromDate
                        SetDropDownList(2, "For the Period ", strValue)
                    End If

                    strValue = strToDate & "~" & strToDate
                    SetDropDownList(3, "Till", strValue)
                    strValue = strMonths & "~" & Replace(strMonths, " ", "-")
                    SetDropDownList(1, "Month", strValue)
                    strValue = sel & "~" & intDisplayColNo
                    SetDropDownList(4, "Selected Column", strValue)

                    SetDropDownList(9, "Ship Status", "None~0|Shipped With-In Time~1|Partially Shipped~2|Pending~3|Not Yet Shipped~4")
                    'SetDropDownList(9, "Ship Status", "All~0|Shipped With-In Time~1|Partially Shipped~2")
                    'SetDropDownList(10, "Not Shipped Status", "None~0|All~1|Pending~2|Not Yet Shipped~3")
                    'setTextCaption(strMonths)
                    strValue = "Customer~1|Customer Department~2|Buyer~3" _
                            & "|Vendor~11|Vendor Contact~12" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                            & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                            & "|Product Category~36|Product~38" _
                            & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43"
                    SetDropDownList(5, "Selection", strValue)
                    strSelCriteria = "Customer|230~Vendor|232" _
                        & "~Buyer|231~Department|10~Customer Country|227~Vendor Contact|233~Vendor Country|226" _
                        & "~Product Category|204~Product|205" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" _
                        & "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220~Ship Via|225~" _
                        & "Port of Loading|240~Port of Discharge|240"

                Case "MIS080"        ' Order Execution Time Cycle
                    strRepName = "Selection Criteria - PO Execution Time Cycle"

                    strValue = "Buyer PO Date~2|PO Receipt~1|PO Entry Date~8|Delivery Date~11|Confirmed for~12|Ex-Factory~13|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(4, "Order Receiving", "Buyer PO Date~2|PO Receipt~1|PO Entry Date~8")
                    SetDropDownList(5, "Delivery Target", "Delivery Date~11|Confirmed for~12|Ex-Factory~13|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14")

                    SetDropDownList(7, "PO Status", "All~0|Open~1|Closed~2|Cancelled~3")
                    SetDropDownList(8, "Type", "All~0|Intial~1|Repeat~2")

                    strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                        "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                        "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                        "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                        "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    SetDropDownList(9, "Precision", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2" & _
                        "|Qty~6"
                    SetDropDownList(10, "Cell Data", strValue)

                    strValue = "Customer~1|Customer Department~2|Buyer~3" _
                        & "|Vendor~11|Vendor Contact~12" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56"
                    SetDropDownList(12, "Summary on", strValue)

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    strSelCriteria = "Customer|230~Vendor|232" _
                        & "~Buyer|231~Department|10~Customer Country|227~Vendor Contact|233~Vendor Country|226" _
                        & "~Product Category|204~Product|205" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" _
                        & "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" _
                        & "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220~Ship Via|225~" _
                        & "Port of Loading|240~Port of Discharge|240"

                Case "MIS055"          'MIS055 - Vendor Performance
                    strPOTypes = "900011"
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Selection Criteria - Vendor Perfomance"
                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)
                    '----------------------------------------------------------------------

                    strValue = "Shippment - Target/Actual~0" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~8" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "~9" _
                        & "|Order Booking - Receipt Period~1"
                    '|Sampling Period~2
                    SetDropDownList(3, "Period", strValue)

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    SetDropDownList(4, "Columns", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3|Consolidated~0")

                    SetDropDownList(7, "Claim To", "All~0|Vendor Only~1|Self Only~2")

                    strValue = "0s (each Unit)~1|'000s (in Thousand)~1000" & _
                        "|'00,000s (in Lacs)~" & "1" & Replace(Space(5), " ", "0") & _
                        "|'000,000s (in Millions)~" & "1" & Replace(Space(6), " ", "0") & _
                        "|'0,000,000s (in Crores)~" & "1" & Replace(Space(7), " ", "0") & _
                        "|'000,000,000s (in Billion)~" & "1" & Replace(Space(9), " ", "0")
                    SetDropDownList(8, "Precision", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~0" & _
                               "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~2"
                    SetDropDownList(9, "Cell Data", strValue)

                    SetDropDownList(10, "On-time on", "Original " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~1")
                    SetDropDownList(11, "On-time %age", "Value~0|Qty~6|PO Count~11|Item Count~12")
                    '----------------------------------------------------------------------

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "~39|Item Repeat Status~40" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58|Customer Group~78|Vendor Group~79"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------

                    'SetDropDownList(17, "Report", "Summary~0|Detailed~7")
                    setChktCaption("On-time Amount|On-time %age|Claim Amount|Claim %age|Vendor Turn-over Amount|Vendor Turn-over %age")
                    '----------------------------------------------------------------------

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                        "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                        "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                        "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                        "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Project Name|799"
                    '----------------------------------------------------------------------
                Case "MIS_MRP01"
                    strPOTypes = "900011"
                    strRepName = SelectionHeading("MIS_MRP01")
                    intExporterMode = CommonFxn.ExporterMode()
                    strCaptionConfigPrefix = "76~21~"

                    blnShowCommercialInfo = CommonFxn.GetOption("301015011") _
                        Or Not CommonFxn.GetOption("301015044")
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

                    SetDropDownList(0, "Report Types", "MRP VS Production~0|MRP VS Process~1")

                    strValue = GetPOTypes(strPOTypes)
                    If Trim(strValue) <> "" Then SetDropDownList(1, "Types", strValue)

                    '----------------------------------------------------------------------

                    strValue = "All~0|POs Not Confirmed~44|T & A not made~41" _
                        & "|Have comments unread~31|Have comments~32" _
                        & "|Inline Inspection not done~51|Mid-line Inspection not done~52|Final Inspection not done~53|Any Activity not done~56"

                    strValue &= "|Intial Consolidation not done~78" _
                        & "|Invoice not made~61|Invoice made, but MR Approval pending~62|Invoice not Ready~63" _
                        & "|Invoice Ready, but not Loaded~66" _
                        & "|Invoice Loaded, but not Shipped~71|Invoice Shipped~79"

                    SetDropDownList(2, "Action", strValue)
                    '----------------------------------------------------------------------

                    strValue = "All~0|" & IIf(Val(strPOTypes) = 900012, "Issue Period", "Receiving Period") & "~1" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~2"
                    If blnShowCommercialInfo Then
                        strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~11" _
                            & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~12"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~18" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~13" _
                        & "|Extended " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~14" _
                        & "|Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~15" _
                        & "|Shipment Planned for~16" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & "~17" _
                        & "|Ship Date~19" _
                        & "|TnA End Date~26|TnA Start Date~27|TnA Generation Date~29" _
                        & "|Inline Inspection due for~31|Mid-line Inspection due for~32|Final Inspection due for~33|Any Activity due for~30" _
                        & "|Inline Inspection done~51|Mid-line Inspection done~52|Final Inspection done~53|Any Activity done~50" _
                        & "|Date Modified~98|Date of Creation~99"
                    SetDropDownList(3, "Period", strValue)
                    '----------------------------------------------------------------------
                    SetDropDownList(4, "Type", "All~|Intial~1|Repeat~2|Promotional~3")
                    '----------------------------------------------------------------------


                    strValue = "Open POs (As Well items)~0|On Hold~20" & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                        & "|Business (Open, " & IIf(Val(strPOTypes) = 900012, "Received", "Shipped") & ", Hold)~98" _
                        & "|Open POs~97|All~99"
                    SetDropDownList(5, "Status", strValue)
                    '----------------------------------------------------------------------
                    If Val(strPOTypes) = 900012 Then
                        strValue = "All~0|Not Received~1|Receiving Started~2|Balance to Receive~4|Part Received~3|Short Received~7|Completely Received~9"
                        SetDropDownList(6, "Receipt Status", strValue)
                    Else
                        strValue = "All~0|Not Shipped~1|Shipment Started~2|Balance to Ship~4|Part Shipped~3|Short Shipped~7|Completely Shipped~9"
                        SetDropDownList(6, "Ship Status", strValue)
                    End If
                    '----------------------------------------------------------------------

                    If blnColorCode Then SetDropDownList(7, "Color Code", "All~0|Red~1|Yellow~2|Green~3")
                    SetDropDownList(8, "PO Level", "All~|" + GetGenDef("350", "recEnable=1"))
                    'SetDropDownList(10, "Fiscal Year", "All~|" & GetFiscalYear())
                    'SetDropDownList(11, "Item", "All~0|New~1|Repeat~2")

                    '----------------------------------------------------------------------
                    SetDropDownList(9, "Search", "Activity~31|PO~11|Item~21|All~0")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strValue = "Activity Dates|Latest Delivery Date|Department|||Buyer PO Date|Vendor Refrence No|Qty"
                    If blnShowCommercialInfo Then
                        strValue &= "|Price|Value"
                    Else : strValue &= "||"
                    End If
                    strValue &= "||SKU No.|Item Description|Final Status|Sub Total|Grand Total|Item Remarks|PO Remarks"
                    'setChktCaption(strValue)
                    '----------------------------------------------------------------------

                    strValue = ""
                    If Val(strPOTypes) = 900012 Then
                        strValue &= "Company~1|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    Else
                        strValue &= "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                        If intExporterMode = 2 Then
                            strValue &= "|Company~11"
                        Else
                            strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                        End If
                    End If
                    'Hide |Base Material Category~51|Base Material~52  Becacuse Not Required
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                        & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38" _
                        & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                        & "|Production Route~53|Composition~54" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                        & "|Order Type~56|PO Level~57|Color Code~58|Customer Group~78|Vendor Group~79"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    'SetDropDownList(15, "Row Data 4", "None~0|Order Booking~1|Original Delivery Date~11|Latest Delivery Date~12|Shipment Date~31|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "~6")
                    'SetDropDownList(16, "Value", "Balance to Ship~0|Shipped~1|Order~2")
                    '----------------------------------------------------------------------
                    'If blnPOItemVisibility Then SetDropDownList(18, "Visibility", GetPOItemVisibility())
                    'SetDropDownList(19, "Report Types", "MRP VS Production~0|MRP VS Process~1")
                    'Right Option
                    If Val(strPOTypes) = 900012 Then
                        strSelCriteria = "Company|791~Vendor|232~Buyer|231|H~Department|10|H~Customer Country|2071|H" & _
                            "~Vendor Contact|233~Vendor Country|2072~Vendor Zone|15"
                    Else
                        strSelCriteria = "Customer|230" & _
                            "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15"
                    End If
                    'Hide ~Base Material Category|215~Base Material|900 Becacuse Not Required
                    'strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                    '    "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                    '    "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                    '    "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                    '    "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                    '    "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251" & _
                    '    "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                    '    "~Production Route|229~Composition|237" & _
                    '    "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                    '    "~Ship Via|225~Port of Loading|240~Port of Discharge|240~Size Group|257~Project Name|799"


                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                       "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247" & _
                       "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "|248" & _
                       "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "|249" & _
                       "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "|250" & _
                       "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "|251"


                    '----------------------------------------------------------------------
                    strSelCriteria &= "~Production Activity|343~Process Activity|345"

                Case "MIS_ENQ01"
                    strRepName = SelectionHeading("MIS_ENQ01")
                    SetDropDownList(5, "Enquiry Status", "All~99|Pending~0|Responded~1")
                    'SetDropDownList(2, "Company", GetAssoHeader("91", , "ALL"))
                    strValue = "All~0|Enquiry Date~1"
                    SetDropDownList(3, "Period", strValue)



                    SetDropDownList(4, "Columns", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3")

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    'SetDropDownList(4, "Order Receiving", "Buyer PO Date~2|PO Receipt~1|PO Entry Date~8")

                    '-- RowData1, RowData2, RowData3---------------------------------------
                    strValue = "Customer~150|Country~152|Buyer~151|Enquiry Source~155|Product Category~156|Product Sub-Category~157|Product~158"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    'SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '--------------------------------------
                    SetDropDownList(17, "Report", "Summary~0|Detailed~7")
                    setTextCaption("|||||Search|Search")
                    'setTextCaption("|||||Search|Company Name")

                    strSelCriteria = "Customer|230~Buyer|1020~Country|207~Enquiry Source|1021~Product Category|204~Product Sub Category|205~Product|200"

                Case "MIS_MRP27"                    ' MRP Profitability Report
                    strRepName = "Selection Criteria - MRP Profitability Report"
                    strPOTypes = "900011"
                    strValue = GetPOTypes(strPOTypes)
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    '-- Period-------------------------------------------------------------
                    strValue = "All~0|MRP Date~1|Order Booking - Receipt Period~2"
                    SetDropDownList(3, "Period", strValue)

                    '-- PO Type --------------------------------------------------
                    SetDropDownList(4, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    '-- Customer PO Status ------------------------------------------------                    
                    strValue = "Work In-Progress (Open or On Hold)~0|Open Only (POs as well as Item)~11|On Hold~20" _
                       & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                       & "|Open POs~95|Not Cancelled POs and Items~96" _
                       & "|All~99"
                    SetDropDownList(5, "PO Status", strValue)

                    '-- MRP Status ----------------------------------------------
                    strValue = "All~99|Open~0|Approved~70|Verified~75|On-Hold~20|Closed~65"
                    SetDropDownList(6, "MRP Status", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~2"
                    SetDropDownList(9, "Cell Data", strValue)


                    '-- RowData1, RowData2, RowData3---------------------------------------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|Season~31|Price Term~32" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38|Customer Group~78|Vendor Group~79"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '---------------------------------
                    'blnSelectItemViaAJAX = True

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230~Vendor|232" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~M R|248" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                            "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                            "~Port of Loading|240~Port of Discharge|240~Size Group|257" & _
                           "~Project Name|799"
                    '----------------------------------------------------------------------
                    setTextCaption("||||||Search.")

                Case "MIS_WIP"          ' WIP (Work in Progress) - Production Module
                    strRepName = "Selection Criteria - WIP"
                    strPOTypes = "900011"
                    strValue = GetPOTypes(strPOTypes)
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    '-- Period-------------------------------------------------------------
                    strValue = "All~0|MRP Date~1|Order Booking - Receipt Period~2"
                    SetDropDownList(3, "Period", strValue)

                    '-- PO Type --------------------------------------------------
                    SetDropDownList(4, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    '-- Customer PO Status ------------------------------------------------                    
                    strValue = "Work In-Progress (Open or On Hold)~0|Open Only (POs as well as Item)~11|On Hold~20" _
                       & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                       & "|Open POs~95|Not Cancelled POs and Items~96" _
                       & "|All~99"
                    SetDropDownList(5, "PO Status", strValue)

                    '-- MRP Status ----------------------------------------------
                    strValue = "All~99|Open~0|Approved~70|Verified~75|On-Hold~20|Closed~65"
                    SetDropDownList(6, "MRP Status", strValue)

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~2"
                    SetDropDownList(8, "Cell Data", strValue)


                    '-- RowData1, RowData2, RowData3---------------------------------------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|Season~31|Price Term~32" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38"
                    'SetDropDownList(12, "Row Data 1", strValue)
                    'SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    'SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '--------------------------------------
                    SetDropDownList(9, "Search", "All~0|PO~11|Item~21")
                    'blnSelectItemViaAJAX = True

                    'setTextCaption("||||")
                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230~Vendor|232" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~M R|248" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|224~Shipment Term|220" & _
                            "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                            "~Port of Loading|240~Port of Discharge|240~Size Group|257" & _
                           "~Project Name|799"
                    '----------------------------------------------------------------------

                    '' Item Status Summary Report For Production Module Done By Amit Tiwari On 31-03-2015 
                Case "MISItemStatus"           ' Item/Material Status Summary
                    intExporterMode = CommonFxn.ExporterMode()
                    strRepName = "Selection Criteria - Item Status Summary"
                    '----------------------------------------------------------------------
                    strValue = "All~0|PO Date~1|Invoice Date~2|PO Date Of Creation~3|Invoice Date Of Creation~4|Item Receiving Date~5"
                    SetDropDownList(3, "Period", strValue)

                    'strValue = "Finish Goods~1|Material~2"
                    'SetDropDownList(4, "Types", strValue)

                    strValue = "All~0|MRP Not Generated~1|MRP Generated But Vendor PO Not Raised~2|Vendor PO Raised But Production Activity Not Generated~3" _
                               & "|Vendor PO Raised But Item Not Received~4|Item Received But Invoice Not Generated~5|Item Delivered~6"
                    SetDropDownList(5, "Status", strValue)
                    'SetDropDownList(9, "Search", "VPO Invoice|General Invoice|Vendor PO Invoice|Item|VPO Purchase Order|Vendor PO|Material")
                    SetDropDownList(9, "Search", "Invoice No|Item|Po No")
                    setTextCaption("|||||Search")
                    'SetDropDownList(10, "PO Items", "Any~0|Have Items~1|Have No Items~2")

                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Location~14|Vendor Zone~16"
                    End If
                    strValue &= "|Product Category~36|Product Sub-Category~37|Product~38|Base Material Category~51|Base Material~52|" _
                        & "PO No~39|Invoice No~40|Customer Group~78|Vendor Group~79"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '----------------------------------------------------------------------

                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If

                    strSelCriteria = "Customer|230" & _
                        "~" & IIf(intExporterMode = 2, "Company|791", IIf(intExporterMode = 3, "Exporter|790", "Vendor|232")) & "" & _
                        "~Buyer|231~Department|10~Customer Country|2071" & _
                        "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & "" & _
                        "~Product Category|204~Product Sub Category|200~Product|205" & _
                        "~Material Type|1001~Material Category|789~Currency|6" & _
                        "~Base Material Category|215~Base Material|900"
                    ' "~Supplier|994~Processor|993~Job Worker|995~Production Unit|996~Production Activity|343"
                    '----------------------------------------------------------------------


                Case "MIS_CashReq"                    ' Cash Requirement against SPO, JWO, PRO, IWO
                    strRepName = SelectionHeading("MIS_CashReq")

                    strValue = "Order/Invoice Date~1"
                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(4, "Columns", "Monthly~1|Quarterly~2|Yearly~11|Weekly~3")
                    SetDropDownList(6, "Value", "Order Value~0|Invoice Value~1")

                    strValue = "Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "~0" & _
                        "|Value in " & Trim(CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "~2"
                    SetDropDownList(9, "Cell Data", strValue)

                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, 0, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, 6, intDtFormat)
                    End If
                    '----------------------------------------------------------------------
                    strSelCriteria = "Company|791"

                Case "MIS_MatLoss"                    ' Material Loss Report
                    strRepName = "Selection Criteria - Material Loss Report"
                    strPOTypes = "900011"
                    strValue = GetPOTypes(strPOTypes)
                    IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0

                    '-- Period-------------------------------------------------------------
                    strValue = "All~0|MRP Date~1|Order Booking - Receipt Period~2"
                    SetDropDownList(3, "Period", strValue)

                    ''-- PO Type --------------------------------------------------
                    'SetDropDownList(4, "PO Type", "All~|Intial~1|Repeat~2|Promotional~3")

                    '-- Customer PO Status ------------------------------------------------                    
                    strValue = "Work In-Progress (Open or On Hold)~0|Open Only (POs as well as Item)~11|On Hold~20" _
                       & IIf(IsPOApprovalEnabled, "|Approved~70|Pending~10", "") & "|Closed~65|Cancelled~50" _
                       & "|Open POs~95|Not Cancelled POs and Items~96" _
                       & "|All~99"
                    SetDropDownList(5, "PO Status", strValue)

                    ''-- MRP Status ----------------------------------------------
                    'strValue = "All~99|Open~0|Approved~70|Verified~75|On-Hold~20|Closed~65"
                    'SetDropDownList(6, "MRP Status", strValue)

                    '-- RowData1, RowData2, RowData3---------------------------------------
                    strValue = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6"
                    If intExporterMode = 2 Then
                        strValue &= "|Company~11"
                    Else
                        strValue &= "|Vendor~11|Vendor Contact~12|Vendor Zone~16"
                    End If
                    strValue &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                        & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                        & "|Season~31|Price Term~32" _
                        & "|Product Category~36|Product Sub-Category~37|Product~38|Customer Group~78|Vendor Group~79"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)
                    '--------------------------------------

                    blnSelectMaterialViaAJAX = True

                    setTextCaption("||||")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    If Trim(arrCriteria(2)) = "" Then
                        arrCriteria(2) = CommonFxn.DateCheck.SetADate(1, -6, intDtFormat)
                        arrCriteria(3) = CommonFxn.DateCheck.SetADate(9, -1, intDtFormat)
                    End If
                    intExporterMode = CommonFxn.ExporterMode()
                    strSelCriteria = "Customer|230~Vendor|232" & _
                            "~Buyer|231~Department|10~Customer Country|2071" & _
                            "~Vendor Contact|233" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Country|2072" & IIf(intExporterMode = 2, "|H", "") & "" & _
                            "~Vendor Zone|15" & IIf(intExporterMode = 2, "|H", "") & ""

                    strSelCriteria &= "~Product Category|204~Product Sub Category|200~Product|205" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "|247~M R|248" & _
                            "~Season|203~Currency|6~Price Term|7~Payment Term|220" & _
                            "~Base Material Category|215~Base Material|900~Production Route|229~Composition|237" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "|238" & _
                            "~Port of Loading|240~Port of Discharge|240~Size Group|257" & _
                            "~" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "|973"
                    '----------------------------------------------------------------------
                Case "MIS_CASHFLOWCOMP"
                    strRepName = "Selection Criteria - Company Cash Flow"
                    SetDropDownList(2, "Company", GetAssoHeader("91"))
                    SetDropDownList(3, "Fiscal Year", GetFiscalYear())
                    strValue = "Jan~01|Feb~02|Mar~03|Apr~04|May~05|Jun~06|July~07|Aug~08|Sept~09|Oct~10|Nov~11|Desc~12"
                    SetDropDownList(5, "Month", strValue)
                    '----------------------------------------------------------------------
                Case "MIS_CASHFLOWAGENT"
                    strRepName = "Selection Criteria - Agen Cash Flow"
                    SetDropDownList(2, "Agent", GetAssoHeader("21"))
                    SetDropDownList(3, "Fiscal Year", GetFiscalYear())
                    strValue = "Jan~01|Feb~02|Mar~03|Apr~04|May~05|Jun~06|July~07|Aug~08|Sept~09|Oct~10|Nov~11|Desc~12"
                    SetDropDownList(5, "Month", strValue)

                Case "MIS_TaskToDo"  ' Task To Do
                    strRepName = SelectionHeading("MIS_TaskToDo")
                    strValue = "Task To Do + Quality Inspection~0|Task To Do~1|Quality Inspection~2"
                    SetDropDownList(2, "Report", strValue)
                    strValue = "All~0|Task Date/Inspection Date~1"
                    SetDropDownList(3, "Period", strValue)
                    SetDropDownList(4, "Task Category", "All~99|" + GetGenDef("048", "recEnable=1"))

                    '-- RowData1, RowData2, RowData3---------------------------------------
                    strValue = "Customer~1|Department~2|Customer Country~6|Task~7|User~8"
                    SetDropDownList(12, "Row Data 1", strValue)
                    SetDropDownList(13, "Row Data 2", "None~0|" & strValue)
                    SetDropDownList(14, "Row Data 3", "None~0|" & strValue)

                    'setTextCaption("||||||Search")
                    setChktCaption("Employee wise breakup")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")
                    strSelCriteria = "Customer|230~Department|10~Task|1056" & IIf(CommonFxn.GetOption("301092025"), "~User|36", "")

                Case "MIS_ST"  ' Shipment Tracking Graphical Report (Indian Inc)

                    ''----------------------------------------------------------------------
                    strRepName = "Selection Criteria - Shipment Tracking Graphical Report"

                    strValue = "All~0|Date of Invoice~1|Date of Good Received~2|Date of Document Received~3" _
                        & "|AWB/BL Date~25|ETD~21|ETA~22|Sailed Out~23|In-store~24" _
                        & "|Document Sent Date~34|Document Receiving Date~35|Payment Date~36" _
                        & "|Date Modified~98|Date of Creation~99"

                    SetDropDownList(3, "Period", strValue)

                    SetDropDownList(6, "Status", "Open Invoices (Not Sailed Out Or Not available in system)~0|" & _
                                    "Open Invoices (Not Sailed Out)~1|Open Invoices (Not available in system)~2|Sailed Out~3|All~99")
                    'SetDropDownList(7, "Stage", "All~|" + GetGenDef("610", "recEnable=1"))

                    setTextCaption("|||||Search")
                    SetDatePicker("|For the Period|to", "|dd/MM/yyyy|dd/MM/yyyy")

                    ''----------------------------------------------------------------------
                    strSelCriteria = "Customer|" & IIf(CommonFxn.CustomerMode() > 1, "792", "230") _
                        & "~" & IIf(CommonFxn.ExporterMode() > 1, "Exporter|790", "Vendor|232") _
                        & "~Port of Loading|240~Port of Discharge|240~Payment Term|224~Ship Via|225"

                Case Else
                    strRepName = "Feature not Implemented yet"
            End Select
        End Sub
#End Region

#Region " Existing Configuratins "
        Private Sub FillExistDetails()
            Dim intLoop, intDays As Integer
            Dim strQry As String
            Dim blnDateCVaption As Boolean

            If strURepID = "" Then Exit Sub

            strQry = "Select ISNULL(DateCaptionValue,'') As DateCaptionValue, pRowID, RepName As ReportName, " & _
                " ReportString, ReportText, MoreCriteria, UserDtFormat, ReportFooter, recDt " & _
                " From UserReports Where pRowID = '" & strURepID & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Then Exit Sub

            strSubCaption = ds.Tables(0).Rows(0).Item("ReportName") & " on " & ds.Tables(0).Rows(0).Item("recDT")
            strURepName = Trim(ds.Tables(0).Rows(0).Item("ReportName"))
            strDefValue = Trim(ds.Tables(0).Rows(0).Item("ReportString"))
            strSetText = Trim(ds.Tables(0).Rows(0).Item("ReportText"))      ' Trim(Request("ReportText"))
            strMoreCriteria = Trim(ds.Tables(0).Rows(0).Item("MoreCriteria"))     ' Trim(Request("MoreCriteria"))
            strReportFooter = Trim(ds.Tables(0).Rows(0).Item("ReportFooter"))     ' Trim(Request("ReportFooter"))

            arrCriteria = strDefValue.Split("|")
            If arrCriteria.Length < 120 Then ReDim Preserve arrCriteria(119)

            arrMoreCriteria = strMoreCriteria.Split("|")
            If arrMoreCriteria.Length < 10 Then ReDim Preserve arrMoreCriteria(9)

            strDefValue = ""
            intDays = DateDiff(DateInterval.Day, ds.Tables(0).Rows(0).Item("recDT"), Now)
            For intLoop = 0 To arrCriteria.Length - 1
                If intLoop > 0 And intLoop < 4 Then
                    blnDateCVaption = False
                    If Trim(ds.Tables(0).Rows(0).Item("DateCaptionValue")) <> "" Then
                        If Mid(ds.Tables(0).Rows(0).Item("DateCaptionValue"), intLoop, 1) = "1" Then blnDateCVaption = True
                        If blnDateCVaption Then
                            arrCriteria(intLoop) = CommonFxn.DateCheck.ChangeDateFormat(arrCriteria(intLoop), ds.Tables(0).Rows(0).Item("UserDtFormat"), intDtFormat, intDays)
                        End If
                    End If
                End If
                strDefValue &= IIf(Trim(strDefValue) <> "", "|", "") & arrCriteria(intLoop)
            Next

        End Sub
        Private Sub LoadLastDetails()
            Dim strQry As String

            If strRepID = "MIS082" Then
                strQry = "Select ParamInfo, ParamText, MoreCriteria From UserSelectionConfig " & _
                    " Where RepID = 'MIS081' And UserID  = '" & CommonFxn.User.ID & "' "
            Else
                strQry = "Select ParamInfo, ParamText, MoreCriteria From UserSelectionConfig " & _
                    " Where RepID = '" & strRepID & "' And UserID  = '" & CommonFxn.User.ID & "' "
            End If
            ds = CommonFxn.GetData(strQry)

            If IsNothing(ds) Then Exit Sub
            If ds.Tables(0).Rows.Count < 1 Then Exit Sub
            strDefValue = Trim(ds.Tables(0).Rows(0).Item("ParamInfo"))
            strSetText = Trim(ds.Tables(0).Rows(0).Item("ParamText"))
            If Trim(strMoreCriteria) = "" Then strMoreCriteria = ds.Tables(0).Rows(0).Item("MoreCriteria")

            intSkipSelection = 1

        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveLastDetails(ByVal strJsRepID As String, ByVal strJsParamInfo As String, ByVal strJsParamText As String, ByVal strMoreCriteria As String) As Int16
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Not FrontObject.SaveUserSelection(strJsRepID, strJsParamInfo, strJsParamText, strMoreCriteria) Then Return -1
            Return 0
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveUserReportsDetails(ByVal strJsURepID As String, ByVal strJsParamInfo As String, ByVal strJsParamText As String, ByVal strMoreCriteria As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            Dim strQry As String

            strQry = "UPDATE UserReports SET " & _
                " ReportString = '" & Replace(strJsParamInfo, "'", "''") & "', " & _
                " ReportText = '" & Replace(strJsParamText, "'", "''") & "', " & _
                " MoreCriteria = '" & Replace(strMoreCriteria, "'", "''") & "', " & _
                " recDt = getdate() " & _
                " WHERE pRowID = '" & strJsURepID & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Error. Could not update."
            Return ""
        End Function
#End Region

#Region " Get Data & Set Object ( DATA AUDIT REPORT COMBO BOX )"
        Private Function GetUserString() As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetUserString = ""

            strQry = " select pUserID, UserName from UserMaster Order By UserName"
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetUserString &= IIf(Trim(GetUserString) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("UserName") & "~" & dsTemp.Tables(0).Rows(i).Item("pUserID")
                Next
            End If
        End Function

        'Pooja [29-Aug-2007]
        'Purpose : Creation
        'Description : Fetching the all of Option Names and Id's from Option Table. 
        Private Function GetOptionString() As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetOptionString = ""

            strQry = " Select mnu.OptionName, mnu.OptionID " & _
                     " From sysMenu mnu " & _
                     " Inner Join OptionTable opt on opt.OptionID = mnu.OptionID " & _
                     " Where Substring(mnu.OptionID,1,6) " & _
                     " 	in (Select Substring(ur.OptionID,1,6) From UserRight ur " & _
                     " 		Where UserID = '" & CommonFxn.User.ID & "' And Substring(ur.OptionID,1,6) = Substring(mnu.OptionID,1,6)) " & _
                     " AND mnu.OptionName Not Like 'Data Audit' " & _
                     " ORDER BY mnu.OptionName, mnu.OptionID "
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetOptionString &= IIf(Trim(GetOptionString) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("OptionName") & "~" & dsTemp.Tables(0).Rows(i).Item("OptionID")
                Next
            End If
        End Function

        'Pooja [29-Aug-2007]
        'Purpose : Creation
        'Description : Creating Group Radio Boxes . 
        'Private Sub setRadioCaption(Optional ByVal strsetRadioCaption As String = "")
        '    strRadioCaption = strsetRadioCaption.Split("|")
        '    If strRadioCaption.Length < 21 Then ReDim Preserve strRadioCaption(20)
        'End Sub
        Private Function GetSysData(ByVal GenID As String, ByVal MainID As String) As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetSysData = ""
            strQry = "  Select sys.GenID +'^'+ sys.MainID +'^'+ sys.SubID As pGenRowID, ISNULL(ur.SubDescr,sys.SubDescr) + ' Not Uploaded' As MainDescr " & _
             " From sysData22 sys " & _
             " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
             " Where Convert(int, sys.GenID) in (" & GenID & ")   And sys.MainID in (" & MainID & ")    " & _
             " Order by pGenRowID "

            dsTemp = CommonFxn.GetData(strQry)
            Dim i As Integer
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetSysData &= IIf(Trim(GetSysData) <> "", "|", "") _
                        & dsTemp.Tables(0).Rows(i).Item("MainDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("pGenRowID")
                Next
            End If
        End Function
#End Region

#Region " Get Data "
        Private Function GetTNAString(ByVal strTnAType As String) As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetTNAString = ""

            strQry = " Select pRowID pGenRowID, ActivityDescr MainDescr From TnAMst " & _
                " Where TnAType='" & strTnAType & "' And CommunityID='" & strCommunityID & "' And recEnable = 1 Order by SeqNo"
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetTNAString &= IIf(Trim(GetTNAString) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("MainDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("pGenRowID")
                Next
            End If
        End Function
        Private Function GetPOItemVisibility() As String
            Dim strVal, strValue As String
            strValue = "All~0"
            For intLoop = 0 To Val(CommonFxn.GetValidationValue(10))
                strVal = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & (51 + intLoop)))
                If Trim(strVal) = "" Then strVal = "Visibility " & (intLoop)
                strValue &= "|" & strVal & "~" & (intLoop + 1)
            Next
            Return strValue
        End Function
        Private Function GetPOstatus(ByVal strGenID As String) As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetPOstatus = ""

            strQry = " Select MainID pGenRowID, MainDescr from Sysdata22 " & _
                " Where GenID = '" & strGenID & "' "
            If Trim(strGenID) = "70" Then
                strQry &= "And numval1 = 1 "
            End If
            strQry &= "Order by MainID"
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetPOstatus &= IIf(Trim(GetPOstatus) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("MainDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("pGenRowID")
                Next
            End If
        End Function
        Private Function GetPOAdvancePaymentMode() As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetPOAdvancePaymentMode = ""

            strQry = " Select MainID, pGenRowID, MainDescr from GenMst " & _
                " Where GenID = '110' " & _
                " Order by MainID"
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetPOAdvancePaymentMode &= IIf(Trim(GetPOAdvancePaymentMode) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("MainDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("pGenRowID")
                Next
            End If
        End Function
        Private Function GetInspectionActivity() As String
            Dim strQry As String
            Dim dsTemp As DataSet
            GetInspectionActivity = ""

            ' Load Activities 
            strQry = " Select '045' + '@' + pGenRowID As pGenRowID, MainDescr As MainDescr " & _
                " From GenMst Where GenID = '045' And recEnable = 1 And LocID='SYS' " & _
                " Order by pGenRowID Desc "
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetInspectionActivity &= IIf(Trim(GetInspectionActivity) <> "", "|", "") _
                                & dsTemp.Tables(0).Rows(i).Item("MainDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("pGenRowID")
                Next
            End If
        End Function
        Private Function GetActivityAndTaskToDo() As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetActivityAndTaskToDo = ""

            ' Load Option for ALL PO Activities
            strQry = " Select '045' + '@' As pGenRowID, 'All PO Activities' As MainDescr "

            ' Load Activities 
            strQry &= "      UNION           " & _
                " Select '045' + '@' + pGenRowID As pGenRowID, MainDescr As MainDescr " & _
                " From GenMst Where GenID = '045' And recEnable = 1 And LocID='SYS' "

            ' Load Option for ALL Task to-do
            strQry &= "      UNION           " & _
                " Select '048' + '@' As pGenRowID, 'All Task to-do' As MainDescr "

            ' Load Task to-do
            strQry &= IIf(Trim(strQry) = "", "", " UNION ") & _
                " Select '048' + '@' + pGenRowID As pGenRowID, MainDescr As MainDescr " & _
                " From GenMst Where GenID = '048' And recEnable = 1 And numVal1 = 1 "
            strQry &= "Order by pGenRowID"
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetActivityAndTaskToDo &= IIf(Trim(GetActivityAndTaskToDo) <> "", "|", "") _
                        & dsTemp.Tables(0).Rows(i).Item("MainDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("pGenRowID")
                Next
            End If
        End Function
        Private Function GetGenDef(ByVal strGenID As String, ByVal strFilter As String, Optional ByVal strOrderby As String = "") As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetGenDef = ""
            strQry = " Select pGenRowID As pGenRowID, MainDescr As MainDescr " & _
                " From GenMst Where GenID = " & strGenID & " "
            If Trim(strFilter) <> "" Then strQry &= " And " & strFilter
            strQry &= "Order by " & IIf(Trim(strOrderby) = "", "pGenRowID", strOrderby)
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetGenDef &= IIf(Trim(GetGenDef) <> "", "|", "") _
                        & dsTemp.Tables(0).Rows(i).Item("MainDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("pGenRowID")
                Next
            End If
        End Function
        Private Function GetAssoHeader(ByVal strAssoType As String, Optional ByVal strFilter As String = "", Optional ByVal strNoneItem As String = "") As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetAssoHeader = ""
            strQry = " Select pRowID, DisplayName, 1 as recType " & _
                " From AssoHeader where AssociateTypeID = '" & Trim(strAssoType) & "' "
            If Trim(strFilter) <> "" Then strQry &= " And " & strFilter
            If Trim(strNoneItem) <> "" Then
                strQry &= " UNION Select '', '" & Trim(strNoneItem) & "', 0 "
            End If

            strQry &= "Order by recType, DisplayName "
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetAssoHeader &= IIf(Trim(GetAssoHeader) <> "", "|", "") _
                        & dsTemp.Tables(0).Rows(i).Item("DisplayName") & "~" & dsTemp.Tables(0).Rows(i).Item("pRowID")
                Next
            End If
        End Function
        Private Function GetTnaActivity(ByVal strGenID As String, Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "") As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetTnaActivity = ""

            strQry = " Select pGenRowID, " & IIf(Trim(strSelect) = "", "MainDescr", strSelect) & " As MainDescr " & _
            " From GenMst Where GenID = '" & strGenID & "' And recEnable = 1 "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "


            strQry &= "Order by pGenRowID"
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetTnaActivity &= IIf(Trim(GetTnaActivity) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("MainDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("pGenRowID")
                Next
            End If
        End Function
        Private Function GetGroupActivity(ByVal strGenID As String, Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strAppendDescr As String = "") As String
            Dim strQry As String
            Dim dsTemp As DataSet
            Dim i As Int16

            GetGroupActivity = ""

            strQry = " Select gdActivity.pGenRowID, " & IIf(Trim(strSelect) = "", "gdActivity.MainDescr", strSelect) & " As MainDescr " & _
            " From GenMst gdActivity " & _
            " Inner JOin GenMst gdCrActivity On gdCrActivity.pGenRowID = gdActivity.chrVal3 And gdCrActivity.numVal3 = 1" & _
            " Where gdActivity.GenID = '" & strGenID & "' And gdActivity.recEnable = 1 And gdActivity.chrVal3 <> '' " & _
            " And Exists(Select * From GroupTestingLog Where ActivityID = gdActivity.pGenRowID) "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

            strQry &= " Union "

            strQry &= " Select gdActivity.pGenRowID, " & IIf(Trim(strSelect) = "", "gdActivity.MainDescr", strSelect) & " As MainDescr " & _
            " From GenMst gdActivity " & _
            " Where gdActivity.GenID = '" & strGenID & "' And gdActivity.recEnable = 1 And gdActivity.numVal3 = 1 " & _
            " And Exists(Select * From GroupTestingLog Where ActivityID = gdActivity.pGenRowID) "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

            strQry &= "Order by pGenRowID"
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetGroupActivity &= IIf(Trim(GetGroupActivity) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("MainDescr") & " " & strAppendDescr & "~" & dsTemp.Tables(0).Rows(i).Item("pGenRowID")
                Next
            End If
        End Function
        Private Function GetTemDtl(ByVal strUserUD As String) As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetTemDtl = "" : arrTeam = "" : strTeam = ""

            strQry = " Select TeamHdr.TeamDescr, TeamHdr.pRowID " & _
                    " From TeamDtl " & _
                    " Left Join TeamHdr On TeamHdr.pRowID = TeamDtl.TeamHdrID " & _
                    " Where TeamDtl.UserID  = '" & CommonFxn.User.ID & "' " & _
                    " Order by TeamDescr"
            dsTemp = CommonFxn.GetData(strQry)

            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    arrTeam &= IIf(Trim(GetTemDtl) <> "", ",", "") & " '" & dsTemp.Tables(0).Rows(i).Item("pRowID") & "'"
                    GetTemDtl &= IIf(Trim(GetTemDtl) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("TeamDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("pRowID")
                Next

                If arrTeam.Length > 0 Then
                    GetSubTemDtl(arrTeam)
                End If
            End If
        End Function
        Private Function GetSubTemDtl(ByVal strSubTeamID As String) As String
            Dim strQry, strUserType, GetSubMRTem, GetSubQRTem, GetSubLRTem, GetSubQPATem As String
            Dim dsTemp As DataSet

            GetSubTemDtl = "" : strUserType = ""
            GetSubMRTem = "" : GetSubQRTem = "" : GetSubLRTem = "" : GetSubQPATem = ""

            If strSubTeamID.Length > 0 Then
                strQry = "Select Distinct TeamDtl.UserID, US.UserName, TeamDtl.UserType " & _
                         " From  TeamDtl " & _
                         " Inner Join UserMaster US On US.pUserID = TeamDtl.UserID " & _
                         " Where TeamHdrID IN (" & strSubTeamID & " ) " & _
                         " Order by TeamDtl.UserType "
                dsTemp = CommonFxn.GetData(strQry)

                If dsTemp.Tables(0).Rows.Count > 0 Then
                    For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                        If dsTemp.Tables(0).Rows(i).Item("UserType") = "01" Then
                            GetSubMRTem &= IIf(Trim(GetSubMRTem) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("UserName") & "~" & dsTemp.Tables(0).Rows(i).Item("UserID")
                        End If
                        If dsTemp.Tables(0).Rows(i).Item("UserType") = "02" Then
                            GetSubLRTem &= IIf(Trim(GetSubLRTem) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("UserName") & "~" & dsTemp.Tables(0).Rows(i).Item("UserID")
                        End If
                        If dsTemp.Tables(0).Rows(i).Item("UserType") = "03" Then
                            GetSubQRTem &= IIf(Trim(GetSubQRTem) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("UserName") & "~" & dsTemp.Tables(0).Rows(i).Item("UserID")
                        End If
                        If dsTemp.Tables(0).Rows(i).Item("UserType") = "04" Then
                            GetSubQPATem &= IIf(Trim(GetSubQPATem) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("UserName") & "~" & dsTemp.Tables(0).Rows(i).Item("UserID")
                        End If
                    Next
                    If GetSubMRTem <> "" Then SetDropDownList(14, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")), GetSubMRTem)
                    If GetSubLRTem <> "" Then SetDropDownList(15, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")), GetSubLRTem)
                    If GetSubQRTem <> "" Then SetDropDownList(16, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")), GetSubQRTem)
                    If GetSubQPATem <> "" Then SetDropDownList(17, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")), GetSubQPATem)

                End If
            End If
        End Function
        Private Function getCustomerData(ByVal strGenId As String, ByVal strAssociateTypeID As String, Optional ByVal strOrderBy As String = "") As String
            Dim strQry As String
            Dim dsTemp As DataSet
            getCustomerData = ""
            strQry = " Select SubID, SubDescr, MainDescr from SysData22 " & _
                      " Where GenID ='" & strGenId & "' And MainID = '" & strAssociateTypeID & "' " & _
                     " Order by " & IIf(Trim(strOrderBy) = "", "SubDescr", strOrderBy) & " "
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    getCustomerData &= IIf(Trim(getCustomerData) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("SubDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("SubID")
                Next
            End If
        End Function
        Private Function getUDPData(ByVal strGenMainId As String) As String
            Dim strQry As String
            Dim dsTemp As DataSet
            getUDPData = ""
            strQry = " Select ISNULL(GM.pGenRowID,'') as pGenRowID, " & _
            " ISNULL(GM.MainID,'') as UDPType,  ISNULL(GM.MainDescr,'') as Type, " & _
            " ISNULL(GM.SubDescr,'') as UDPDescr " & _
            " From GenMst GM Where GM.GenID='310' And GM.recEnable = 1 And GM.MainID = '" & strGenMainId & "'  "
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    getUDPData &= IIf(Trim(getUDPData) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("UDPDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("pGenRowID")
                Next
            End If
        End Function
        Private Function LoadTNAType(Optional ByVal blnIncludeSampling As Boolean = False) As String
            Dim strPOType As String
            Dim strQry As String
            Dim dsTemp As DataSet

            LoadTNAType = ""

            strPOType = FrontObject.RetrieveInfo("AssoHeader", "pRowID = '" & strCommunityID & "'", "POType")

            strQry = " Select MainID, MainDescr From Sysdata22 " & _
                " Where ( (GenID = '52' And MainID in (" & strPOType & ")) "
            If blnIncludeSampling Then strQry &= " Or ( GenID = '51' and MainID='56') "
            strQry &= ") Order by MainID "
            dsTemp = CommonFxn.GetData(strQry)

            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    LoadTNAType &= IIf(Trim(LoadTNAType) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("MainDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("MainID")
                Next
            End If
        End Function
        Private Function LoadExceptionType() As String
            LoadExceptionType = "Overdue (Targeted till yesterday)" _
                & "|To-do (Targeted till tomorrow)" _
                & "|Not Planned (Targets not defined)" _
                & "|Recently Done (Completed in past 2 days)" _
                & "|Delayed Completed"
        End Function
        Private Function GetAuditType() As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetAuditType = ""

            strQry = " Select MainID, MainDescr from Sysdata22 " & _
                " Where GeniD = '17' " & _
                " Order by MainDescr "

            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                    GetAuditType &= IIf(Trim(GetAuditType) <> "", "|", "") & dsTemp.Tables(0).Rows(i).Item("MainDescr") & "~" & dsTemp.Tables(0).Rows(i).Item("MainID")
                Next
            End If
        End Function
        Private Function GetFiscalYear() As String
            Dim strQry As String
            Dim dsTemp As DataSet

            GetFiscalYear = ""

            strQry = " Select pRowID, YearName From FinancialYear Order by FromDate Desc, ToDate Desc "

            dsTemp = CommonFxn.GetData(strQry)
            For i = 0 To dsTemp.Tables(0).Rows.Count - 1
                GetFiscalYear &= IIf(Trim(GetFiscalYear) <> "", "|", "") _
                    & dsTemp.Tables(0).Rows(i).Item("YearName") & "~" & dsTemp.Tables(0).Rows(i).Item("pRowID")
            Next
        End Function




        Private Function GetAgentCriteria() As String
            Dim dtPOTypes As DataTable

            ' --------------------------------------------------------
            dtPOTypes = CommonFxn.LoadAgentType(CommonFxn.User.ID)
            If dtPOTypes.Rows.Count < 1 Then
                dtPOTypes = CommonFxn.LoadAgentType()
                If dtPOTypes.Rows.Count < 2 Then Return ""
            End If
            ' --------------------------------------------------------

            GetAgentCriteria = ""
            If dtPOTypes.Rows.Count > 1 Then
                For i = 0 To dtPOTypes.Rows.Count - 1
                    GetAgentCriteria &= IIf(Trim(GetAgentCriteria) <> "", "|", "") _
                        & dtPOTypes.Rows(i).Item("OptionName") & "~" & dtPOTypes.Rows(i).Item("OptionID")
                Next
            End If

        End Function


        Private Function GetAgentCommissionCriteria() As String
            Dim dtPOTypes As DataTable

            ' --------------------------------------------------------
            dtPOTypes = CommonFxn.LoadAgentCommissionType(CommonFxn.User.ID)
            If dtPOTypes.Rows.Count < 1 Then
                dtPOTypes = CommonFxn.LoadAgentType()
                If dtPOTypes.Rows.Count < 2 Then Return ""
            End If
            ' --------------------------------------------------------

            GetAgentCommissionCriteria = ""
            If dtPOTypes.Rows.Count > 1 Then
                For i = 0 To dtPOTypes.Rows.Count - 1
                    GetAgentCommissionCriteria &= IIf(Trim(GetAgentCommissionCriteria) <> "", "|", "") _
                        & dtPOTypes.Rows(i).Item("OptionName") & "~" & dtPOTypes.Rows(i).Item("OptionID")
                Next
            End If
            ' & str0POTypes

        End Function

        Private Function GetAgentCommissionCriteriaReport() As String
            Dim dtPOTypes As DataTable

            ' --------------------------------------------------------
            dtPOTypes = CommonFxn.LoadAgentAgentReport(CommonFxn.User.ID)
            If dtPOTypes.Rows.Count < 1 Then
                dtPOTypes = CommonFxn.LoadAgentAgentReport()
                If dtPOTypes.Rows.Count < 2 Then Return ""
            End If
            ' --------------------------------------------------------

            GetAgentCommissionCriteriaReport = ""
            If dtPOTypes.Rows.Count > 1 Then
                For i = 0 To dtPOTypes.Rows.Count - 1
                    GetAgentCommissionCriteriaReport &= IIf(Trim(GetAgentCommissionCriteriaReport) <> "", "|", "") _
                        & dtPOTypes.Rows(i).Item("OptionName") & "~" & dtPOTypes.Rows(i).Item("OptionID")
                Next
            End If
            ' & str0POTypes

        End Function

        Private Function GetAgentTransactionsCriteria() As String
            Dim dtPOTypes As DataTable

            ' --------------------------------------------------------
            dtPOTypes = CommonFxn.LoadAgentTransactions(CommonFxn.User.ID)
            If dtPOTypes.Rows.Count < 0 Then
                dtPOTypes = CommonFxn.LoadAgentType()
                If dtPOTypes.Rows.Count < 2 Then Return ""
            End If
            ' --------------------------------------------------------

            GetAgentTransactionsCriteria = ""
            If dtPOTypes.Rows.Count > 0 Then
                For i = 0 To dtPOTypes.Rows.Count - 1
                    GetAgentTransactionsCriteria &= IIf(Trim(GetAgentTransactionsCriteria) <> "", "|", "") _
                        & dtPOTypes.Rows(i).Item("OptionName") & "~" & dtPOTypes.Rows(i).Item("OptionID")
                Next
            End If
            ' & str0POTypes

        End Function
        Private Function GetPOTypes(ByVal str0POTypes As String) As String
            Dim dtPOTypes As DataTable

            ' --------------------------------------------------------
            dtPOTypes = CommonFxn.LoadPOTypes(str0POTypes, CommonFxn.User.ID)
            If dtPOTypes.Rows.Count < 1 Then
                dtPOTypes = CommonFxn.LoadPOTypes(str0POTypes)
                If dtPOTypes.Rows.Count < 2 Then Return ""
            End If
            ' --------------------------------------------------------

            GetPOTypes = ""
            If dtPOTypes.Rows.Count > 1 Then GetPOTypes = "ALL~" ' & str0POTypes
            For i = 0 To dtPOTypes.Rows.Count - 1
                GetPOTypes &= IIf(Trim(GetPOTypes) <> "", "|", "") _
                    & dtPOTypes.Rows(i).Item("OptionName") & "~" & dtPOTypes.Rows(i).Item("OptionID")
            Next
        End Function
        Private Function GetMISFormatTypes() As String
            Dim dtMISTypes As DataTable

            ' --------------------------------------------------------
            dtMISTypes = CommonFxn.GetData("Select Distinct FormatID, FormatName From ReportConfig217").Tables(0)
            If dtMISTypes.Rows.Count < 1 Then Return ""
            ' --------------------------------------------------------

            GetMISFormatTypes = ""
            If dtMISTypes.Rows.Count > 0 Then
                For i = 0 To dtMISTypes.Rows.Count - 1
                    GetMISFormatTypes &= IIf(Trim(GetMISFormatTypes) <> "", "|", "") _
                        & dtMISTypes.Rows(i).Item("FormatName") & "~" & dtMISTypes.Rows(i).Item("FormatID")
                Next
            End If
        End Function
        Private Function StockTransTypes(Optional ByVal strMatrialType As String = "") As String
            Dim dtPOTypes As DataTable

            ' --------------------------------------------------------
            dtPOTypes = CommonFxn.LoadStockTransTypes(CommonFxn.User.ID, "", strMatrialType)
            If dtPOTypes.Rows.Count < 1 Then
                dtPOTypes = CommonFxn.LoadStockTransTypes()
            End If
            ' --------------------------------------------------------

            StockTransTypes = ""
            If dtPOTypes.Rows.Count > 1 Then StockTransTypes = "ALL~"
            For i = 0 To dtPOTypes.Rows.Count - 1
                StockTransTypes &= IIf(Trim(StockTransTypes) <> "", "|", "") _
                    & dtPOTypes.Rows(i).Item("OptionName") & "~" & dtPOTypes.Rows(i).Item("OptionID")
            Next
        End Function

#End Region

#Region " Set Objects "
        Private Sub SetDropDownList(ByVal intCbo As Int16, Optional ByVal strCboItemCaption As String = "", Optional ByVal strCboItemValue As String = "")
            strCboCaption(intCbo) = strCboItemCaption
            strCboVal(intCbo) = strCboItemValue
        End Sub
        Private Sub setTextCaption(Optional ByVal strsettxtCaption As String = "", Optional ByVal strDataType As String = "")
            strtxtCaption = strsettxtCaption.Split("|")
            strtxtDataType = strDataType.Split("|")
            If strtxtCaption.Length < 10 Then ReDim Preserve strtxtCaption(10)
            If strtxtDataType.Length < strtxtCaption.Length Then ReDim Preserve strtxtDataType(strtxtCaption.Length - 1)
        End Sub
        Private Sub setChktCaption(Optional ByVal strsetchkCaption As String = "")
            strChkCaption = strsetchkCaption.Split("|")
            If strChkCaption.Length < 21 Then ReDim Preserve strChkCaption(20)
        End Sub
        Private Sub SetDatePicker(Optional ByVal strCaptionText As String = "", Optional ByVal SetDateFormat As String = "", Optional ByVal SetDateValidation As String = "1111")
            Dim strCaptionArr() As String
            Dim ijk As Int16

            strDateCaptionText = strCaptionText

            strCaptionArr = strCaptionText.Split("|")
            If strCaptionArr.Length < 4 Then ReDim Preserve strCaptionArr(3)

            For ijk = 0 To strCaptionArr.Length - 1
                strDateCaption(ijk) = Trim(strCaptionArr(ijk))
                strDateVal(ijk) = Val(Mid(SetDateValidation, ijk + 1, 1))
            Next

            'strCaptionArr = SetDateFormat.Split("|")
            'If strCaptionArr.Length < 4 Then ReDim Preserve strCaptionArr(3)
            ''If Trim(strDateVal(0)) = "" Then strDateVal(0) = Format(Now, strCaptionArr(0))
            'If Trim(strDateVal(1)) = "" Then
            '    strDateVal(1) = "1/4/" & Format(Val(Format(Now, "yyyy")) - IIf(Val(Format(Now, "MM")) > 3, 0, 1), "0000")
            'End If
            'If Trim(strDateVal(2)) = "" Then strDateVal(2) = Format(Now, strCaptionArr(2))
            'If Trim(strDateVal(3)) = "" Then strDateVal(3) = Format(Now, strCaptionArr(3))

        End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayForm()
            Dim intTxtCount As Integer
            Dim strValue, arrCboVal(), arrValCnt() As String
            Dim blnMoreFields As Boolean
            ' Dim arrtxtVal() as string, arrtxtCnt() as string

            ' ========================== Put Table Heading ========================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0' align='Left'>")
            Response.Write("<tr class='GroupHead' height='22'>")
            Response.Write("<td align='left' colspan='2'>&nbsp;" & strRepName & "&nbsp;</td>")
            Response.Write("<td align='right'>&nbsp;")
            If strRepID = "MIS082" Then
                Response.Write("<input class='InputTopButton' onclick='javascript:Help' type='button' value='Help' name='btnHelp' id='btnHelp'>")
                Response.Write("&nbsp;")
            End If
            Response.Write("<input class='InputTopButton' onclick='javascript:SaveData(" & intBehaviour & ")' type='button' value='" & IIf(strRepID = "020", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~16"), "View") & "' name='btnSaveData' id='btnSaveData' />")
            Response.Write("&nbsp;<input class='InputTopButton' onclick='javascript:CloseME()' type='button' value='" & IIf(strRepID = "020", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99"), "Exit") & "' name='btnExit' id='btnExit' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' =====================================================================================

            Response.Write("<tr>")
            Response.Write("<td class='GroupBorderLeft GroupBorderBottom' valign='top' align='left' width='30%'>")
            ' -------------- Selection Criteria -----------------------
            Response.Write("<table width='100%' border='0' bordercolor='red' cellpadding='2'>")

            ' -- Put Combos ---------------------------------------------
            intTxtCount = 4
            For i = 0 To strCboCaption.Length - 1
                If Trim(strCboCaption(i)) = "" AndAlso (i <> 3 Or Trim(strDateCaption(0)) & Trim(strDateCaption(1)) = "") Then Continue For

                blnMoreFields = False
                If i >= 4 And i <= 9 Then
                    blnMoreFields = Trim(strtxtCaption(i - intTxtCount)) <> ""
                ElseIf i = 3 Then
                    blnMoreFields = Trim(strDateCaption(0)) & Trim(strDateCaption(1)) <> ""
                End If

                Response.Write("<tr>")
                ' Put CBO Caption
                Response.Write("<td nowrap width='1%'>&nbsp;")
                If Trim(strCboCaption(i)) <> "" Then
                    Response.Write(strCboCaption(i))
                ElseIf i = 3 And Trim(strDateCaption(0)) & Trim(strDateCaption(1)) <> "" Then
                    Response.Write(IIf(Trim(strDateCaption(1)) <> "", Trim(strDateCaption(1)), Trim(strDateCaption(0))))
                End If
                Response.Write("&nbsp;</td>")

                'Put Combo 
                If Trim(strCboCaption(i)) <> "" Then
                    Response.Write("<td nowrap " & IIf(blnMoreFields, "width='1%'", "width='99%' colspan='2'") & ">")
                    arrCboVal = Split(strCboVal(i), "|")
                    Response.Write("<SELECT style='width:" & IIf(blnMoreFields, "180px", "100%") & "' name='cbo" & (i + 1) & "' id='cbo" & (i + 1) & "' onchange=ResetComboValue(this)>")
                    For j = 0 To UBound(arrCboVal)
                        arrValCnt = Split(arrCboVal(j), "~")
                        If UBound(arrValCnt) < 1 Then
                            Response.Write("<OPTION value ='" & j & "'>" & arrCboVal(j) & "</OPTION>")
                        Else
                            Response.Write("<OPTION " & IIf(j = 0, " selected ", " ") & " value='" & arrValCnt(1) & "'>" & arrValCnt(0) & "</OPTION>")
                        End If
                    Next
                    Response.Write("</select>" & IIf(blnMoreFields, "&nbsp;", "") & "")
                    Response.Write("</td>")
                End If

                If Not blnMoreFields Then
                    Response.Write("</tr>")
                    Continue For
                End If

                Response.Write("<td nowrap width='98%'>")
                ' Put Textbox
                If i >= 4 And i <= 9 Then     ' Text Fields
                    If Trim(strtxtCaption(i - intTxtCount)) <> "" Then
                        If UCase(Trim(strtxtDataType(i - intTxtCount))) = "N" Then
                            strValue = "onblur='checkNumeric(this,0)' style='width:100px; text-align:0' "
                        Else : strValue = "style='width:100%' "
                        End If
                        Response.Write("<input class='InputBorder' type='text' name='txt" & (i - intTxtCount + 1) & "' id='txt" & (i - intTxtCount + 1) & "' " & strValue & " /></td>")
                    Else : Response.Write("&nbsp;")
                    End If
                End If

                If i <> 3 Or Trim(strDateCaption(1)) = "" Then
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    Continue For
                End If

                ' Put Dates
                Response.Write("<table width='100%' border='0' bordercolor='green' cellpadding='0'>")
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%'>")
                Response.Write(FrontObject.GetC1DateTextHTML("dt2", "hdDT2", "", , , True))
                Response.Write("</td>")

                If Trim(strDateCaption(2)) <> "" Then
                    Response.Write("<td nowrap width='1%'>")
                    Response.Write("&nbsp;&nbsp;" & strDateCaption(2) & "&nbsp;")
                    Response.Write("</td>")

                    Response.Write("<td nowrap width='1%'>")
                    Response.Write(FrontObject.GetC1DateTextHTML("dt3", "hdDT3", "", , , True))
                    Response.Write("</td>")
                End If
                Response.Write("<td nowrap width='97%'>&nbsp;</tr>")
                Response.Write("</tr></table>")
                Response.Write("</td>")
                Response.Write("</tr>")

                DisplayDateRow(0, 3)
                DisplayDateRow(4, 5)
                DisplayDateRow(6, 7)
                'If Trim(strDateCaption(0)) <> "" Then
                '    Response.Write("<tr>")
                '    ' Put Caption
                '    Response.Write("<td nowrap width='1%'>&nbsp;" & strDateCaption(0) & "&nbsp;</td>")

                '    Response.Write("<td nowrap width='99%' colspan='2'>")

                '    Response.Write("<table width='100%' border='0' bordercolor='green' cellpadding='0'>")
                '    Response.Write("<tr>")
                '    Response.Write("<td nowrap width='1%'>")
                '    Response.Write(FrontObject.GetC1DateTextHTML("dt1", "hdDT1", "", , , True))
                '    Response.Write("</td>")

                '    If Trim(strDateCaption(3)) <> "" Then
                '        Response.Write("<td nowrap width='1%'>")
                '        Response.Write("&nbsp;&nbsp;" & strDateCaption(3) & "&nbsp;")
                '        Response.Write("</td>")

                '        Response.Write("<td nowrap width='1%'>")
                '        Response.Write(FrontObject.GetC1DateTextHTML("dt4", "hdDT4", "", , , True))
                '        Response.Write("</td>")
                '    End If
                '    Response.Write("<td nowrap width='97%'>&nbsp;</tr>")
                '    Response.Write("</tr></table>")
                '    Response.Write("</td>")
                '    Response.Write("</tr>")
                'End If

            Next
            ' -----------------------------------------------------------

            ' -- Put Text Boxes -----------------------------------------
            For i = 6 To UBound(strtxtCaption)
                If Trim(strtxtCaption(i)) <> "" Then
                    If UCase(Trim(strtxtDataType(i))) = "N" Then
                        strValue = "onblur='checkNumeric(this,0)' style='width:100px; text-align:right;' "
                    Else : strValue = "style='width:100%' "
                    End If

                    Response.Write("<tr width='1%'>")
                    Response.Write("<td nowrap width='1%'>&nbsp;" & strtxtCaption(i) & "&nbsp;</td>")
                    Response.Write("<td width=99%' colspan='2'><input class='InputBorder' type='text' name='txt" & (i + 1) & "' id='txt" & (i + 1) & "' " & strValue & " ></td>")
                    Response.Write("</tr>")
                End If
            Next

            If strRepID = "217" Or strRepID = "317" Then
                Response.Write("<tr width='1%'>")
                Response.Write("<td nowrap width='1%'>&nbsp;</td>")

                Response.Write("<td Width=99% colspan='2' class='ErrorMessage'><br /><br />It is strongly recommended to use a strong Filter Criteria to optimize the report. You may also limit the number of Columns to display.<br/ ><br/ >In case, no filter is chosen and/or all columns are selected, the report generation might take several minutes.<br/ ><br/ >Inconvenience caused is deeply regretted.</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------

            ' -- Put Checkboxes -----------------------------------------
            If Trim(strChkCaption(0)) <> "" Then
                j = 0
                For i = 0 To UBound(strChkCaption)
                    If Trim(strChkCaption(i)) <> "" Then
                        Response.Write("<tr width='1%'>")
                        Response.Write("<td nowrap width='1%'>&nbsp;" & IIf(j = 0, "Include", "") & "</td>")
                        Response.Write("<td Width=99% colspan='2' align='left'>")
                        Response.Write("<input type='checkbox' name='chk" & (i + 1) & "' id='chk" & (i + 1) & "'>")
                        Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chk" & (i + 1) & ")'>" & Trim(strChkCaption(i)) & "</a>")
                        Response.Write("&nbsp;</td>")
                        Response.Write("</tr>")
                        j += 1
                    End If
                Next
            End If
            ' -----------------------------------------------------------

            ' -- Item Selection via AJAX --------------------------------
            If blnSelectItemViaAJAX Or blnSelectMaterialViaAJAX Then
                strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " true, " & Chr(34) & "imgSelectItemViaAJAXHelp" & Chr(34) & ", " & Chr(34) & "imgSelectItemViaAJAXUndo" & Chr(34) & ", ##SHOW##)"

                Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
                Response.Write("<td nowrap width='1%'>")
                Response.Write("&nbsp;<a href='javascript:OpenHelp(" & IIf(blnSelectMaterialViaAJAX, "901", "70") & ",-1)' class='AncHomePage XXSmall'>")
                Response.Write(IIf(blnSelectMaterialViaAJAX, "Material", "Item") & "</a>&nbsp;</td>")

                Response.Write("<td Width=99% colspan='2' align='left'>")
                Response.Write("<input type='text' id='hdItemRef' name='hdItemRef' value='' onchange='ItemFed(1," & Chr(34) & blnSelectMaterialViaAJAX & Chr(34) & ")' class='InputBorder questext2' style='width:160px' TabIndex='31' />")
                Response.Write("&nbsp;<sup id='supItemMsg' class='ErrorMessage'>&nbsp;</sup>")
                Response.Write("<input type='text' id='hdItemRef2' name='hdItemRef2' value='' style='width:0px; height: 0px' onfocus='ItemSelected(" & Chr(34) & blnSelectMaterialViaAJAX & Chr(34) & ")' TabIndex='73' />")
                Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' value='' />")
                Response.Write("&nbsp;<img style='cursor: pointer; visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & ";' onclick='javascript:OpenHelp(" & IIf(blnSelectMaterialViaAJAX, "901", "70") & ",-1)' alt='Click here to select an Item' src='../sysImages/help.gif' name='imgSelectItemViaAJAXHelp' id='imgSelectItemViaAJAXHelp' />")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")

                ' Item Description 
                Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
                Response.Write("<td nowrap width='1%' valign='middle' class=''>&nbsp;</td>")
                Response.Write("<td Width=99% colspan='2' align='left' class='questext2' id='tdItemDescr'>")
                Response.Write("&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------

            ' -- Days Slab ----------------------------------------------
            If intDaysSlab > 0 Then
                strValue = "ShowHideID(GetObjectByID(" & Chr(34) & "btnDaysSlabs_AddRow" & Chr(34) & "), ##SHOW##)"
                Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
                Response.Write("<td colspan='3' nowrap align='center' valign='top' class='GroupBorderTop'>")
                Response.Write("<table id='DaysSlabs_Table' name='DaysSlabs_Table' cellspacing='0' cellpadding='2' width='150px' border='0' borderColor='silver'></table>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------

            ' -- Amount Slab ----------------------------------------------
            If intAmountSlab > 0 Then
                Response.Write("<tr>")
                Response.Write("<td colspan='3' nowrap align='center' valign='top' class='GroupBorderTop'>")
                Response.Write("<table id='AMTSlabs_TBL' name='AMTSlabs_TBL' cellspacing='0' cellpadding='2' width='150px' border='0' borderColor='silver'>")
                Response.Write("<tr Style='color: black; background-color: rgb(226, 226, 226);'><td colspan='2' class='xx-small questext2 BorderLeft BorderRight' style='font-weight: bold;'>Item Amount Slab</td></tr>")
                Response.Write("<tr class='yellow'><td align='right' class='BorderLeft BorderBottom'>&nbsp;>=&nbsp;</td>")
                Response.Write("<td class='BorderBottom BorderRight' ><input type=text id='txtAmtSlabs_Start' name='txtAmtSlabs_Start' maxlength=10 value='0' class='InputBorder questext2' style='width:60px; text-align:right; background-color: transparent;'  onchange='AmtSlabs_OnChange(0)' /> </td></tr>")
                Response.Write("<tr><td class='BorderLeft BorderBottom'  align='right'>&nbsp;<&nbsp;</td>")
                Response.Write("<td class='BorderBottom BorderRight'><input type=text id='txtAmtSlabs_End' name='txtAmtSlabs_End' maxlength=10 value='0' class='InputBorder questext2' style='width:60px; text-align:right; background-color: transparent;'  onchange='AmtSlabs_OnChange(1)' /> </td></tr>")
                Response.Write("</table>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------

            ' -- Activity Criteria --------------------------------------
            If Trim(strActivityGenID) <> "" Then
                strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " true, " & Chr(34) & "img_ActivityCriteriaList_AddActivityHelpIcon" & Chr(34) & ", " & Chr(34) & "" & i & "" & Chr(34) & ", ##SHOW##)"
                Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
                Response.Write("<td colspan='3' nowrap align='center' valign='top' class='GroupBorderTop'>")
                Response.Write("<table id='ActivityCriteriaList_Table' name='ActivityCriteriaList_Table' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver'></table>")
                Response.Write("<input type='button' name='btnActivityCriteriaList_AddRow' id='btnActivityCriteriaList_AddRow' onclick='ActivityCriteriaList_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
                Response.Write("<input type='hidden' name='hdActivityCriteriaList_AddRowDs' id='hdActivityCriteriaList_AddRowDs' />")
                Response.Write("<input type='hidden' name='hdActivityCriteriaList_AddRowID' id='hdActivityCriteriaList_AddRowID' />")
                Response.Write("<input type='hidden' name='hdActivityCriteriaList_Save' id='hdActivityCriteriaList_Save' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------

            Response.Write("</table>")
            Response.Write("</td>")

            Response.Write("<td class='GroupBorderBottom' valign='top' align='left' width='2%'>&nbsp;</td>")
            Response.Write("<td  class='" & IIf(Trim(strSelCriteria) = "", "", "GroupBorderLeft ") & " GroupBorderRight GroupBorderBottom' width='68%' valign='top' align='left'>")
            DisplayRightSideSelectionCriteria()
            Response.Write("</td>")

            Response.Write("</tr>")

            ' Existing Configuration
            If blnConfigReport And blnPreConfiguredReport Then
                strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " true, " & Chr(34) & "imgSelectExistingConfigurationHelp" & Chr(34) & ", " & Chr(34) & "imgSelectExistingConfigurationUndo" & Chr(34) & ", ##SHOW##)"
                Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
                Response.Write("<td class='GroupBorderLeft GroupBorderRight BorderPageBottom' colspan='3' valign='top' align='left'>")
                Response.Write("&nbsp;<a class='AncHomePage' href='javascript:OpenHelp(""37"",0)'>Previously Configured Report</a>&nbsp;")
                Response.Write("<input type='text' name='txtExistingConfig' id='txtExistingConfig' class='InputTextBottom' style='WIDTH:400px' readonly value ='" & Replace(Replace(Replace(strSubCaption, "'", "&#39;"), ">", "&gt;"), "<", "&lt;") & "' >")
                Response.Write("<input type='hidden' name='hdExistingConfigRowID' id='hdExistingConfigRowID' value='" & strURepID & "' />")
                Response.Write("<input type='hidden' name='hdExistingConfigText' id='hdExistingConfigText' value='' />")
                Response.Write("<input type='button' name='btnExistingConfigSelected' id='btnExistingConfigSelected' value='' style='WIDTH: 0px; HEIGHT: 0px; visibility: hidden' onclick='javascript:ExistingConfigOnHelpSelected()' />")
                Response.Write("&nbsp;<img style='cursor: pointer; visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & ";' onclick='javascript:OpenHelp(""37"",0)' alt='Click here to select an Existing Report' src='../sysImages/help.gif' id='imgSelectExistingConfigurationHelp' name='imgSelectExistingConfigurationHelp'>")
                Response.Write("&nbsp;<img style='cursor: pointer; visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & ";' onclick='javascript:ResetExistingConfig()' alt='Click here to remove selection' src='../sysImages/undo.gif' id='imgSelectExistingConfigurationUndo' name='imgSelectExistingConfigurationUndo'>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            ' View & Configue Buttons
            Response.Write("<tr style='height: 40px'>")
            Response.Write("<td class='GroupBorderLeft GroupBorderRight BorderPageBottom' colspan='3' valign='bottom' align='center'>")
            Response.Write("<input class='InputButtonBorder XXSmall' style='width: 65px; height: 20px' onclick='javascript:SaveData(" & intBehaviour & ")' type='button' value='" & IIf(strRepID = "020", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~16"), "View") & "' name='btnSaveData2' id='btnSaveData2' />")
            If blnConfigReport And intBehaviour = 1 And Trim(strRepID) <> "PM001" Then
                Response.Write("<input class='InputButtonBorder XXSmall' style='width: 65px; height: 20px; margin-left: 4px' onclick='javascript:SaveData(2)' type='button' value='Configure' name='btnConfigure' id='btnConfigure' />")
            End If
            Response.Write("<input class='InputButtonBorder XXSmall' style='width: 65px; height: 20px; margin-left: 4px' onclick='javascript:CloseME()' type='button' value='" & IIf(strRepID = "020", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99"), "Exit") & "' name='btnExit2' id='btnExit2' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub
        Private Sub DisplayRightSideSelectionCriteria()
            If Trim(strSelCriteria) = "" Then Response.Write("&nbsp;") : Exit Sub

            Dim i As Integer
            Dim strValue, strAnchor, strHelpIcon, str(), strRowID(), strRowText(), strText() As String
            Dim IsEnable, IsHideRow As Boolean

            ' -- Initialize Variables -----------------------------------
            str = strSelCriteria.Split("~")
            strText = strSetText.Split("|")
            If strText.Length < str.Length Then ReDim Preserve strText(str.Length)
            strHelpIcon = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif"
            ' -----------------------------------------------------------

            Response.Write("<table width='100%' border='0' bordercolor='red' cellpadding='2'>")

            ' -- Print Heading ------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='100%' colspan='4' align='left' valign='top' class='questext2 Bold'>")
            Response.Write("&nbsp;Selection Critera&nbsp;&nbsp;")
            '' Response.Write("</td><td width='1%' align='right' valign='top' class='questext2 Bold'>")
            Response.Write("<img style='cursor: pointer' src='../sysImages/undo.gif' alt='Reset ALL' onclick='javascript:ResetSelection(-1)'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------

            ' == Selection Criteria ============================================================
            For i = 0 To str.Length - 1

                ' -- Load Variables ---------------------------------------------------------
                strRowID = Trim(str(i)).Split("|")
                If strRowID.Length < 3 Then ReDim Preserve strRowID(2)

                strRowText = Trim(strText(i)).Split("|")
                If strRowText.Length < 2 Then ReDim Preserve strRowText(1)
                '----------------------------------------------------------------------------

                ' -- Check Logged In User to disable Selection ------------------------------
                IsHideRow = Trim(strRowID(0)) = "" Or Trim(strRowID(1)) = "" Or UCase(Trim(strRowID(2))) = "H"
                If CommonFxn.User.ContactType = 1 And InStr("__12__208__230__792__", "_" & Val(strRowID(1)) & "_") > 0 Then
                    IsEnable = False
                ElseIf CommonFxn.User.ContactType = 2 And InStr("__14__209__232__790__", "_" & Val(strRowID(1)) & "_") > 0 Then
                    IsEnable = False
                Else : IsEnable = True
                End If
                strAnchor = "" : If IsEnable And Not IsHideRow Then strAnchor = "javascript:OpenHelp(" & Chr(34) & Trim(strRowID(1)) & Chr(34) & "," & i & ")"
                '----------------------------------------------------------------------------

                strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " " & IIf(IsEnable, "true", "false") & ", " & Chr(34) & "img_HelpIcon_" & i & "" & Chr(34) & ", " & Chr(34) & "img_UndoIcon_" & i & "" & Chr(34) & ", ##SHOW##)"

                ' -- Display Row ------------------------------------------------------------
                Response.Write("<tr style='" & IIf(IsHideRow Or Not IsEnable, "display:none;", "") & "'" _
                    & " onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "' >")

                ' Caption
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class=''>")
                Response.Write("&nbsp;<a class='questions' " & IIf(Trim(strAnchor) <> "", " href='" & strAnchor & "' ", " ") & ">")
                Response.Write("" & Trim(strRowID(0)) & "</a>&nbsp;")

                Response.Write("<input type='button' id='btnDescrFromHelp_" & i & "' name='btnDescrFromHelp_" & i & "' value='' onclick='ValueSelectedFromHelp(" & Chr(34) & Trim(strRowID(1)) & Chr(34) & "," & i & ")' style='width:0px;height:0px;display:none' />")
                Response.Write("<input type='hidden' id='txtDescrFromHelp2_" & i & "' name='txtDescrFromHelp2_" & i & "' value='' />")
                Response.Write("<input type='hidden' id='hdIDFromHelp2_" & i & "' name='hdIDFromHelp2_" & i & "' value='' />")

                Response.Write("<input type='hidden' id='hdHELPID_" & i & "' name='hdHELPID_" & i & "' value='" & Trim(strRowID(1)) & "' />")
                Response.Write("<input type='hidden' id='hdID_" & i & "' name='hdID_" & i & "' value='" & IIf(IsHideRow, "", Replace(Trim(IIf(IsEnable, arrCriteria(81 + i), CommonFxn.User.ContactID)), "'", "&#39;")) & "' />")
                Response.Write("<input type='hidden' id='hdIDDescr_" & i & "' name='hdIDDescr_" & i & "' value='" & IIf(IsHideRow, "", Replace(Trim(strRowID(0)), "'", "")) & "' />")
                Response.Write("</td>")

                Response.Write("<td nowrap width='97%' align='left' valign='middle' class=''>")
                Response.Write("<input type='text' id='txtDescr_" & i & "' name='txtDescr_" & i & "' readonly " _
                    & " value='" & IIf(IsHideRow, "", Replace(Trim(IIf(IsEnable, Trim(strText(i)), CommonFxn.User.ContactName)), "'", "&#39;")) & "' " _
                    & " class='InputTextBottom questext2' style='width:100%' />")
                Response.Write("</td>")

                ' Help Icon
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class=''>")
                Response.Write("<img id='img_HelpIcon_" & i & "' style='cursor: pointer; visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & ";' " _
                    & " src='" & strHelpIcon & "' alt='Select " & Replace(Trim(strRowID(0)), "'", "&#39;") & "' " _
                    & " " & IIf(Trim(strAnchor) <> "", " onclick='" & strAnchor & "' ", "") & " />&nbsp;")
                Response.Write("</td>")

                ' Reset Button
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class=''>")
                Response.Write("<img id='img_UndoIcon_" & i & "' style='cursor: pointer; visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") & ";' " _
                    & " src='../sysImages/undo.gif' alt='Reset " & Replace(Trim(strRowID(0)), "'", "&#39;") & "' " _
                    & " " & IIf(IsEnable And Not IsHideRow, " onclick='javascript:ResetSelection(" & i & ")' ", "") & " />&nbsp;")
                Response.Write("</td>")

                Response.Write("</tr>")
                '----------------------------------------------------------------------------
            Next
            ' ==================================================================================
            Response.Write("</table>")
        End Sub
        Private Sub DisplayDateRow(ByVal iDt1 As Integer, ByVal iDt2 As Integer)

            If iDt1 < 0 OrElse iDt1 >= strDateCaption.Length OrElse Trim(strDateCaption(iDt1)) = "" Then Exit Sub

            Response.Write("<tr>")
            ' Put Caption
            Response.Write("<td nowrap width='1%'>&nbsp;" & Trim(strDateCaption(iDt1)) & "&nbsp;</td>")

            Response.Write("<td nowrap width='99%' colspan='2'>")

            Response.Write("<table width='100%' border='0' bordercolor='green' cellpadding='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%'>")
            Response.Write(FrontObject.GetC1DateTextHTML("dt" & (iDt1 + 1), "hdDT" & (iDt1 + 1), "", , , True))
            Response.Write("</td>")

            If iDt2 >= 0 AndAlso iDt2 < strDateCaption.Length AndAlso Trim(strDateCaption(iDt2)) <> "" Then
                Response.Write("<td nowrap width='1%'>")
                Response.Write("&nbsp;&nbsp;" & Trim(strDateCaption(iDt2)) & "&nbsp;")
                Response.Write("</td>")

                Response.Write("<td nowrap width='1%'>")
                Response.Write(FrontObject.GetC1DateTextHTML("dt" & (iDt2 + 1), "hdDT" & (iDt2 + 1), "", , , True))
                Response.Write("</td>")
            End If
            Response.Write("<td nowrap width='97%'>&nbsp;</tr>")
            Response.Write("</tr></table>")
            Response.Write("</td>")
            Response.Write("</tr>")

        End Sub
#End Region

#Region " Client side Validations "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function CheckFiscalYear(ByVal strDate1 As String, ByVal strDate2 As String) As String
            Dim colFinYr As Collection

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            intDtFormat = 0 ''IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' If Same Date
            If CommonFxn.DateCheck.GetStringDatesDifference(strDate1, strDate2, intDtFormat) = 0 Then Return ""

            ' If From is later the To - SWAP Dates
            colFinYr = CommonFxn.GetFiscalYear(strDate2, , intDtFormat)
            If CommonFxn.DateCheck.GetStringDatesDifference(strDate1, colFinYr.Item("FiscalYearOpeningDate"), intDtFormat) > 0 Then
                Return colFinYr.Item("FiscalYearOpeningDate")
            End If

            Return ""
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetItemDetails(ByVal strItemCode As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strQry, strItemString As String
            Dim dsItem As DataSet

            strQry = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strItemCode) = "" Then Return ""

            '-- Load Item ---------------------------------------------------
            strQry = " Select gdProd.pGenRowID As ProdID, gdProd.MainDescr As ProdDescr, " & _
                " gdProd.NumVal2 as IsColor, gdProd.NumVal3 as IsSize, gdProd.NumVal4 as IsExpiry, " & _
                " itm.pRowID As ItemID, itm.ItemNo, itm.IntroCode As ItemRef, " & _
                " ISNULL(itm.SizeGroupID,'') As SizeGroupID, itm.ItemDescr " & _
                " From Itemmst itm " & _
                " Left Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID And gdProd.GenID = '035' " & _
                " Where 1=1 "
            If intCodeType > 0 Then
                strQry &= " And (itm.IntroCode = '" & Replace(strItemCode, "'", "''") & "'   " & _
                    " Or itm.ItemNo = '" & Replace(strItemCode, "'", "''") & "' " & _
                    " Or itm.ItemNo = '" & Replace(FrontObject.PadZeros(strItemCode, 2), "'", "''") & "' " & _
                    " ) "
            Else
                strQry &= " And (itm.pRowID = '" & Replace(strItemCode, "'", "''") & "') "
            End If
            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            '-- Build Item String -------------------------------------------
            If Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) <> "" _
                    And Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) = Trim(strItemCode) Then
                strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemRef"))
            Else
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemNo"))
                Else
                    strItemString = FrontObject.removeZeros(dsItem.Tables(0).Rows(0).Item("ItemNo"), 2)
                End If
            End If
            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemID")) _
                & "|" & strItemString _
                & "|" & Replace(Replace(Trim(dsItem.Tables(0).Rows(0).Item("ItemDescr")), Chr(10), ""), Chr(13), "!-!") _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ProdID")) _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ProdDescr")) _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsColor"), "0") _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsSize"), "0") _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsExpiry"), "0") _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("SizeGroupID"))
            ' ---------------------------------------------------------------

            Return strItemString
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMaterialDetails(ByVal strMaterialID As String) As String
            Dim strQry, strMaterialString As String
            Dim dsMaterial As DataSet

            strQry = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strMaterialID) = "" Then Return ""

            '-- Load Material ---------------------------------------------------
            strQry = " Select pRowID, ItemDescr From vwMaterialMst Where pRowID =  '" & Replace(strMaterialID, "'", "''") & "'"

            dsMaterial = CommonFxn.GetData(strQry)
            If dsMaterial.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            '-- Build Material String -------------------------------------------           
            strMaterialString = Trim(dsMaterial.Tables(0).Rows(0).Item("pRowID")) & _
                "|" & Replace(Trim(dsMaterial.Tables(0).Rows(0).Item("ItemDescr")), Chr(10), "")

            ' ---------------------------------------------------------------

            Return strMaterialString
        End Function
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_ActivityCriteriaList() As String

            Dim iLoop, isAny As Integer
            Dim strSomeScript, strQry, strValue, arr(), arrActID(), arrCriteriaComboID(), arrDayValue() As String
            Dim dtAct As DataTable
            Dim drAct() As DataRow

            strSomeScript = ""
            '' ---------- Extract Parameters ---------------------------------------------------------------
            strValue = Trim(arrCriteria(20))
            arr = strValue.Split("~")
            arrActID = arr(0).Split(",")

            strValue = ""
            If arr.Length > 1 Then strValue = arr(1)
            arrCriteriaComboID = strValue.Split(",")
            If arrCriteriaComboID.Length < arrActID.Length Then ReDim Preserve arrCriteriaComboID(arrActID.Length - 1)

            strValue = ""
            If arr.Length > 2 Then strValue = arr(2)
            arrDayValue = strValue.Split(",")
            If arrDayValue.Length < arrActID.Length Then ReDim Preserve arrDayValue(arrActID.Length - 1)

            isAny = 0
            If arr.Length > 3 Then If Val(arr(3)) > 0 Then isAny = 1
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "ActivityCriteriaList_setVars(2, " & CommonFxn.User.ScreenType & ", " & Chr(34) & Trim(strActivityGenID) & Chr(34) & ", " & isAny & ");" & vbNewLine
            If Trim(arr(0)) = "" Then Return strSomeScript
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Fetch Activity Details -----------------------------------------------------------
            strQry = " SELECT gdAct.pGenRowID As ActivityID, gdAct.MainDescr As ActivityDescr, ISNULL(gdAct.numVal3,0) AS ActivityTypeID " & _
                " FROM GenMst gdAct " & _
                " Where gdAct.GenID = '" & Trim(strActivityGenID) & "' " & _
                "       AND gdAct.pGenRowID IN ('" & Replace(Trim(arr(0)), ",", "','") & "') "
            dtAct = CommonFxn.GetData(strQry).Tables(0)
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To arrActID.Length - 1
                drAct = dtAct.Select("ActivityID = '" & Trim(arrActID(iLoop)) & "' ")

                If drAct.Length > 0 Then
                    strValue = "|" & Replace(drAct(0).Item("ActivityDescr"), "'", "&#39;") _
                        & "|" & Trim(drAct(0).Item("ActivityID")) _
                        & "|" & Format(drAct(0).Item("ActivityTypeID"), "0") _
                        & "|" & Format(Val(arrCriteriaComboID(iLoop)), "0") _
                        & "|" & Format(Val(arrDayValue(iLoop)), "0")
                    strSomeScript &= "ActivityCriteriaList_addItem('" & strValue & "');" & vbNewLine
                End If
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ActivityCriteriaList_SetIndex(ActivityCriteriaList_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_DaysSlabs() As String
            Dim strSomeScript, strValue, strValue2 As String
            strSomeScript = ""
            '' ---------- Extract Parameters ---------------------------------------------------------------
            strValue = Trim(arrCriteria(80))
            If intDaysSlab > 1 AndAlso (Trim(strValue) = "" OrElse strValue.Split("~").Length < 2) Then
                If strRepID = "MIS077" Then
                    strValue2 = "7,14,14"
                Else : strValue2 = "60,120,180,180"
                End If
            Else : strValue2 = Replace(Trim(strValue), "~", ",")
            End If
            strSomeScript &= "var DaysSlabs_List = new Array(" & Trim(strValue2) & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "DaysSlabs_setVars(2, " & intDaysSlab & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_AmountSlabs() As String
            Dim strSomeScript, strValue, strValue2 As String
            strSomeScript = ""
            '' ---------- Extract Parameters ---------------------------------------------------------------
            strValue = Trim(arrCriteria(79))

            strValue2 = Replace(Trim(strValue), "~", ",")

            strSomeScript &= "var AMTSlabs_List = new Array(" & Trim(strValue2) & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "AmountSlabs_setVars(" & intAmountSlab & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_SelectionCriteria() As String
            Dim strSomeScript As String

            strSomeScript = ""
            '' ---------- Extract Parameters ---------------------------------------------------------------
            '' ---------------------------------------------------------------------------------------------
            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "SelectionCriteriaList_setVars(2, " & CommonFxn.User.ScreenType & ", " & Trim(strSelCriteria).Split("~").Length & ", " _
                & " '" & strRepID & "', " & intBehaviour & ",'" & CommonFxn.GMainPage & "', '" & CommonFxn.User.ID & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_SetObjectValues() As String
            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = "function jsSetObjectValue() {" & vbNewLine

            strSomeScript &= "    var oObj, sVal;" & vbNewLine

            strSomeScript &= "   // ===== DATES ================================================================" & vbNewLine
            For iLoop = 0 To UBound(strDateCaption) - 1
                strSomeScript &= "    oObj = GetObjectByID('dt" & (iLoop + 1) & "');" & vbNewLine
                strSomeScript &= "    if (oObj != null) {" & vbNewLine
                strSomeScript &= "       // ------ Get Date Value --------------------- " & vbNewLine
                strSomeScript &= "       sVal = '" & Trim(arrCriteria(iLoop + 1)) & "';" & vbNewLine
                strSomeScript &= "       if(!IsBlank(sVal)) { " & vbNewLine
                strSomeScript &= "           sVal = StringToDateV5(sVal, " & intDtFormat & ");" & vbNewLine
                strSomeScript &= "           sVal = DateToStringV5(sVal, 0);" & vbNewLine
                strSomeScript &= "       } // if dtVal" & vbNewLine
                If Val(strDateVal(iLoop)) > 0 Then strSomeScript &= " if(IsBlank(sVal)) sVal = GetSystemDateV5(0);" & vbNewLine
                strSomeScript &= "       // ------------------------------------------- " & vbNewLine
                strSomeScript &= "       // ------ Set Date Value --------------------- " & vbNewLine
                strSomeScript &= "       oObj.value = sVal;" & vbNewLine
                strSomeScript &= "       SetValueByID('hdDT" & (iLoop + 1) & "','',sVal);" & vbNewLine
                If Val(strDateVal(iLoop)) > 0 Then strSomeScript &= "       ValidatingDateField(oObj, 0, 'hdDT" & (iLoop + 1) & "', 0, 1);" & vbNewLine
                strSomeScript &= "       // ------------------------------------------- " & vbNewLine
                strSomeScript &= "    }" & vbNewLine & vbNewLine
            Next
            strSomeScript &= "   // ===== END - DATES ==========================================================" & vbNewLine

            strSomeScript &= "   // ===== COMBO ================================================================" & vbNewLine
            For iLoop = 0 To UBound(strCboCaption) - 1
                strSomeScript &= "    oObj = GetObjectByID('cbo" & (iLoop + 1) & "');" & vbNewLine
                strSomeScript &= "    if (oObj != null) {" & vbNewLine
                strSomeScript &= "        oObj.value = '" & Replace(arrCriteria(iLoop + 21), "'", "\'") & "';" & vbNewLine
                strSomeScript &= "        if(oObj.options.length > 0 && oObj.selectedIndex < 0) oObj.selectedIndex = 0;" & vbNewLine
                strSomeScript &= "        oObj.disabled = oObj.options.length < 2;" & vbNewLine
                strSomeScript &= "    }" & vbNewLine & vbNewLine
            Next
            strSomeScript &= "   // ===== END - COMBO ==========================================================" & vbNewLine

            strSomeScript &= "   // ===== TEXT Fields ==========================================================" & vbNewLine
            For iLoop = 0 To UBound(strtxtCaption) ''- 2
                strSomeScript &= "    SetValueByID('txt" & (iLoop + 1) & "','','" & Replace(Replace(arrCriteria(iLoop + 41), "\", "\\"), "'", "\'") & "');" & vbNewLine & vbNewLine
            Next
            strSomeScript &= "   // ===== END - TEXT Fields ====================================================" & vbNewLine

            strSomeScript &= "   // ===== ITEM =================================================================" & vbNewLine
            strSomeScript &= "    oObj = GetObjectByID('hdItemID');" & vbNewLine
            strSomeScript &= "    if (oObj != null) {" & vbNewLine
            strSomeScript &= "        oObj.value = '" & Replace(Replace(arrCriteria(60), "\", "\\"), "'", "\'") & "';" & vbNewLine
            strSomeScript &= "        if(!IsBlank(oObj.value)) ItemFed(0,'" & blnSelectMaterialViaAJAX & "');" & vbNewLine
            strSomeScript &= "    }" & vbNewLine & vbNewLine
            strSomeScript &= "   // ===== END - ITEM ===========================================================" & vbNewLine

            strSomeScript &= "   // ===== CHECKBOX =============================================================" & vbNewLine
            For iLoop = 0 To UBound(strChkCaption) - 2
                strSomeScript &= "    SetValueByID('chk" & (iLoop + 1) & "','chk'," & IIf(Val(arrCriteria(iLoop + 61)) > 0, "true", "false") & ");" & vbNewLine & vbNewLine
            Next
            strSomeScript &= "   // ===== END - CHECKBOX =======================================================" & vbNewLine

            strSomeScript &= "}" & vbNewLine

            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_GetObjectValues() As String
            Dim iLoop As Integer
            Dim strSomeScript, strValue As String

            ' -------- Build Param Info ---------------------------------------------------------------------------------------------------------
            strSomeScript = "function SaveData(iBehaviour) {" & vbNewLine
            strSomeScript &= "   var sVal='', jDaysSlab ='',jAmountSlab='', jActivityCriteria='';" & vbNewLine
            strSomeScript &= "   var strParamString = '', strText = '', strFullTextRight = '';" & vbNewLine & vbNewLine

            strSomeScript &= "   // ----- Validate --------------------------------------" & vbNewLine
            strSomeScript &= "   if(!jsValidateObjectValues()) return;" & vbNewLine
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            If intDaysSlab > 0 Then
                strSomeScript &= "   // ----- Days Slabs ------------------------------------" & vbNewLine
                strSomeScript &= "  jDaysSlab = DaysSlabs_Save();" & vbNewLine
                strSomeScript &= "  if(IsBlank(jDaysSlab)) {" & vbNewLine
                strSomeScript &= "      alert('Please select the Days Slab');" & vbNewLine
                strSomeScript &= "      return;" & vbNewLine
                strSomeScript &= "  }" & vbNewLine
                strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine
            End If

            If intAmountSlab > 0 Then
                strSomeScript &= "   // ----- Amount Slabs ------------------------------------" & vbNewLine
                strSomeScript &= "  jAmountSlab = AmountSlabs_Save();" & vbNewLine
                strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine
            End If

            If Trim(strActivityGenID) <> "" Then
                strSomeScript &= "   // ----- Activity Criteria -----------------------------" & vbNewLine
                strSomeScript &= " if(!ActivityCriteriaList_Save()) return;" & vbNewLine
                strSomeScript &= " jActivityCriteria = GetValueByID('hdActivityCriteriaList_Save');" & vbNewLine
                strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine
            End If

            strSomeScript &= "   // ===== Build String =========================================================" & vbNewLine
            strSomeScript &= "   // ----- Initialize with RepID -------------------------" & vbNewLine
            strSomeScript &= "   strParamString += '" & strRepID & "|';" & vbNewLine
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            strSomeScript &= "   // ----- Dates -----------------------------------------" & vbNewLine
            For iLoop = 0 To 18
                strSomeScript &= "    sVal = GetValueByID('dt" & (iLoop + 1) & "');" & vbNewLine
                strSomeScript &= "    if(!IsBlank(sVal)) { " & vbNewLine
                strSomeScript &= "        sVal = StringToDateV5(sVal, 0);" & vbNewLine
                strSomeScript &= "        sVal = DateToStringV5(sVal, " & intDtFormat & ");" & vbNewLine
                strSomeScript &= "    } // if dtVal" & vbNewLine
                strSomeScript &= "    strParamString += sVal + '|';" & vbNewLine & vbNewLine
            Next
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            strSomeScript &= "   // ----- Activity Criteria -----------------------------" & vbNewLine
            strSomeScript &= "  strParamString += jActivityCriteria + '|';" & vbNewLine
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            strSomeScript &= "   // ----- Combos ----------------------------------------" & vbNewLine
            For iLoop = 0 To 19
                strSomeScript &= "  strParamString += GetValueByID('cbo" & (iLoop + 1) & "') + '|';" & vbNewLine & vbNewLine
                If blnFullSelText Then
                    strSomeScript &= "  sVal = GetValueByID('cbo" & (iLoop + 1) & "','cbo');" & vbNewLine
                    strSomeScript &= "  if(!IsBlank(sVal)) {" & vbNewLine
                    strSomeScript &= "  strFullTextRight += ( (IsBlank(strFullTextRight)) ? '' : '; ' )" & vbNewLine
                    strSomeScript &= "      + '" & Replace(strCboCaption(iLoop), "'", "&#39;") & ": '+ sVal;" & vbNewLine & vbNewLine

                    If iLoop = 3 Then                     'Date Fields
                        strSomeScript &= "  sVal = GetValueByID('dt2');" & vbNewLine
                        strSomeScript &= "  if (!IsBlank(sVal)) strFullTextRight += ' - ' + sVal;" & vbNewLine & vbNewLine
                        strSomeScript &= "  sVal = GetValueByID('dt3');" & vbNewLine
                        strSomeScript &= "  if (!IsBlank(sVal)) strFullTextRight += ' - ' + sVal;" & vbNewLine & vbNewLine

                    ElseIf iLoop >= 4 And iLoop <= 9 Then     ' Text Fields
                        strSomeScript &= "  sVal = GetValueByID('txt" & (iLoop - 4 + 1) & "');" & vbNewLine
                        strSomeScript &= "  if (!IsBlank(sVal)) strFullTextRight += ' like ' + sVal;" & vbNewLine & vbNewLine
                    End If
                    strSomeScript &= "  } // End Full Text" & vbNewLine & vbNewLine
                End If
                strSomeScript &= vbNewLine & vbNewLine
            Next
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            strSomeScript &= "   // ----- Text ------------------------------------------" & vbNewLine
            For iLoop = 0 To 18
                strSomeScript &= "   strParamString += GetValueByID('txt" & (iLoop + 1) & "') + '|';" & vbNewLine
            Next
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            strSomeScript &= "   // ----- Item ------------------------------------------" & vbNewLine
            strSomeScript &= "   sVal = GetValueByID('hdItemID');" & vbNewLine
            strSomeScript &= "   strParamString += sVal + '|';" & vbNewLine
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            strSomeScript &= "   // ----- Checkbox --------------------------------------" & vbNewLine
            For iLoop = 0 To 17
                strSomeScript &= "   strParamString += GetValueByID('chk" & (iLoop + 1) & "', 'nchk') + '|';" & vbNewLine
            Next
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine
            '18 Checkbox---OldCode Changed For ABAZE Customization 12OCT 2015

            strSomeScript &= "   // ----- Amount Slabs ------------------------------------" & vbNewLine
            strSomeScript &= "   strParamString += jAmountSlab + '|';" & vbNewLine
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            strSomeScript &= "   // ----- Days Slabs ------------------------------------" & vbNewLine
            strSomeScript &= "   strParamString += jDaysSlab + '|';" & vbNewLine
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            strSomeScript &= "   // ----- Selection Criteria ----------------------------" & vbNewLine
            strSomeScript &= "   for( j = 0; j < " & Trim(strSelCriteria).Split("~").Length & "; j++) {" & vbNewLine
            strSomeScript &= "      sVal = GetValueByID('hdID_' + j);" & vbNewLine
            strSomeScript &= "      strParamString += sVal +'|' ;" & vbNewLine
            strSomeScript &= "      strText += GetValueByID('txtDescr_' + j) +'|';" & vbNewLine
            If blnFullSelText Then
                strSomeScript &= "      if(!IsBlank(sVal)) {" & vbNewLine
                strSomeScript &= "          strFullTextRight += ( (IsBlank(strFullTextRight)) ? '' : '; ' )" & vbNewLine
                strSomeScript &= "              + GetValueByID('hdIDDescr_' + j) +': '+ GetValueByID('txtDescr_'+ j);" & vbNewLine
                strSomeScript &= "   }" & vbNewLine
            End If
            strSomeScript &= "   }" & vbNewLine
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            strSomeScript &= "   // ===== END - Build String ===================================================" & vbNewLine & vbNewLine & vbNewLine

            strSomeScript &= "   // ----- Save User Selection ---------------------------" & vbNewLine
            If Trim(strURepID) = "" Then
                strSomeScript &= "   SelectionCriteria.SaveLastDetails('" & Trim(strRepID) & "', strParamString, strText, '" & Trim(strMoreCriteria) & "');" & vbNewLine
            Else
                strSomeScript &= "   SelectionCriteria.SaveUserReportsDetails('" & Trim(strURepID) & "', strParamString, strText, '" & Trim(strMoreCriteria) & "');" & vbNewLine
            End If
            strSomeScript &= "   // -----------------------------------------------------" & vbNewLine & vbNewLine

            If intBehaviour = 0 Then
                strSomeScript &= "  // ----- Proceed to Advance Search ---------------------" & vbNewLine
                strSomeScript &= "   Proceed2AdvanceSearch(strParamString, strText);" & vbNewLine
                strSomeScript &= "  // -----------------------------------------------------" & vbNewLine & vbNewLine
                strSomeScript &= "   CloseME();" & vbNewLine
                strSomeScript &= "   return;" & vbNewLine
            Else
                strSomeScript &= "  var strURepID, strURepDs;" & vbNewLine
                strSomeScript &= "  strURepID = GetValueByID('hdExistingConfigRowID');" & vbNewLine
                strSomeScript &= "  strURepDs = jsFixURL(GetValueByID('txtExistingConfig'), false);" & vbNewLine
                strSomeScript &= "  if(IsBlank(strURepDs)) strURepDs = '" & FrontObject.FixURL(Trim(strURepName), False) & "';" & vbNewLine
                strSomeScript &= "  if(IsBlank(strURepDs)) strURepDs = '" & FrontObject.FixURL(Trim(strRepName), False) & "';" & vbNewLine

                strSomeScript &= "  if(iBehaviour == 2) { " & vbNewLine
                strSomeScript &= "      OpenConfigReport(strParamString, strText, strFullTextRight, strURepID, strURepDs);" & vbNewLine
                strSomeScript &= "  } " & vbNewLine
                strSomeScript &= "  else { " & vbNewLine
                strSomeScript &= "      OpenReport(strParamString, strText, strFullTextRight, strURepID, strURepDs);" & vbNewLine
                strSomeScript &= "  } " & vbNewLine
                strSomeScript &= "  // -----------------------------------------------------" & vbNewLine & vbNewLine
            End If

            strSomeScript &= "} " & vbNewLine
            ' -----------------------------------------------------------------------------------------------------------------------------------

            ' -------- Proceed to Advance Search ------------------------------------------------------------------------------------------------
            If intBehaviour = 0 Then
                strSomeScript &= "function Proceed2AdvanceSearch(sDefValue, sDefText) {" & vbNewLine
                If Trim(strSearchID) <> "" Then strSomeScript &= " SetParentValueByID('" & Trim(strSearchID) & "', '', sDefValue);" & vbNewLine
                If Trim(strSearchText) <> "" Then strSomeScript &= " SetParentValueByID('" & Trim(strSearchText) & "', '', sDefText);" & vbNewLine
                If Trim(strSearchGo) <> "" Then strSomeScript &= " SetParentAttributeByID('" & Trim(strSearchGo) & "', '', 'click', '');" & vbNewLine
                strSomeScript &= "} " & vbNewLine
            End If
            ' -----------------------------------------------------------------------------------------------------------------------------------

            ' -------- Open Configure Report ----------------------------------------------------------------------------------------------------
            If intBehaviour > 0 Then
                strSomeScript &= "function OpenConfigReport(sDefValue, sDefText, sFullText, sURepID, sURepDs) {" & vbNewLine
                strValue = ""
                If InStr("__MIS071__MIS072__ASSOCIATEPROFILE__", "_" & Trim(strRepID) & "_") > 0 Then strValue &= Trim(strSearchID) & "|"
                strValue &= Trim(strMoreCriteria)

                strSomeScript &= "sDefValue = jsFixURL(sDefValue, false);" & vbNewLine
                strSomeScript &= "sDefText = jsFixURL(sDefText, false);" & vbNewLine
                strSomeScript &= "sFullText = jsFixURL(sFullText, false);" & vbNewLine

                strSomeScript &= "var sParam = 'ParamInfo=" & Trim(strRepID) & "&OptionID=" & Trim(strOptionID) & "&Mode=1" _
                    & "&pRowID=' + sURepID + '&RepName=' + sURepDs + '&MoreCriteria=" & FrontObject.FixURL(strValue, False) & "" _
                    & "&DateCaptionText=" & FrontObject.FixURL(Trim(strDateCaptionText), False) & "" _
                    & "&setDefValue=' + sDefValue + '&SetText=' + sDefText + '&FullSetText=' + sFullText + '';" & vbNewLine
                strSomeScript &= "OpenFormParamEx(jRootPath+'/Helps/ConfigureReport.aspx', sParam, '', '', 0);" & vbNewLine

                strSomeScript &= "} " & vbNewLine
            End If
            ' -----------------------------------------------------------------------------------------------------------------------------------

            ' -------- Open Report --------------------------------------------------------------------------------------------------------------
            If intBehaviour > 0 Then
                strSomeScript &= "function OpenReport(sDefValue, sDefText, sFullText, sURepID, sURepDs) {" & vbNewLine
                strSomeScript &= vbNewLine & BuildClientSideScript_OpenReport() & vbNewLine
                strSomeScript &= "} " & vbNewLine
            End If
            ' -----------------------------------------------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_OpenReport() As String
            Dim strURL, strParam As String

            ' -------- PM Tracker ---------------------------------------------
            If Trim(strRepID) = "PM001" Then
                strURL = "parent.location = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/PMTracker/PMTrackerList.aspx" _
                    & "?ParamInfo=" & Trim(strRepID) & "&OptionID=" & Trim(strOptionID) & "&CommunityID=" _
                    & "&setDefValue=' + sDefValue + '&SetText=' + sDefText + '&FullSetText=' + sFullText + '" _
                    & "&SearchID=" & strSearchID & "&SearchText=" & strSearchText & "&MoreCriteria=" & FrontObject.FixURL(strMoreCriteria, False) & "&NavSearch=&EntryMode=2';"
                Return strURL
            End If
            ' -----------------------------------------------------------------

            ' -------- TnA Alert ----------------------------------------------
            If Trim(strRepID) = "TnAPending" Then
                strURL = "window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/TnA/TnAPending.aspx" _
                    & "?OptionID=" & Trim(strOptionID) & "&TempHdrID=" & strTempHdrID & "" _
                    & "&hdParam=' + sDefValue + '&hdParamText=' + sDefText" _
                    & ");"
                Return strURL
            End If
            ' -----------------------------------------------------------------

            ' -------- Shipment Tracking --------------------------------------
            If Trim(strRepID) = "ShipmentTrack" Then
                strURL = "window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/ShipmentTracking.aspx" _
                    & "?OptionID=" & Trim(strOptionID) & "" _
                    & "&hdParam=' + sDefValue + '&hdParamText=' + sDefText" _
                    & ");"
                Return strURL
            End If
            ' -----------------------------------------------------------------

            ' -------- Report Config User List --------------------------------
            If Trim(strRepID) = "071A" Then
                strURL = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportConfigureRights.aspx"
                strParam = "ParamInfo=" & Trim(strRepID) & "&OptionID=" & Trim(strOptionID) & "&ParamInfo=" & Chr(34) & " + sDefValue + " & Chr(34) & "&ParamText=" & Chr(34) & " + sDefText + " & Chr(34) & ""
                strURL = "OpenFormParamEx(" & Chr(34) & strURL & Chr(34) & ", " & Chr(34) & strParam & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", 2);"
                Return strURL
            End If
            ' -----------------------------------------------------------------

            ' -------- Crystal Report -----------------------------------------
            If InStr("__MIS071__MIS072__ASSOCIATEPROFILE__", "_" & Trim(strRepID) & "_") > 0 Then
                strURL = "jsOpenCrystalReport('" & Trim(strRepID) & "', '" & Trim(strOptionID) & "', 0, " _
                    & " sDefValue, '', '" & Replace(Trim(strSearchID), "'", "&#39;") & "|" & FrontObject.FixURL(strMoreCriteria, False) & "');"
                Return strURL
            End If
            ' -----------------------------------------------------------------

            Dim iReport As Integer '' 0 - DtToHTML; 1 - SpecialDtToHTML
            ' -------- Identify Report ----------------------------------------
            If Mid(strRepID, 1, 3) = "MIS" AndAlso InStr("__MIS044__MIS080__MIS082__", "_" & Trim(strRepID) & "_") < 1 Then
                iReport = 1
            ElseIf Mid(strRepID, 1, 3) = "STK" AndAlso InStr("__STK076__STK077__", "_" & Trim(strRepID) & "_") < 1 Then
                iReport = 1
            ElseIf InStr("__Ven011__", "_" & Trim(strRepID) & "_") > 0 Then
                iReport = 1
            Else : iReport = 0
            End If
            ' -----------------------------------------------------------------

            ' -------- Build URL ----------------------------------------------
            strURL = "jsOpenReport('" & Trim(strRepID) & "', '" & Trim(strOptionID) & "', " & IIf(iReport > 0, "2", "1") & ", 0, 0, 1, " _
                & " sDefValue, sDefText, sFullText, '" & Trim(strSearchID) & "', '" & Trim(strSearchText) & "', '" & Trim(strSearchGo) & "', " _
                & " '" & FrontObject.FixURL(strMoreCriteria, False) & "', sURepDs, sURepID, " _
                & " " & Val(intSkipSelSetting) & ", " & Val(intDONOTLoadSelSetting) & ", 0);"
            ' -----------------------------------------------------------------

            Return strURL
        End Function

        Public Function BuildClientSideScript_ValidateObjectValues() As String
            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = "function jsValidateObjectValues() {" & vbNewLine

            strSomeScript &= "    var oObj1, oObj2, sVal;" & vbNewLine
            '' ----- Validate all existing dates ---------------------------------------
            For iLoop = 0 To 19
                strSomeScript &= "  oObj1 = GetObjectByID('dt" & (iLoop + 1) & "');" & vbNewLine
                strSomeScript &= "  if (oObj1 != null) " & vbNewLine
                strSomeScript &= "      ValidatingDateField(oObj1, 0, 'hdDT" & (iLoop + 1) & "', 0, " & IIf(Val(strDateVal(iLoop)) > 0, "1", "0") & ");" & vbNewLine
            Next
            '' -------------------------------------------------------------------------

            '' ----- Validate Period - Swap If Required --------------------------------
            strSomeScript &= "  oObj1 = GetObjectByID('dt2'); oObj2 = GetObjectByID('dt3');" & vbNewLine
            strSomeScript &= "  if(oObj1 != null && oObj2 != null) {" & vbNewLine
            strSomeScript &= "      if(compareDateV5(oObj1.value, oObj2.value, 0) > 0) {" & vbNewLine
            strSomeScript &= "          var sVal = oObj1.value;" & vbNewLine
            strSomeScript &= "          oObj1.value = oObj2.value; SetValueByID('hdDT2', '', oObj2.value);" & vbNewLine
            strSomeScript &= "          oObj2.value =sVal;  SetValueByID('hdDT3', '', sVal);" & vbNewLine
            strSomeScript &= "      }" & vbNewLine
            strSomeScript &= "  }" & vbNewLine

            strSomeScript &= "  oObj1 = GetObjectByID('dt1'); oObj2 = GetObjectByID('dt4');" & vbNewLine
            strSomeScript &= "  if(oObj1 != null && oObj2 != null) {" & vbNewLine
            strSomeScript &= "      if(compareDateV5(oObj1.value, oObj2.value, 0) > 0) {" & vbNewLine
            strSomeScript &= "          var sVal = oObj1.value;" & vbNewLine
            strSomeScript &= "          oObj1.value = oObj2.value; SetValueByID('hdDT1', '', oObj2.value);" & vbNewLine
            strSomeScript &= "          oObj2.value =sVal;  SetValueByID('hdDT4', '', sVal);" & vbNewLine
            strSomeScript &= "      }" & vbNewLine
            strSomeScript &= "  }" & vbNewLine
            '' -------------------------------------------------------------------------

            '' ----- Validate Fiscal Year ----------------------------------------------
            If Trim(strDateCaption(1)) <> "" And Trim(strDateCaption(2)) <> "" And (Val(strDateVal(1)) > 5 Or Val(strDateVal(2)) > 5) Then
                strSomeScript &= "  oObj1 = GetObjectByID('dt2'); oObj2 = GetObjectByID('dt3');" & vbNewLine
                strSomeScript &= "  if(oObj1 == null || IsBlank(oObj1.value) || oObj2 == null || IsBlank(oObj2.value)) return false;" & vbNewLine

                strSomeScript &= "  sVal = SelectionCriteria.CheckFiscalYear(oObj1.value, oObj2.value);" & vbNewLine
                strSomeScript &= "  if(sVal == null || !IsBlank(sVal.value)) {" & vbNewLine
                strSomeScript &= "      oObj1.value = sVal.value; SetValueByID('hdDT2', '', sVal.value);" & vbNewLine
                strSomeScript &= "      alert('Incorrect period: Cannot generate the " & Replace(strRepName, "'", "&#39;") & " across financial years.\n\nThe date range does not belong to the same financial year and is being fixed.\nPlease review and generate report');" & vbNewLine
                strSomeScript &= "      oObj1.focus();" & vbNewLine
                strSomeScript &= "      return false;" & vbNewLine
                strSomeScript &= "  }" & vbNewLine
            End If
            '' -------------------------------------------------------------------------
            strSomeScript &= "  return true;" & vbNewLine
            strSomeScript &= "}" & vbNewLine

            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SelectionCriteria,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            'Define Inside PreInit Method----------------------------------------By Deepak
            ' ---- Include Script Files --------------------------------------------
            'Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            'Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------
            'Define Inside PreInit Method----------------------------------------By Deepak


            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('SELECTIONCRITERIA', SelectionCriteria, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- Selection Criteria ----------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("SelectionCriteriaJS", "Scripts/SelectionCriteria.js")
            sbScript.Append(BuildClientSideScript_SelectionCriteria())
            '' ----------------------------------------------------------------------

            '' ---- Activity Criteria List ------------------------------------------
            If Trim(strActivityGenID) <> "" Then
                Page.ClientScript.RegisterClientScriptInclude("SelectionActivityHTC_JS", "Scripts/SelectionActivity.js")
                sbScript.Append(BuildClientSideScript_ActivityCriteriaList())
            End If
            '' ----------------------------------------------------------------------

            '' ---- Days Slab -------------------------------------------------------
            If intDaysSlab > 0 Then
                Page.ClientScript.RegisterClientScriptInclude("SelectionDaysSlabsHTC_JS", "Scripts/SelectionDaysSlabs.js")
                sbScript.Append(BuildClientSideScript_DaysSlabs())
            End If
            '' ----------------------------------------------------------------------

            ''----Amount Slab--------------------------------------------------------By DK 12OCT2015(ABAZE Customization)
            If intAmountSlab > 0 Then
                Page.ClientScript.RegisterClientScriptInclude("SelectionAmountSlabsHTC_JS", "Scripts/SelectionAmountsSlabs.js")
                sbScript.Append(BuildClientSideScript_AmountSlabs())
            End If
            '' ----------------------------------------------------------------------

            '' ---- Set Object Values -----------------------------------------------
            sbScript.Append(BuildClientSideScript_SetObjectValues())
            sbScript.Append(BuildClientSideScript_GetObjectValues())
            sbScript.Append(BuildClientSideScript_ValidateObjectValues())
            '' ----------------------------------------------------------------------

            ' Start - Changes in Selection Crieteria for MIS Purchase Rate Comparison Report By Amit Tiwari On 11-Dec-2014 
            If strRepID = "MISPurRateComparison" Then
                sbScript.Append("function CBOOnChange() { " & vbNewLine)
                sbScript.Append("  var cbo6=document.getElementById('cbo6'); " & vbNewLine)
                sbScript.Append("  var cbo13=document.getElementById('cbo13'); " & vbNewLine)
                sbScript.Append("  var cbo14=document.getElementById('cbo14'); " & vbNewLine)
                sbScript.Append("  " & vbNewLine)

                sbScript.Append(" if(cbo6.value==1) { " & vbNewLine)
                sbScript.Append("  FillComboStringByID('cbo13', 'Vendor~1|Item~2', '',''); " & vbNewLine)
                sbScript.Append("  FillComboStringByID('cbo14', 'Item~2|Vendor~1', '',''); " & vbNewLine)
                sbScript.Append("  cbo13.disabled = cbo13.options.length < 1; " & vbNewLine)
                sbScript.Append("  cbo14.disabled = cbo14.options.length < 1 ; " & vbNewLine)
                sbScript.Append(" } " & vbNewLine)

                sbScript.Append(" else if(cbo6.value==2) { " & vbNewLine)
                sbScript.Append("  FillComboStringByID('cbo13', 'Supplier~3|Material~4', '',''); " & vbNewLine)
                sbScript.Append("  FillComboStringByID('cbo14', 'Material~4|Supplier~3', '',''); " & vbNewLine)
                sbScript.Append("  cbo13.disabled = cbo13.options.length < 1; " & vbNewLine)
                sbScript.Append("  cbo14.disabled = cbo14.options.length < 1 ; " & vbNewLine)
                sbScript.Append(" } " & vbNewLine)

                sbScript.Append("else { " & vbNewLine)
                sbScript.Append(" FillComboStringByID('cbo13', 'None~0', '',''); " & vbNewLine)
                sbScript.Append(" FillComboStringByID('cbo14', 'None~0', '',''); " & vbNewLine)
                sbScript.Append(" } " & vbNewLine)

                sbScript.Append(" } " & vbNewLine)

                sbScript.Append("function MISPurRateComparison() {" & vbNewLine)
                sbScript.Append(" var cbo6=document.getElementById('cbo6'); " & vbNewLine)
                sbScript.Append(" cbo6.setAttribute('onChange', 'CBOOnChange()'); " & vbNewLine)

                sbScript.Append(" } " & vbNewLine)

            End If

            sbScript.Append("MISPurRateComparison();" & vbNewLine)
            ' End - Changes in Selection Crieteria for MIS Purchase Rate Comparison Report By Amit Tiwari On 11-Dec-2014 

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append("   var sVal;" & vbNewLine)

            sbScript.Append("   sVal = ((" & intBehaviour & " == 1) ? '" & IIf(strRepID = "020", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~16"), "View") & "' : '" & IIf(strRepID = "020", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~33"), "Select") & "');" & vbNewLine)
            sbScript.Append("   SetValueByID('btnSaveData', '', sVal);" & vbNewLine)
            sbScript.Append("   SetValueByID('btnSaveData2', '', sVal);" & vbNewLine)

            sbScript.Append("   jsSetObjectValue();" & vbNewLine)
            sbScript.Append(" CBOOnChange(); " & vbNewLine)     ' Call CBOChange Function on Page Load, Added By Amit Tiwari On 22-Dec-2014
            sbScript.Append("}" & vbNewLine)

            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region

#Region "Skip Selection Criteria"
        'Skip Selection Criteria Method--------------------------------------------------By Deepak 12Nov 2014
        Public Sub SkipSelectionCriteria()
            Dim strSkip As String
            strOptionID = Trim(Request("OptionID"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            'Query String Data Fetch
            strRepID = Trim(Request("ParamInfo"))
            strSearchGo = Trim(Request("SearchGo"))
            strDefValue = Trim(Request("setDefValue"))
            strSetText = Trim(Request("SetText"))
            strMoreCriteria = Trim(Request("MoreCriteria"))
            strTrackingID = Trim(Request("TrackOption"))
            strSearchID = Trim(Request("SearchID"))               ' Default text in HTC
            strSearchText = Trim(Request("SearchText"))               ' Default text in HTC
            intDisplayColNo = Val(Trim(Request("intDisplayCol")))
            strURepID = Trim(Request("URepID"))                       'On Demand Report Generation
            'Query String Data Fetch


            'If Advance Search Page Open Then Exits Loop---------------Deepak
            If strDefValue <> "" Or strSearchGo <> "" Or strRepID = "" Then
                blnSkipSelection = False
                Exit Sub
            End If
            'If Advance Search Page Open Then Exits Loop---------------Deepak
            blnSkipSelection = True
            intSkipSelection = 0
            'Load Report Config
            LoadLastDetails()
            FillExistDetails()
            'Load Report Config

            If intSkipSelection < 1 Or strDefValue = "" Then
                blnSkipSelection = False
                Exit Sub
            End If


            If strDefValue = "" Then
                blnSkipSelection = False
                Exit Sub
            End If


            strSkip = BuildClientSideScript_OpenReportSkip(strDefValue, strSetText, strRepID, strMoreCriteria)

            If strSkip = "" Then
                blnSkipSelection = False
                Exit Sub
            End If
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "script", strSkip, True)
        End Sub

        'Report Heading List-------------------------------------------------------------By Deepak 12Nov 2014
        Private Function SelectionHeading(ByVal strRep_ID As String) As String
            Dim strRep_Name As String
            strRep_Name = "Selection Criteria"
            If Mid(strRep_ID, 1, 3) = "MIS" Then
                Select Case strRep_ID
                    Case "MIS092"   ' 092 - Payment Ageing
                        strRep_Name = "Selection Criteria - Payment Ageing "
                    Case "MISASS0"
                        strRepName = "Associate Count"
                    Case "MIS016"                    ' MIS016 - Vendor (Sample Request) Quotation Analysis
                        strRep_Name = "Selection Criteria - Vendor" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Quotation Analysis"
                    Case "MIS017"                    ' MIS017 - Sample Request Statistical Analysis
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Statistical Analysis"
                    Case "MIS018"           ' MIS018 - Product Development Activity Ageing
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Activity Ageing"
                    Case "MIS018N"           ' MIS018N - Product Development Pending to Process
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Pending to Process"
                    Case "MIS019"           ' MIS019 - Product Development Rejection Count
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Rejection Count"
                    Case "MIS020"                    ' MIS020 - Sample Request Hit Rate
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Hit Rate"
                    Case "MIS021"                    ' 021 - Sampling Periodic Comparison
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Periodic Comparison"

                    Case "MIS022"                    ' 022 - Sampling Through Put
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Throughput"

                    Case "MIS028"         ' 028 - Sampling Alert Summary
                        strRep_Name = "Selection Criteria -" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " Alert Summary"

                    Case "MIS022C"                    ' MIS022C - Commission Statement - MIS
                        strRep_Name = "Selection Criteria - Commission Statement"

                    Case "MIS023C"                    ' MIS023C - Commission Statement - Po Wise
                        strRep_Name = "Selection Criteria - PO Wise Commission Statement"

                    Case "MIS024C"                    ' MIS024C - Commission Fund Flow - Periodic Comparison
                        strRep_Name = "Selection Criteria - Commission Periodic Comparison"

                    Case "MIS025C"                    ' MIS024C - Commission Fund Flow - Periodic Comparison
                        strRep_Name = "Selection Criteria - Commission Periodic Projection"

                    Case "MIS026C"                    ' MIS026C - Commission Receipt Periodic comparison
                        strRep_Name = "Selection Criteria - Commission Receipt Periodic comparison"

                    Case "MIS085"                    ' MIS085 - Customer PO Columnar - MIS
                        strRep_Name = "Selection Criteria - Customer Order Status - Columnar"

                    Case "MIS217"    ' PO Tracking Advanced
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr("900011") & " Tracking (Advance)"

                    Case "MIS217ITEM"   ' PO Tracking Statement(Item Wise)
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr("900011") & " Tracking Statement(Item Wise)"

                    Case "MIS065"    ' PO Tracking Advanced New 
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr("900011") & " Tracking (Advance)"

                    Case "MIS219N"      ' MIS219N Customer PO Not Allocated / TNA Not Generated Count
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " - Pending to Process"

                    Case "MIS219"         ' MIS219 - PO Activity Ageing
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Activity Ageing"

                    Case "MIS220"         ' 220 - PO Rejection Count
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Rejection Count"

                    Case "MIS230"         ' MIS230 - PO Production Planning
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Production Planning"

                    Case "MIS061", "MIS062"     ' 061 - Quality Analysis; 062 - Quality Throughput
                        strRep_Name = "Selection Criteria -" & IIf(strRepID = "MIS061", " Quality Analysis", " Quality Throughput")

                    Case "MIS071", "MIS072"          ' 071 - PO Periodic Comparison; 072 - PO Growth Comparison - via Crystal Report
                        strRep_Name = "Selection Criteria - PO " & IIf(strRep_ID = "MIS072", "Growth", "Periodic") & " Comparison"

                    Case "MIS068"         ' 068 - PO Alert Summary
                        strRep_Name = "Selection Criteria -" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Alert Summary"

                    Case "MIS054", "MIS054PO"           ' Purchase Order Statement
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr(IIf(strRep_ID = "MIS054PO", "900012", "900011")) & " Statement"

                    Case "MIS074"           ' Purchase Order Status Summary
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr("900011") & " Status Summary"

                    Case "MIS083"           ' PO Shipment Summary
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr("900011") & " Shipment Summary"

                    Case "MIS076"
                        strRep_Name = "Customer PO Performance Report "

                    Case "MISQVSPO"         ' MISQVSPO - Quatation VS Customer PO Count
                        strRep_Name = "Selection Criteria - Quotation VS " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Count"

                    Case "MIS077"
                        strRep_Name = "Delivery Performance - Delay Analysis"
                    Case "MIS084", "MIS084A", "MIS084B", "MIS084C", "MIS084D", "MIS084E"           ' Business Snapshot
                        Select Case strRep_ID
                            Case "MIS084A"           ' Business Revenue Growth Comparison
                                strRep_Name = "Selection Criteria - Business Revenue Growth Comparison"
                            Case "MIS084B"           ' On-Time Deliveries Comparison
                                strRep_Name = "Selection Criteria - On-Time Deliveries Comparison"
                            Case "MIS084C"           ' Claims Comparison
                                strRep_Name = "Selection Criteria - Claims Comparison"
                            Case "MIS084D"           ' Inspection Summaries
                                strRep_Name = "Selection Criteria - Inspection Summaries"
                            Case "MIS084E"           ' Compliance Status
                                strRep_Name = "Selection Criteria - Compliance Status"
                            Case "MIS084"            ' Business Snapshot
                                strRep_Name = "Selection Criteria - Business Snapshot"
                                setChktCaption("Business Revenue|On-time Deliveries|Claims Comparison|Inspections Summaries|Compliance Status")
                        End Select

                    Case "MIS064"         ' MIS064 - Inspection Periodic Summary 
                        strRep_Name = "Selection Criteria - Inspection Periodic Summary"

                    Case "MIS066"         ' 084P - Inspection Defect Summary 
                        strRep_Name = "Selection Criteria - Inspection Defect Summary"

                    Case "MIS070"         ' MIS070 - Inspection Planning
                        strRep_Name = "Selection Criteria - Inspection Planning"

                    Case "MIS172"         ' MIS172 - Technician Work Status
                        strRep_Name = "Selection Criteria - Technician Work Status"

                    Case "MIS088", "MIS089"          ' 071 - PO Periodic Comparison; 072 - PO Growth Comparison
                        strRep_Name = IIf(strRep_ID = "MIS088", "Selection Criteria - Purchase Order Periodic Comparison", "Selection Criteria - Purchase Order Growth Comparison")
                    Case "MIS081"        ' 081 - PO Analysis New
                        strRep_Name = "Selection Criteria - Order Analysis"

                    Case "MIS082"
                        strRep_Name = "Selection Criteria - "
                        strRep_Name &= IIf(intDisplayColNo = 1, "Open Order", IIf(intDisplayColNo = 2, "New Orders Received", IIf(intDisplayColNo = 22, "Total of New Orders Received", IIf(intDisplayColNo = 25, "Total of Shipment Targeted", IIf(intDisplayColNo = 26, "Total Of Orders Shipped", IIf(intDisplayColNo = 27, "Total Of Cancelled Shipment", IIf(intDisplayColNo = 3, "Total Orders To Execute", IIf(intDisplayColNo = 4, "Shipment Backlog", IIf(intDisplayColNo = 5, "Shipment Targeted", IIf(intDisplayColNo = 6, "Order Shipped", IIf(intDisplayColNo = 7, "Cancelled Shipment", IIf(intDisplayColNo = 8, "Balance Shipment", "Pending Orders To Execute"))))))))))))
                    Case "MIS080"        ' Order Execution Time Cycle
                        strRep_Name = "Selection Criteria - PO Execution Time Cycle"

                    Case "MIS055"          'MIS055 - Vendor Performance
                        strRep_Name = "Selection Criteria - Vendor Perfomance"

                    Case "MISPUList"       'MISPUList - Production Unit Output Report Done By Amit Tiwari
                        strRep_Name = "Selection Criteria - Production Unit Output Report"

                    Case "MISCSMWisePurReq"       'MISCSMWisePurReq - Customer Supplier And Material Wise Purchase Requirement Report Done By Amit Tiwari
                        strRep_Name = "Selection Criteria - Customer Supplier And Material Wise Purchase Requirement Report"

                    Case "MISPurRateComparison"       'MISPurRateComparison - Purchase Rate Comparison Report Done By Amit Tiwari
                        strRep_Name = "Selection Criteria - Purchase Rate Comparison Report"
                    Case "MIS_MRP01"
                        strRep_Name = "Selection Criteria - Customer PO- MRP Comparison "
                        'Buyer Ease Express
                    Case "MIS_ENQ01"
                        strRep_Name = "Selection Criteria -Enquiry VS Quotation"

                    Case "MIS_MRP27"
                        strRep_Name = "Selection Criteria - MRP Profitability Report"

                    Case "MIS_WIP"
                        strRep_Name = "Selection Criteria - WIP"

                    Case "MIS_CashReq"
                        strRep_Name = "Selection Criteria - Cash Requirement"

                    Case "MIS_TaskToDo"
                        strRep_Name = "Task To Do (Advance)"

                    Case Else
                        strRep_Name = "Feature not Implemented yet"

                End Select
            Else
                Select Case strRep_ID
                    Case "TaskToDoAdv"
                        strRep_Name = "Advance Search -Task To Do Advance"
                    Case "CALLITEM"
                        strRep_Name = "Advance Search -Total Items"
                    Case "301008000", "301063000"
                        strRep_Name = "Advance Search - " & IIf(strRep_ID = "301008000", "Sample Invoice", "Product Offer")
                    Case "009", "009ITM", "009LD", "009PO" ' PO Nav
                        strRep_Name = "Advance Search - " & POFxn.GetPOTypeDescr(IIf(strRep_ID = "009PO", "900012", "900011"))
                    Case "017", "017PO", "017IL"  ' PO Listing
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr(IIf(strRep_ID = "017PO", "900012", "900011"))
                    Case "217", "217PO", "317"        ' PO Tracking, PO History
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr(IIf(strRep_ID = "217PO", "900012", "900011")) & " " & IIf(strRep_ID = "317", "History", "Tracking")
                    Case "217QA"                ' PO QA MIS
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr("900011") & " - QA MIS"
                    Case "218"  ' Pre Production
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr("900011") & " Tracking"
                    Case "221"              ' PO Tracking (Extended)
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr("900011") & " Tracking (Extended)"
                    Case "019"  ' PO Vs Shipment Report
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr("900011") & " vs Shipment Listing"
                    Case "219", "219PO"          ' PO Modification Log 
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr(IIf(strRep_ID = "219PO", "900012", "900011")) & " Modification Log"
                    Case "119", "119PO"              ' Test Report Status Listing
                        strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr(IIf(strRep_ID = "119PO", "900012", "900011")) & " - Test Report Status"
                    Case "343", "344"         ' Production Status,Procurement Status 
                        strRep_Name = "Selection Criteria - " & IIf(strRep_ID = "343", "Production Status ", "Procurement Status ")
                    Case "012045"  ' PO Exceptions
                        strRep_Name = "Selection Criteria - Purchase Order Alerts & Exceptions"
                    Case "226"  ' Sales Order Item Help
                        strRep_Name = "Advance Search - Sales Order Item Detail "
                    Case "301069000"  ' PO EDI Nav
                        strRep_Name = "Advance Search - EDI Purchase Order"
                    Case "032_1", "032_0"          ' Stock Nav
                        strRep_Name = "Advance Search - " & IIf(strRep_ID = "032_1", "Stock Transactions-FG ", "Stock Transactions-RM ")
                    Case "STK076", "STK077", "STK078"  ' Stock Statement
                        strRep_Name = IIf(strRep_ID = "STK076", "Stock Statement - FG", IIf(strRep_ID = "STK077", "Stock Statement - RM", "Stock Ledger - FG"))
                    Case "STK079", "STK080", "STK083"
                        strRep_Name = IIf(strRep_ID = "STK079", "Stock Ledger - RM", IIf(strRep_ID = "STK080", "Stock in-hand (Location wise) - FG", "Stock in-hand (Location wise) - RM"))
                    Case "STK081", "STK084"         ' Stock - Age Analysis
                        strRep_Name = "Advance Search - " & IIf(strRep_ID = "STK081", "Stock - Age Analysis - FG", "Stock - Age Analysis - RM ")
                    Case "011"  ' Style Library Nav Advance Search 
                        strRep_Name = "Advance Search - Style Library"
                    Case "Ven011"  ' Vendor Style Library - 2
                        strRep_Name = "Advance Search - Item Master"
                    Case "Q10"  ' Quality Defect Nav
                        strRep_Name = "Advance Search - Quality Checklist & Defects "
                    Case "010", "016"  ' Sampling Nav And Listing
                        strRep_Name = "Advance Search - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & IIf(strRep_ID = "016", " Listing", "")
                    Case "012047"  ' SR Exceptions
                        strRep_Name = "Selection Criteria - " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Alerts & Exceptions"
                    Case "PM001"        'Product Development Tracker
                        strRep_Name = "Selection Criteria - Product Development Tracker"
                    Case "301069100"  ' SR EDI Nav
                        strRep_Name = "Advance Search - EDI Sample Request"
                    Case "301069200"  ' DSR EDI Nav
                        strRep_Name = "Advance Search - EDI DSR"
                    Case "018", "018SO", "018PO"  ' Q R PO Item Detais (From QR Nav)
                        If strRepID = "018" Then
                            strRep_Name = "Advance Search - PO Item Detail "
                        Else
                            strRep_Name = "Selection Criteria - " & POFxn.GetPOTypeDescr(IIf(strRep_ID = "018PO", "900012", "900011"))
                        End If
                    Case "020"  ' Q R
                        strRep_Name = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~341")
                    Case "120"  ' Q R
                        strRep_Name = "Selection Criteria - Inspection Report Listing"
                    Case "120A"  ' J&J
                        strRep_Name = "Selection Criteria - Inspection Report Listing"
                    Case "220"  ' Q R Calendar
                        strRep_Name = "Selection Criteria - Inspection Calendar"
                    Case "021"  ' Invoice Nav
                        strRep_Name = "Selection Criteria - Shipping Invoice"
                    Case "026", "026ALL"  ' Invoice PO Item Help
                        strRep_Name = "Advance Search - PO Item Detail "
                    Case "023"  ' Shipping Consoliation Nav Advance Search
                        strRep_Name = "Advance Search - Shipping Consolidation"
                    Case "024"  ' Inital Consolidation POItemHelp Advance Search
                        strRep_Name = "Advance Search - PO Item Detail"
                    Case "0280"  ' PO Consoliation Advance Search
                        strRep_Name = "Selection Criteria - PO Consolidation (Final)"
                    Case "022"  ' Invoice Payment
                        strRep_Name = "Selection Criteria - Payment"
                    Case "022LC"  ' LC Invoice Payment
                        strRep_Name = "Selection Criteria - LC Payment"
                    Case "022C"  ' Commision Listing
                        strRep_Name = "Advance Search - Commission Listing"
                    Case "025"  ' Claims
                        strRep_Name = "Selection Criteria - Claim "
                    Case "QI018"  ' Quality Issue
                        strRep_Name = "Selection Criteria - Quality Issue "
                    Case "DN01"
                        strRep_Name = "Advance Search - Commission Note "
                    Case "DN02"
                        strRep_Name = "Advance Search - Commission Receipt "
                    Case "ASSO03"                  ' Customer Listing
                        strRep_Name = "Selection Criteria - Customer Department wise taxes"
                    Case "ASSO01"                  ' Customer Listing
                        strRep_Name = "Selection Criteria - Customer"
                    Case "ASSO02"                  ' Vendor Listing
                        strRep_Name = "Selection Criteria - Vendor"
                    Case "ASSO16"                  ' Supplier Listing
                        strRep_Name = "Selection Criteria - Supplier"
                    Case "ASSO17"                  ' Processor Listing
                        strRep_Name = "Selection Criteria - Processor"
                    Case "ASSO18"                  ' Jobworker Listing
                        strRep_Name = "Selection Criteria - Jobworker"
                    Case "ASSO21"                  ' Liasion Agencies
                        strRep_Name = "Selection Criteria - Liasion Agencies"
                    Case "ASSO81"                  ' Yellow Pages Listing
                        strRep_Name = "Selection Criteria - Yellow Pages"
                    Case "ASSO82"                  ' Personal Address Book Listing
                        strRep_Name = "Selection Criteria - Personal Address Book"
                    Case "ASSO91"                  ' Company Information
                        strRep_Name = "Selection Criteria - Company Information"
                    Case "AADD01", "AADD02", "AADD21", "AADD81", "AADD82", "AADD91"               ' Associate Address Listing
                        If strRep_ID = "AADD01" Then
                            strRep_Name = "Selection Criteria - Customer Address Listing "
                        ElseIf strRep_ID = "AADD02" Then
                            strRep_Name = "Selection Criteria - Vendor Address Listing "
                        ElseIf strRep_ID = "AADD21" Then
                            strRep_Name = "Selection Criteria - Liasion Agencies' Address Listing "
                        ElseIf strRep_ID = "AADD81" Then
                            strRep_Name = "Selection Criteria - Yellow Pages Address Listing "
                        ElseIf strRepID = "AADD82" Then
                            strRep_Name = "Selection Criteria - Personal Book Address Listing "
                        ElseIf strRep_ID = "AADD91" Then
                            strRep_Name = "Selection Criteria - Company Address Listing "
                        End If
                    Case "ACON01", "ACON02", "ACON21", "ACON81", "ACON82", "ACON91"                  ' Associate Contact Listing
                        If strRepID = "ACON01" Then
                            strRep_Name = "Selection Criteria - Customer Contact Listing "
                        ElseIf strRep_ID = "ACON02" Then
                            strRep_Name = "Selection Criteria - Vendor Contact Listing "
                        ElseIf strRep_ID = "ACON21" Then
                            strRep_Name = "Selection Criteria - Liasion Agencies' Contact Listing "
                        ElseIf strRep_ID = "ACON81" Then
                            strRep_Name = "Selection Criteria - Yellow Pages Contact Listing "
                        ElseIf strRep_ID = "ACON82" Then
                            strRep_Name = "Selection Criteria - Personal Book Contact Listing "
                        ElseIf strRep_ID = "ACON91" Then
                            strRep_Name = "Selection Criteria - Company Contact Listing "
                        End If
                    Case "CUSTDEPT"                  ' Customer Department Listing
                        strRep_Name = "Selection Criteria - Department Listing"
                    Case "ASSOCIATEPROFILE"     'Printing Criteria for Associate
                        If Trim(strMoreCriteria) = "01" Then     'Customer
                            strRep_Name = "Selection Criteria - Customer Profile "
                        ElseIf Trim(strMoreCriteria) = "02" Then     'Vendor
                            strRep_Name = "Selection Criteria - Vendor Profile "
                        ElseIf Trim(strMoreCriteria) = "81" Then     'Yellow Pages
                            strRep_Name = "Selection Criteria - Yellow Pages "
                        ElseIf Trim(strMoreCriteria) = "82" Then     'Personal Address Book
                            strRep_Name = "Selection Criteria - Personal Address Book "
                        End If
                    Case "027"  ' Compliance Audit Nav Advance Search 
                        strRepName = "Advance Search - Compliance Audit"
                    Case "127"  ' Compliance Audit Nav Advance Search 
                        strRep_Name = "Selection Criteria - Compliance Audit"
                    Case "071"  'Report Configuration Advance seacrh and Report Configuration Listing
                        strRep_Name = "Selection Criteria-Report Configuration"
                    Case "071A"  'Report Configuration Advance seacrh and Report Configuration Listing
                        strRep_Name = "Selection Criteria-Report Configuration User List"
                    Case "012048"  ' Task to-do
                        strRep_Name = "Selection Criteria - Task to-do"
                    Case "ADMDA1"      ' DATA AUDIT
                        strRep_Name = "Selection Criteria - Data Audit"
                    Case "096"
                        strRep_Name = "Selection Criteria - Comment Log"
                    Case "018POL"  ' Product Offer Listing
                        strRep_Name = "Selection Criteria - " & "Product Offer"
                    Case "016SIL"  ' Sample Invoice Listing
                        strRep_Name = "Selection Criteria - " & "Sample Invoice"
                    Case "PI01" ' PI Nav
                        strRep_Name = "Advance Search - Performa Invoice"
                    Case "VPOID_01", "VPOID_11", "VPOID_31", "VPOID_36", "VPO_01L", "VPO_11L", "VPO_31L", "VPO_36L" 'Vendor PO Listing - 01 Supplier PO, 11 Process Order, 31 Job Work Order, 36 Internal Work Order 
                        strRep_Name = "Advance Search - " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & IIf(strRep_ID = "VPOID_01" OrElse strRep_ID = "VPOID_01L", "32", IIf(strRep_ID = "VPOID_11" OrElse strRep_ID = "VPOID_11L", "34", IIf(strRep_ID = "VPOID_31" OrElse strRep_ID = "VPOID_31L", "36", "38"))) & "~01"))
                    Case "PROD_FeedBack" ' PI Nav
                        strRep_Name = "Advance Search - Production Feedback "
                    Case "VPO_InvL"         ' VPO Invoice Listing
                        strRep_Name = "Selection Criteria - Invoice Listing "
                    Case "TaskCalendar"
                        strRep_Name = "Advance Search - Task Calendar "
                    Case "VPO_PaymentDetails"
                        strRep_Name = "Advance Search - Payment Details "
                    Case "VPO_InvoiceNav"
                        strRep_Name = "Advance Search - Invoice Navigation "
                    Case "MISItemStatus"
                        strRep_Name = "Selection Crieteria - Item/Material Status Summary "
                    Case "PO_MATALL"
                        strRep_Name = "Selection Criteria -Material Allocation against PO"
                    Case "MatAllocL"
                        strRep_Name = "Selection Criteria - Material Allocation against PO Listing"
                    Case "EMAILLOG"
                        strRep_Name = "Selection Criteria - Email Log"
                    Case "OFFLINELOG"
                        strRep_Name = "Selection Criteria - Offline Access History"
                    Case "COSTSHEET"
                        strRep_Name = "Selection Criteria - Monthly Cast Sheet"
                    Case "ACNOTE"
                        strRep_Name = "Selection Criteria - Agent Commission Note"
                    Case "ACPAYMENT"
                        strRep_Name = "Selection Criteria - Agent Commission Note Payment"
                    Case "VPO_PDTL"
                        strRep_Name = "Selection Criteria - Payment Details Listing"
                    Case "ARTICLE39", "ARTICLE40", "ARTICLE39L", "ARTICLE40L"
                        strRep_Name = "Advance Search - Article " & IIf(strRep_ID = "ARTICLE40" Or strRep_ID = "ARTICLE40L", "Receive", "Issue")
                    Case "MRP_14"
                        strRep_Name = "Selection Criteria - MRP Consumption Monitoring"
                    Case Else
                        strRep_Name = "Feature not Implemented yet"
                End Select
            End If
            Return strRep_Name
        End Function
        'Skip Selection Criteria Script--------------------------------------------------By Deepak 12Nov 2014
        Public Function BuildClientSideScript_OpenReportSkip(ByVal sDefValue As String, ByVal sSetText As String, ByVal sRep_ID As String, ByVal sMoreCriteria As String) As String
            Dim strURL, strParam As String
            ' -------- PM Tracker ---------------------------------------------
            If Trim(sRep_ID) = "PM001" Then
                strURL = "parent.location = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/PMTracker/PMTrackerList.aspx" _
                    & "?ParamInfo=" & Trim(sRep_ID) & "&OptionID=" & Trim(strOptionID) & "&CommunityID=" _
                    & "&setDefValue='" & sDefValue & "'&SetText='" & sSetText & " '&FullSetText=" _
                    & "&SearchID=" & strSearchID & "&SearchText=" & strSearchText & "&MoreCriteria=" & FrontObject.FixURL(sMoreCriteria, False) & "&NavSearch=&EntryMode=2';"
                Return strURL
            End If
            ' -----------------------------------------------------------------
            ' -------- Report Config User List --------------------------------
            If Trim(sRep_ID) = "071A" Then
                strURL = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportConfigureRights.aspx"
                strParam = "ParamInfo=" & Trim(sRep_ID) & "&OptionID=" & Trim(strOptionID) & "&ParamInfo=" & Chr(34) & sDefValue & Chr(34) & "&ParamText=" & Chr(34) & sSetText & Chr(34) & ""
                strURL = "OpenFormParamEx(" & Chr(34) & strURL & Chr(34) & ", " & Chr(34) & strParam & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", 2);"
                Return strURL
            End If
            ' -----------------------------------------------------------------
            ' -------- Crystal Report -----------------------------------------
            If InStr("__MIS071__MIS072__ASSOCIATEPROFILE__", "_" & Trim(sRep_ID) & "_") > 0 Then
                strURL = "jsOpenCrystalReport_Skip('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "','" & Trim(sRep_ID) & "', '" & Trim(strOptionID) & "', 0, " _
                    & " sDefValue, '', '" & Replace(Trim(strSearchID), "'", "&#39;") & "|" & FrontObject.FixURL(strMoreCriteria, False) & "');"
                Return strURL
            End If
            ' -----------------------------------------------------------------

            Dim iReport As Integer '' 0 - DtToHTML; 1 - SpecialDtToHTML
            ' -------- Identify Report ----------------------------------------
            If Mid(sRep_ID, 1, 3) = "MIS" AndAlso InStr("__MIS044__MIS080__MIS082__", "_" & Trim(sRep_ID) & "_") < 1 Then
                iReport = 1
            ElseIf Mid(sRep_ID, 1, 3) = "STK" AndAlso InStr("__STK076__STK077__", "_" & Trim(sRep_ID) & "_") < 1 Then
                iReport = 1
            ElseIf InStr("__Ven011__", "_" & Trim(sRep_ID) & "_") > 0 Then
                iReport = 1
            Else : iReport = 0
            End If


            ' -------- Build URL On Skip Selection Criteria---------------------------------------------
            strURL = " jsOpenReport_Skip('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "','" & Trim(sRep_ID) & "', '" & Trim(strOptionID) & "', " & IIf(iReport > 0, "2", "1") & ", 0, 0, 1, " _
                & " '" & sDefValue & "', '" & sSetText & "', '', '" & Trim(strSearchID) & "', '" & Trim(strSearchText) & "', '" & Trim(strSearchGo) & "', " _
                & " '" & FrontObject.FixURL(sMoreCriteria, False) & "', '" & SelectionHeading(sRep_ID) & "', '" & sRep_ID & "', " _
                & " " & Val(intSkipSelSetting) & ", " & Val(intDONOTLoadSelSetting) & ", 0);"
            ' -----------------------------------------------------------------
            Return strURL
        End Function
#End Region

    End Class

End Namespace
