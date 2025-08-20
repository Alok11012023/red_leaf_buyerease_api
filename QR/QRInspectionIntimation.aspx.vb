Namespace BuyerEaseBH
    Partial Class QRInspectionIntimation
        Inherits System.Web.UI.Page
        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DicCapFxn As DictionaryCaption

        Public dtHdr, dtItemHdr, dtEmail As DataTable
        Public strOptionID, strpRowID, sbAddScript, sC1Win, sPostActionButton As String
        Public intInspectionMode, intInspectionPrintFormat, intVendorAcceptance As Integer
        Public IsPOApprovalEnabled, btnRefresh, blnHtmlLinkEnable As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(QRInspectionIntimation))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn, DicCapFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("QRHdrID"))
            sPostActionButton = Trim(Request("btnPostBack"))
            blnHtmlLinkEnable = True

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            DicCapFxn.LoadDictionaryCaption("51")
            Me.Title = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~567") & " " & FrontObject.removeZeros(strpRowID, 3) '"Send Intimation - No. "

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            If Trim(strpRowID) = "" Then Return False

            ' -- Load QR Feedback Hdr Details -----------------------------------
            strQry = " SELECT QRHdr.pRowID, QRHdr.POType, QRHdr.InspectionDt, ISNULL(sysStatus.MainDescr,'') As StatusDescr, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gdAct.MainDescr,'') As Activity, " & _
                " ActivityAbbrv = (CASE WHEN ISNULL(gdAct.Abbrv,'') <> '' Then ISNULL(gdAct.Abbrv,'') ELSE ISNULL(gdAct.MainDescr,'') END), " & _
                " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " CustomerAbbrv = /*(CASE WHEN ISNULL(Cust.Abbrv,'') <> '' Then ISNULL(Cust.Abbrv,'') ELSE */ISNULL(Cust.DisplayName,'') /*END)*/, " & _
                " ISNULL(QRHdr.CompanyID,'') as CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " VendorAbbrv = (CASE WHEN ISNULL(Ven.Abbrv,'') <> '' Then ISNULL(Ven.Abbrv,'') ELSE ISNULL(Ven.DisplayName,'') END), " & _
                " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(VenAdd.DisplayName, '') as VendorAddress, QRHdr.VendorContact," & _
                " ISNULL(shQR.UserName,'') As QR, ISNULL(sdQR.UserName,'') as Inspector, ISNULL(umQR.Email,'') As QREmail, " & _
                " ISNULL(QRHdr.VendorAcceptancePrintFormate,'') As VendorAcceptancePrintFormate, " & _
                " ISNULL(QRHdr.InvoiceNo,'') As InvoiceNo, ISNULL(QRHdr.NextActivityID,'') As NextActivityID, QRHdr.NextActivityPlanDate, " & _
                " ISNULL(QRHdr.InspectionMode,0) As InspectionMode, QRHdr.Status, QRHdr.recDt," & _
                " OthIntimationQRHdrID = ISNULL((SELECT Max(QRInt.QRHdrID) " & _
                "                       FROM QRPOIntimationDetails QRInt " & _
                "                       INNER JOIN QRFeedBackHdr QRHdr2 ON QRHdr2.pRowID = QRInt.QRHdrID " & _
                "                       WHERE ISNULL(QRInt.EmailID,'') <> '' " & _
                "                           AND QRHdr2.CustomerID = QRHdr.CustomerID " & _
                "                       	AND QRHdr2.VendorID = QRHdr.VendorID " & _
                "                           AND QRHdr2.QRID = QRHdr.QRID " & _
                "                       	AND QRHdr2.pRowID <> QRHdr.pRowID),''), " & _
                " PONumber = ISNULL(stuff ((SELECT Distinct ', ' + ISNULL(po.Buyerpono,'')" & _
                "                       from QRPOItemDtl QrItmDtl  " & _
                "                       LEFT JOIN POItemDtl Dtl on Dtl.pRowID = QrItmDtl.POItemDtlRowID  " & _
                "                       LEFT JOIN POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID  " & _
                "                       LEFT JOIN POHdr PO on PO.pRowID = Hdr.POID  " & _
                "                       Where QrItmDtl.QRHdrID  = QRHdr.pRowID  " & _
                "                           for xml path('') ),1,1,'') ,'') " & _
                " " & _
                " FROM QRFeedbackHdr QRHdr " & _
                " LEFT JOIN sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " LEFT JOIN AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " LEFT JOIN AssoHeader Co On CO.pRowID = QRHdr.CompanyID " & _
                " LEFT JOIN AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " LEFT JOIN AssoAddress VenAdd On VenAdd.pRowID = QRHdr.VendorAddress And VenAdd.AssoMainID = '02' " & _
                " LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " LEFT JOIN GenMst gdAct On gdAct.pGenRowID = QRHdr.ActivityId  " & _
                " Left Join UserMaster umQR On umQR.pUserID = shQR.HeadUserID " & _
                " WHERE QRHdr.pRowID = '" & strpRowID & "'"
            ' -------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            intInspectionMode = Val(dtHdr.Rows(0).Item("InspectionMode"))
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0


            ' -- Load Inspection Report PO Item Details -------------------------
            strQry = "SELECT QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrID, QRItem.QRPOItemHdrID, " & _
                " QRItem.AvailableQty, QRItem.AcceptedQty, " & _
                " " & _
                " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.pRowID,'') As POID, PO.POType, " & _
                " ISNULL(DtlItm.ItemDescr,'') As ItemDescr, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef," & _
                " ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                " " & IIf(intInspectionMode < 4, "ISNULL(Dtl.OrderQty, 0)", " ISNULL(POTnA.ReqdQty, 0) ") & " As OrderQty, " & _
                " ISNULL(Dtl.ColorID,'') As ColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, ISNULL(mm.ItemDescr,'') As BaseMatDescr," & _
                " " & _
                " ISNULL(QRItem.BaseMaterialID, '') As QRItemBaseMaterialID, ISNULL(QRItemMM.ItemDescr, '') As QRItemBaseMaterialDs, " & _
                " ISNULL(QRItem.BaseMaterial_AddOnInfo, '') As QRItemBaseMaterial_AddOnInfo, " & _
                " " & _
                " ISNULL((Select Top 1 gdSz.SizeGroupDescr From POItemDtlSizeDtl poSz " & _
                "           Inner Join GenSizeGroupMst gdSz on gdSz.pRowID = poSz.ItemSizeID " & _
                "           Where poSz.POItemDtlID = Dtl.pRowID And poSz.SetSizeID is null),'') As SizeDescr, " & _
                " ISNULL(DtlItm.SizeGroupID,'') As ItemSizeGroupID, " & _
                " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(DtlItm.ItemBriefDescr,'') As ItemBriefDescr " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemHdr QRItemHdr On QRItemHdr.pRowID = QRItem.QRPOItemHdrID  " & _
                " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemHdr.QRHdrID " & _
                " INNER JOIN POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID  " & _
                " INNER JOIN POHdr PO on PO.pRowID = Hdr.POID  " & _
                " LEFT JOIN vwMaterialMst QRItemMM On QRItemMM.pRowID = QRItemHdr.BaseMaterialID " & _
                " LEFT JOIN ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
                " LEFT JOIN POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
                "                               " & IIf(intInspectionMode > 3, "AND ISNULL(QRItemHdr.BaseMaterialID, '') = ISNULL(POTnA.MaterialID,'')", "") & "  " & _
                " LEFT JOIN vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                " WHERE QRItem.QRHdrID = '" & Trim(strpRowID) & "' " & _
                 " ORDER BY " & IIf(intInspectionMode > 3, " ISNULL(QRItemHdr.BaseMaterialID, ''), ", "") & " " & _
                "       QRItem.QRPOItemHdrID, QRItem.pRowID "
            ' -------------------------------------------------------------------

            ' -- Load Inspection Intimation Details -----------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " SELECT pRowID, ISNULL(ID,'') As ID, ISNULL(Name,'') AS Name, EmailID,  " & _
                " recType, IsLink, IsReport, IsHtmlLink, 1 As IsSelected, 0 As recDirty, IsRcvApplicable" & _
                " FROM QRPOIntimationDetails " & _
                " WHERE QRHdrID = '" & Trim(strpRowID) & "' "
            ' -------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 2 Then Return False
            dtItemHdr = DataSet.Tables(0)
            dtEmail = DataSet.Tables(1)

            '0~Not Required|2~Intimation Only|6~Vendor Acceptance Required
            intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, Trim(dtHdr.Rows(0).Item("ActivityID")))
            If blnHtmlLinkEnable Then blnHtmlLinkEnable = intVendorAcceptance > 5

            '0~Format1|1~Format2
            intInspectionPrintFormat = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionPrintFormat, Trim(dtHdr.Rows(0).Item("ActivityID")))
            ' ==============================================================================================
            Return True
        End Function
#End Region

#Region " Load Details "
        Private Function LoadDefaultEmails() As DataTable
            Dim sQry As String

            sQry = ""
            '' ---------- Build Base Query For Vendor Details ----------------------------------------------
            If Trim(dtHdr.Rows(0).Item("OthIntimationQRHdrID")) <> "" Then
                sQry &= " SELECT '' As pRowID, ISNULL(ID,'') As ID, ISNULL(Name,'') AS Name, EmailID, recType, IsLink, IsReport, IsHtmlLink, 1 As IsSelected, IsRcvApplicable " & _
                    " FROM QRPOIntimationDetails WHERE recType >= 100 AND QRHdrID = '" & Trim(dtHdr.Rows(0).Item("OthIntimationQRHdrID")) & "' "
            ElseIf Trim(dtHdr.Rows(0).Item("VendorID")) <> "" Then
                sQry &= LoadVendorDetails(Trim(dtHdr.Rows(0).Item("VendorID")), Trim(dtHdr.Rows(0).Item("VendorAddressID")))
                '' Build Base Query For Default Values
                sQry &= "      UNION       " & _
                    " SELECT '' As pRowID, ISNULL(ID,'') As ID, ISNULL(Name,'') AS Name, EmailID, recType, IsLink, IsReport, IsHtmlLink, 1 As IsSelected, IsRcvApplicable " & _
                    " FROM QRPOIntimationDetails" & _
                    " WHERE ISNULL(QRHdrID,'') = '' "
            End If
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Build Base Query For PO Details --------------------------------------------------
            If Trim(sQry) <> "" Then sQry &= "		UNION		 "
            sQry &= LoadPODetails(Trim(strpRowID))
            '' ---------------------------------------------------------------------------------------------
            DataSet = CommonFxn.GetData(sQry)
            If IsNothing(DataSet) Then Return Nothing

            Return DataSet.Tables(0)
        End Function
        Private Function LoadVendorDetails(ByVal strVendorID As String, ByVal strVendorAddress As String) As String
            If Trim(strVendorID) = "" Then Return ""
            Dim sQry, sValue As String
            sQry = " SELECT '' As pRowID, pRowID As ID, DisplayName As Name, Email As EmailID, " & _
                " 101 As recType, 1 As IsLink, 0 As IsReport, 1 As IsHtmlLink, 1 As IsSelected, " & _
                IIf(CommonFxn.GetValidationValue("26") = 1, "0", "1") & " As IsRcvApplicable" & _
                " FROM AssoHeader " & _
                " WHERE pRowID = '" & Trim(strVendorID) & "' And ISNULL(Email,'') <> '' "

            '' Vendor Address
            sValue = "AddrType = '01' "
            If Trim(strVendorAddress) <> "" Then sValue &= " OR pRowID = '" & Trim(strVendorAddress) & "'"

            sQry &= "       UNION      " & _
                " SELECT '' As pRowID, AssoID As ID, DisplayName As Name, Email As EmailID, " & _
                " 102 As recType, 1 As IsLink, 0 As IsReport, 1 As IsHtmlLink, (CASE WHEN (" & sValue & ") THEN 1 ELSE 0 END) As IsSelected, " & _
                IIf(CommonFxn.GetValidationValue("26") = 1, "0", "1") & " As IsRcvApplicable" & _
                " FROM AssoAddress " & _
                " WHERE AddrType < 30 And AssoID = '" & Trim(strVendorID) & "' AND ISNULL(Email,'') <> '' "

            '' Vendor Contact
            sQry &= "       UNION       " & _
                "SELECT '' As pRowID, AssoID As ID, DisplayName As Name, Email As EmailID," & _
                " 103 As recType, 1 As IsLink, 0 As IsReport, 1 As IsHtmlLink, 0 As IsSelected, " & _
                IIf(CommonFxn.GetValidationValue("26") = 1, "0", "1") & " As IsRcvApplicable" & _
                " FROM AssoContact " & _
                " WHERE AssoID = '" & Trim(strVendorID) & "' AND ISNULL(Email,'') <> '' "

            Return sQry
        End Function

        Private Function LoadPODetails(ByVal strQRHdrID As String) As String
            If Trim(strQRHdrID) = "" Then Return ""
            Dim sQry As String
            sQry = " SELECT DISTINCT '' As pRowID, POTeam.TeamID AS ID, sh.UserName As Name, ISNULL(sh.Email,'') As EmailID, " & _
                " CONVERT(INT,POTeam.TeamType) As recType, 0 As IsLink, 1 As IsReport, 1 As IsHtmlLink, 1 As IsSelected, " & _
                " Case CONVERT(INT,POTeam.TeamType) When 3 Then 1 Else " & IIf(CommonFxn.GetValidationValue("26") = 1, "0", "1") & " End As IsRcvApplicable " & _
                " FROM QRPOItemDtl " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " INNER JOIN POTeam on POTeam.POID = POItemHdr.POID " & _
                " INNER JOIN SubTeamHeader sh on sh.pRowID = POTeam.TeamID " & _
                " WHERE QRPOItemDtl.QRHdrID = '" & Trim(strQRHdrID) & "' " & _
                "		UNION		 " & _
                " SELECT DISTINCT '' As pRowID, POHdr.TeamID AS ID, um.UserName As Name, ISNULL(um.Email,'') As EmailID, " & _
                " 0 As recType, 0 As IsLink, 1 As IsReport,  1 As IsHtmlLink, 1 As IsSelected, " & _
                IIf(CommonFxn.GetValidationValue("26") = 1, "0", "1") & " As IsRcvApplicable" & _
                " FROM QRPOItemDtl " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " INNER JOIN TeamHdr th on th.pRowID = POHdr.TeamID " & _
                " INNER JOIN UserMaster um on um.pUserID = th.CoUserID " & _
                " WHERE QRPOItemDtl.QRHdrID = '" & Trim(strQRHdrID) & "' "

            Return sQry
        End Function
#End Region

#Region " Load Via Ajax "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function LoadDetailsViaAjax(ByVal sCallType As String, ByVal sQRHdrID As String, ByVal sVendorID As String, ByVal sVendorAddressID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            Dim strQry, strRtnVal As String
            Dim dtTemp As DataTable
            Dim intloop As Integer
            intloop = Val(sCallType)

            If intloop < 1 Then Return ""

            strQry = "" : strRtnVal = ""
            If intloop < 2 Then
                If Trim(sVendorID) = "" Then Return ""
                strQry = LoadVendorDetails(Trim(sVendorID), Trim(sVendorAddressID))
            Else
                If Trim(sQRHdrID) = "" Then Return ""
                strQry = LoadPODetails(Trim(sQRHdrID))
            End If

            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return ""

            dtTemp = DataSet.Tables(0)
            For intloop = 0 To dtTemp.Rows.Count - 1
                If Trim(dtTemp.Rows(intloop).Item("EmailID")) = "" Then Continue For
                strRtnVal &= IIf(Trim(strRtnVal) <> "", ")RW(", "")
                strRtnVal &= Trim(dtTemp.Rows(intloop).Item("pRowID")) & ")CW(" & Trim(dtTemp.Rows(intloop).Item("ID")) & ")CW(" & _
                    "" & Replace(Trim(dtTemp.Rows(intloop).Item("Name")), "'", "&#39;") & ")CW(" & _
                    "" & Replace(Trim(dtTemp.Rows(intloop).Item("EmailID")), "'", "&#39;") & ")CW(" & _
                    "" & Val(dtTemp.Rows(intloop).Item("recType")) & ")CW(" & Val(dtTemp.Rows(intloop).Item("IsLink")) & ")CW(" & _
                    "" & Val(dtTemp.Rows(intloop).Item("IsReport")) & ")CW(" & Val(dtTemp.Rows(intloop).Item("IsHtmlLink")) & ")CW(" & _
                    "" & Val(dtTemp.Rows(intloop).Item("IsSelected")) & ")CW(" & Val(dtTemp.Rows(intloop).Item("IsRcvApplicable"))
            Next
            Return strRtnVal
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayQRDetails()
            Dim strValue As String

            Response.Write(POFxn.DisplayQualityReportHeader(dtHdr.Rows(0), True, DictionaryCaption.LanguageType.BaseAndSecondLanguage))

            Response.Write("<table width='100%' cellspacing='0' cellpadding='0'border='0' borderColor='silver'>")
            ' ================= Email's =============================================================
            strValue = "img_Intimation_Email_AddHelpIcon)IMG(img_Intimation_Email_AddVendorHelpIcon)IMG(img_Intimation_Email_AddPOHelpIcon"
            strValue = "ShowMultipleHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", true, " _
                    & " " & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td colspan='6' class='silver'>")
            Response.Write("<table id='Intimation_Email_Table' name='Intimation_Email_Table' width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("<input type='hidden' id='hdIntimationEmailDtl_Save' name='hdIntimationEmailDtl_Save' value=''/>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '=========================================================================================

            ' ================= Print Format & Button ===============================================
            Response.Write("<tr height='24'>")
            Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~543") & "&nbsp;</td>") 'Printing Format
            Response.Write("<td nowrap width='68%' colspan='3' align='left' valign='middle' class='BorderRightSilver BorderTop questext2 Bold'>")
            strValue = FrontObject.RetrieveInfo("sysData22", "GenID  = '81' And MainID = '80' And SubID = '92'", "ISNULL(AddonInfo,'')")
            Response.Write(FrontObject.BuildHTMLCombo(strValue, "cboPrintFormat", IIf(Trim(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) = "", intInspectionPrintFormat, Trim(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate"))), "", 0, True, , , , 0))
            Response.Write("</td>")
            Response.Write("<td nowrap width='30%' colspan='2' rowspan='2' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>&nbsp;")
            Response.Write("<input type='button' name='btnSendIntimationNow' id='btnSendIntimationNow' value=' " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~45") & " '" _
                & " onclick = 'javascript:callSubmit();' class='InputButtonBorder XXSmall' style='width:100px; height: 24px; margin-left: 4px;' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Message ==============================================================
            Response.Write("<tr height='24'>")
            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & IIf(intVendorAcceptance > 5, "546", "545"))
            Response.Write("<td width='70%' colspan='4' align='left' valign='middle' class='BorderLeftSilver BorderRightSilver BorderTop questext2'>")
            Response.Write("" & strValue & "&nbsp;</td>")
            Response.Write("</tr>")
            ' ========================================================================================

            Response.Write("</table>")
        End Sub
#End Region

#Region " Save & Send Email "
        Private Sub btnSendIntimation_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSendIntimation.ServerClick
            Dim iReportFormat As Integer
            Dim strQry As String
            Dim blnSaveEmail As Boolean, blnSendEmailType As Boolean
            blnSaveEmail = GetIntimationDetails()

            ' -- Initialize Variables -------------------------------------------
            iReportFormat = Val(Request("cboPrintFormat"))
            blnSendEmailType = Val(Request("hdSendMailType"))

            ' -------------------------------------------------------------------

            ' -- Send Mail's ----------------------------------------------------
            strQry = POFxn.QualityReport_SendIntimationViaMail(dtHdr.Rows(0), dtItemHdr, dtEmail, intVendorAcceptance, iReportFormat, "", False, False, False, blnSendEmailType)
            If Trim(strQry) <> "" Then
                Dim str, str1 As String
                str = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~609") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, strQry))
                str1 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~609") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, strQry))
                ErrorCode2Msg(str & IIf(str <> str1, "<br/>" & str1, ""))
                Exit Sub
            End If
            ' -------------------------------------------------------------------

            ' -- Save Intimation Details ----------------------------------------
            If blnSaveEmail Then
                If Not SaveIntimationDetails() Then
                    ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~566")) '"Could not Save Email List!!"
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------

            ' -- Update Into QRFeedbackHdr Details ------------------------------
            strQry = "UPDATE QRFeedbackHdr SET " & _
                " VendorAcceptanceIntimation = getdate(), VendorAcceptancePrintFormate = '" & iReportFormat & "', " & _
                " VendorAcceptanceOn = NULL, VendorAcceptanceComment = NULL, " & _
                " VendorAcceptanceHostAddress = NULL, VendorAppectanceByEmail = NULL, " & _
                " VendorAppectanceByID = NULL, VendorAppectanceByName = NULL " & _
                " WHERE pRowID = '" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~565")) '"Could not Update Intimation details!!"
                Exit Sub
            End If
            ' -------------------------------------------------------------------

            ' -- Post Updation --------------------------------------------------
            btnRefresh = True
            ' -------------------------------------------------------------------
        End Sub

        Private Function SaveIntimationDetails() As Boolean
            Dim intLoop As Integer
            Dim strNewID, strQry As String

            ' ------- Save Email Details --------------------------------------
            For intLoop = 0 To dtEmail.Rows.Count - 1
                If Val(dtEmail.Rows(intLoop).Item("recDirty")) < 1 Then Continue For
                strNewID = Trim(dtEmail.Rows(intLoop).Item("pRowID"))
                If strNewID = "" Then
                    If Val(dtEmail.Rows(intLoop).Item("IsSelected")) > 0 Then       ' Insert
                        strNewID = CommonFxn.GenerateNewID("QRPOIntimationDetails")
                        strQry = "INSERT INTO QRPOIntimationDetails " & _
                            " (pRowID, LocID, QRHdrID, Name, EmailID, ID, IsLink, IsReport, IsHtmlLink, recType, " & _
                            " recAddDt, recDt, recEnable, recAddUser, recUser, IsRcvApplicable) " & _
                            " Values ('" & Trim(strNewID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & Trim(strpRowID) & "', " & _
                            " '" & Replace(Trim(dtEmail.Rows(intLoop).Item("Name")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtEmail.Rows(intLoop).Item("EmailID")), "'", "''") & "', " & _
                            " '" & Trim(dtEmail.Rows(intLoop).Item("ID")) & "', " & _
                            " " & Val(dtEmail.Rows(intLoop).Item("IsLink")) & ", " & _
                            " " & Val(dtEmail.Rows(intLoop).Item("IsReport")) & ", " & _
                            " " & Val(dtEmail.Rows(intLoop).Item("IsHtmlLink")) & ", " & _
                            " " & Val(dtEmail.Rows(intLoop).Item("recType")) & ", " & _
                            " getdate(), getDate(), 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                            " " & Val(dtEmail.Rows(intLoop).Item("IsRcvApplicable")) & _
                            " )"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If Val(dtEmail.Rows(intLoop).Item("IsSelected")) > 0 Then       ' Update
                        strQry = "UPDATE QRPOIntimationDetails SET " & _
                            " Name = '" & Replace(Trim(dtEmail.Rows(intLoop).Item("Name")), "'", "''") & "', " & _
                            " EmailID = '" & Replace(Trim(dtEmail.Rows(intLoop).Item("EmailID")), "'", "''") & "', " & _
                            " IsLink = " & Val(dtEmail.Rows(intLoop).Item("IsLink")) & ", " & _
                            " IsReport = " & Val(dtEmail.Rows(intLoop).Item("IsReport")) & ", " & _
                            " IsHtmlLink = " & Val(dtEmail.Rows(intLoop).Item("IsHtmlLink")) & ", " & _
                            " recType = " & Val(dtEmail.Rows(intLoop).Item("recType")) & ", " & _
                            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                            " IsRcvApplicable = " & Val(dtEmail.Rows(intLoop).Item("IsRcvApplicable")) & " " & _
                            " WHERE pRowID = '" & dtEmail.Rows(intLoop).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else                                                                ' Delete
                        strQry = " DELETE QRPOIntimationDetails Where pRowID = '" & dtEmail.Rows(intLoop).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function

        Private Function GetIntimationDetails() As Boolean
            Dim blnDirty As Boolean
            Dim ndrDetails, drDetails() As DataRow
            Dim arrRowDetail(), arrDetails() As String
            Dim intLoop As Integer
            blnDirty = False

            ' ------- GET Email Details ---------------------------------------
            If Trim(Request("hdIntimationEmailDtl_Save")) = "" Then Return False
            arrRowDetail = Split(Request("hdIntimationEmailDtl_Save"), "|~!")
            If IsNothing(arrRowDetail) Then Return False

            For intLoop = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intLoop), "!~|")
                If arrDetails.Length < 9 Then ReDim Preserve arrDetails(8)
                drDetails = dtEmail.Select("pRowID = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length < 1 Then
                    ndrDetails = dtEmail.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("ID") = Trim(arrDetails(1))
                    ndrDetails("recType") = Val(arrDetails(2))
                    ndrDetails("Name") = Trim(arrDetails(3))
                    ndrDetails("EmailID") = Trim(arrDetails(4))
                    ndrDetails("IsLink") = Val(arrDetails(5))
                    ndrDetails("IsReport") = Val(arrDetails(6))
                    ndrDetails("IsHtmlLink") = Val(arrDetails(7))
                    ndrDetails("IsSelected") = Val(arrDetails(8))
                    ndrDetails("IsRcvApplicable") = Val(arrDetails(9))
                    ndrDetails("recDirty") = 1
                    dtEmail.Rows.Add(ndrDetails)
                    blnDirty = True
                Else
                    If Trim(drDetails(0).Item("Name")) <> Trim(arrDetails(3)) _
                            OrElse Trim(drDetails(0).Item("EmailID")) <> Trim(arrDetails(4)) _
                            OrElse Val(drDetails(0).Item("IsLink")) <> Val(arrDetails(5)) _
                            OrElse Val(drDetails(0).Item("IsReport")) <> Val(arrDetails(6)) _
                            OrElse Val(drDetails(0).Item("IsHtmlLink")) <> Val(arrDetails(7)) _
                            OrElse Val(drDetails(0).Item("IsSelected")) <> Val(arrDetails(8)) _
                            OrElse Val(drDetails(0).Item("IsRcvApplicable")) <> Val(arrDetails(9)) Then
                        drDetails(0)("Name") = Trim(arrDetails(3))
                        drDetails(0)("EmailID") = Trim(arrDetails(4))
                        drDetails(0)("IsLink") = Val(arrDetails(5))
                        drDetails(0)("IsReport") = Val(arrDetails(6))
                        drDetails(0)("IsHtmlLink") = Val(arrDetails(7))
                        drDetails(0)("IsSelected") = Val(arrDetails(8))
                        drDetails(0)("IsRcvApplicable") = Val(arrDetails(9))
                        drDetails(0)("recDirty") = 1
                    End If
                    blnDirty = True
                End If
            Next
            Return blnDirty
            ' -----------------------------------------------------------------
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            '' lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Build Client Side Script "
        Private Function BuildClientSideScript_LoadEmails() As String
            Dim iLoop As Integer
            Dim strSomeScript As String
            strSomeScript = ""

            '' ---------- Initialize Grid ------------------------------------------------------------------
            strSomeScript &= "Intimation_Email_setVars('" & Trim(strpRowID) & "', " & CommonFxn.User.ScreenType & ", " & intVendorAcceptance & ", " & _
                " " & IIf(blnHtmlLinkEnable, 1, 0) & ", '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "', '" & Trim(dtHdr.Rows(0).Item("VendorAddressID")) & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Email IDs --------------------------------------------------------------------
            If IsNothing(dtEmail) OrElse dtEmail.Rows.Count < 1 Then dtEmail = LoadDefaultEmails()
            If Not IsNothing(dtEmail) AndAlso dtEmail.Rows.Count > 0 Then
                For iLoop = 0 To dtEmail.Rows.Count - 1
                    If Trim(dtEmail.Rows(iLoop).Item("EmailID")) = "" Then Continue For
                    strSomeScript &= "Intimation_Email_addItem('" & Trim(dtEmail.Rows(iLoop).Item("pRowID")) & "', " & _
                        " '" & Trim(dtEmail.Rows(iLoop).Item("ID")) & "', " & _
                        " '" & Replace(Trim(dtEmail.Rows(iLoop).Item("Name")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dtEmail.Rows(iLoop).Item("EmailID")), "'", "&#39;") & "', " & _
                        " " & Val(dtEmail.Rows(iLoop).Item("recType")) & ", " & _
                        " " & Val(dtEmail.Rows(iLoop).Item("IsLink")) & ", " & _
                        " " & Val(dtEmail.Rows(iLoop).Item("IsReport")) & ", " & _
                        " " & Val(dtEmail.Rows(iLoop).Item("IsHtmlLink")) & ", " & _
                        " " & Val(dtEmail.Rows(iLoop).Item("IsSelected")) & ", " & _
                    " " & Val(dtEmail.Rows(iLoop).Item("IsRcvApplicable")) & ");" & vbNewLine
                Next
            Else
                strSomeScript &= "Intimation_Email_AddNewRow(0);" & vbNewLine
            End If
            strSomeScript &= "Intimation_Email_SetIndex(Intimation_Email_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register for AJAX v1 --------------------------------------
            sbScript.Append("<script type='text/jscript' language='javascript' src='../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/jscript' language='javascript' src='../../ajax/BuyerEaseBH.QRInspectionIntimation,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ---- Include Script Files ---------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BOXOVER", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' -----------------------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('QRINSPECTIONINTIMATION', QRInspectionIntimation, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~78") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~82") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~83") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~79") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~80") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~599") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~35") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~636") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~635") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~637") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~638") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~639") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~281") & vbNewLine)
            sbScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~643") & vbNewLine)

            ' ---- QR Email List ---------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("QRInspection_Intimation_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/QR/Scripts/QRInspectionIntimation.js")
            sbScript.Append(BuildClientSideScript_LoadEmails())
            ' ----------------------------------------------------------------------

            ' ---- Error Message ---------------------------------------------------
            sbScript.Append("function jsErrorCode2Msg(sMsg) {" & vbNewLine)
            sbScript.Append("   SetValueByID('" & lblErrorMsg.ClientID & "', 'html', sMsg);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & trErrorMsg.ClientID & "', 'html', 'display', (IsBlank(sMsg) ? 'none' : ''));" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            ' ---- SetSendMailType ---------------------------------------------------
            sbScript.Append("function SetSendMailType() {" & vbNewLine)
            sbScript.Append("   SetValueByID('hdSendMailType', '', (chkSendMailType.checked ? 1 : 0));" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ------------------- Send Button Click ----------------------------
            sbScript.Append(" function callSubmit(){ " & vbNewLine)
            sbScript.Append("   if(!jsIntimation_Email_Save()) return false;" & vbNewLine)
            ' sbScript.Append("   if(!confirm('Do you want to send Inspection Intimation?')) return false;" & vbNewLine)
            sbScript.Append("   SetAttributeByID('btnSendIntimationNow', '', 'disabled', true);" & vbNewLine)
            sbScript.Append("   jsErrorCode2Msg('" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~644") & "...');" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnSendIntimation.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            ' ------- Refresh Parent -------------------------------------------
            If btnRefresh Then
                If sPostActionButton <> "" Then
                    If Trim(sC1Win) <> "" Then
                        sbScript.Append("   SetParentWindowAttributeByID('" & sPostActionButton & "', '', 'click', '');" & vbNewLine)
                    Else : sbScript.Append("   SetParentAttributeByID('" & sPostActionButton & "','','click','');" & vbNewLine)
                    End If
                End If
                sbScript.Append("   jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            End If
            '------------------------------------------------------------------

            '-------------------- Load Event ----------------------------------
            sbScript.Append("function pLoad(){ " & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '800~440'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~23") & "'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(800, 440, true); " & vbNewLine)
                End If
                sbScript.Append("jsErrorCode2Msg('');" & vbNewLine)
            End If
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
            If (Not String.IsNullOrEmpty(sbAddScript)) Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSAddScript" & Convert.ToString(Me.ClientID), "<script type='text/javascript' language='javascript'>" & sbAddScript & "</script>", False)
            End If
        End Sub
#End Region
    End Class
End Namespace