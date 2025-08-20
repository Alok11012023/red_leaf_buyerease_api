Namespace BuyerEaseBH

    Partial Class QRInspectionReview
        Inherits System.Web.UI.Page
        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DicCapFxn As DictionaryCaption

        Public dtHdr, dtItemHdr As DataTable
        Public sVal, strOptionID, strQRHdrID, strVendorEmailID, sPostActionButton As String
        Public blnRefresh, blnCanAccept As Boolean
        Public intInspectionMode, iIntimationExpireDuration, intVendorAcceptance As Integer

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
        Private Sub FetchParam()
            Dim aVal() As String
            sVal = ""
            aVal = Split(Request.RawUrl, "Session=")
            If aVal.Length > 1 Then sVal = aVal(1)

            sVal = CommonFxn.DecrypStr(sVal)
            aVal = Split(sVal, "|")
            strQRHdrID = Trim(aVal(0))
            If aVal.Length > 1 Then strVendorEmailID = aVal(1)
        End Sub

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(QRInspectionReview))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn, DicCapFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            If CommonFxn.User.LoggedIn AndAlso Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If CommonFxn.User.LoggedIn Then
                strQRHdrID = Trim(Request("QRHdrID"))
                blnCanAccept = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
            Else
                strQRHdrID = Trim(Request("hdQRHdrID"))
                strVendorEmailID = Trim(Request("hdVendorEmailID"))
                If strQRHdrID = "" Then FetchParam()
                blnCanAccept = True
            End If

            iIntimationExpireDuration = Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration"))
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            DicCapFxn.LoadDictionaryCaption("51")
            Me.Title = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~642") & " (" & FrontObject.removeZeros(strQRHdrID, 3) & ")" 'Record Acceptance - Inspection No.
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            If Trim(strQRHdrID) = "" Then Return False

            ' -- Load QR Feedback Hdr Details -----------------------------------
            strQry = " SELECT QRHdr.pRowID, QRHdr.POType, QRHdr.InspectionDt, ISNULL(sysStatus.MainDescr,'') As StatusDescr, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gdAct.MainDescr,'') As Activity, " & _
                " ActivityAbbrv = (CASE WHEN ISNULL(gdAct.Abbrv,'') <> '' Then ISNULL(gdAct.Abbrv,'') ELSE ISNULL(gdAct.MainDescr,'') END), " & _
                " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " CustomerAbbrv = (CASE WHEN ISNULL(Cust.Abbrv,'') <> '' Then ISNULL(Cust.Abbrv,'') ELSE ISNULL(Cust.DisplayName,'') END), " & _
                " ISNULL(QRHdr.CompanyID,'') as CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " VendorAbbrv = (CASE WHEN ISNULL(Ven.Abbrv,'') <> '' Then ISNULL(Ven.Abbrv,'') ELSE ISNULL(Ven.DisplayName,'') END), " & _
                " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(VenAdd.DisplayName, '') as VendorAddress, QRHdr.VendorContact," & _
                " ISNULL(shQR.UserName,'') As QR, ISNULL(shQR.Email,'') As QREmail, " & _
                " ISNULL(sdQR.UserName,'') as Inspector, ISNULL(sdQR.Email,'') As InspectorEmail, " & _
                " " & _
                " QRHdr.VendorAcceptanceIntimation, ISNULL(QRHdr.VendorAcceptancePrintFormate,'') As VendorAcceptancePrintFormate, " & _
                " VendorAcceptanceIntimationHours = ISNULL(DATEDIFF(hh,QRHdr.VendorAcceptanceIntimation, (CASE WHEN QRHdr.VendorAcceptanceOn is null THEN getdate() ELSE QRHdr.VendorAcceptanceOn END)),0), " & _
                " QRHdr.VendorAcceptanceOn, ISNULL(QRHdr.VendorAcceptanceComment,'') As VendorAcceptanceComment, " & _
                " ISNULL(QRHdr.VendorAcceptanceHostAddress,'') As VendorAcceptanceHostAddress, " & _
                " ISNULL(VAum.UserName,'') As VendorAppectanceByUser, ISNULL(VendorAppectanceByName,'') As VendorAppectanceByName, " & _
                " ISNULL(VendorAppectanceByEmail,'') as VendorAppectanceByEmail, " & _
                " " & _
                " ISNULL(QRHdr.InvoiceNo,'') As InvoiceNo, ISNULL(QRHdr.NextActivityID,'') As NextActivityID, QRHdr.NextActivityPlanDate, " & _
                " ISNULL(QRHdr.InspectionMode,0) As InspectionMode, QRHdr.Status, QRHdr.recDt" & _
                " FROM QRFeedbackHdr QRHdr " & _
                " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " LEFT JOIN AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " LEFT JOIN AssoHeader Co On CO.pRowID = QRHdr.CompanyID " & _
                " LEFT JOIN AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " LEFT JOIN AssoAddress VenAdd On VenAdd.pRowID = QRHdr.VendorAddress And VenAdd.AssoMainID = '02' " & _
                " LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " LEFT JOIN GenMst gdAct On gdAct.pGenRowID = QRHdr.ActivityId  " & _
                " LEFT JOIN UserMaster VAum On VAum.pUserID = QRHdr.VendorAppectanceByID " & _
                " WHERE QRHdr.pRowID = '" & Trim(strQRHdrID) & "'"
            ' -------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If DataSet Is Nothing OrElse DataSet.Tables.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            intInspectionMode = Val(dtHdr.Rows(0).Item("InspectionMode"))
            ' 0~Not Required|2~Intimation Only|6~Acceptance Required, Intimate with link only|7~Acceptance Required, Intimate with report only|9~Acceptance Required, Intimate with link and report
            intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, Trim(dtHdr.Rows(0).Item("ActivityID")))

            ' -- Load Inspection Report PO Item Details -------------------------
            strQry = " SELECT QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrID, QRItem.QRPOItemHdrID, " & _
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
                " " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemHdr QRItemHdr On QRItemHdr.pRowID = QRItem.QRPOItemHdrID  " & _
                " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemHdr.QRHdrID " & _
                " INNER JOIN POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr Hdr on Hdr.pRowID = Dtl.POItemHdrID  " & _
                " INNER JOIN POHdr PO on PO.pRowID = Hdr.POID  " & _
                " LEFT JOIN vwMaterialMst QRItemMM On QRItemMM.pRowID = QRItemHdr.BaseMaterialID " & _
                " LEFT JOIN ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
                " LEFT JOIN POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
                "                               " & IIf(intInspectionMode > 3, "AND ISNULL(QRItemHdr.BaseMaterialID, '') = ISNULL(POTnA.MaterialID,'')", "") & "  " & _
                " LEFT JOIN vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                " WHERE QRItem.QRHdrID = '" & Trim(strQRHdrID) & "' " & _
                " ORDER BY " & IIf(intInspectionMode > 3, " ISNULL(QRItemHdr.BaseMaterialID, ''), ", "") & " " & _
                "       QRItem.QRPOItemHdrID, QRItem.pRowID "
            ' -------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            If DataSet Is Nothing OrElse DataSet.Tables.Count < 1 Then Return False
            dtItemHdr = DataSet.Tables(0)
            Return True
        End Function
#End Region

#Region " Display "
        Public Sub DisplayQRDetails()
            Dim sValue, strAnchor As String
            Dim bAcceptance As Boolean
            Response.Write(POFxn.DisplayQualityReportHeader(dtHdr.Rows(0), True, DictionaryCaption.LanguageType.BaseAndSecondLanguage))

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' -- Heading -------------------------------------------------------
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap align='left' colspan='5' class='BorderLeftSilver BorderTopSilver'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~13") & "&nbsp;</td>") 'Vendor's Acceptance
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Acceptance ----------------------------------------------------
            bAcceptance = Not IsDBNull(dtHdr.Rows(0).Item("VendorAcceptanceOn"))
            If bAcceptance Then
                sValue = "<span class='questext2 Bold'>" & Format(dtHdr.Rows(0).Item("VendorAcceptanceOn"), "dd-MMM-yyyy h:mm tt") & "</span>"
            ElseIf iIntimationExpireDuration > 0 AndAlso Val(dtHdr.Rows(0).Item("VendorAcceptanceIntimationHours")) > iIntimationExpireDuration Then
                sValue = "<span class='ErrorMessage Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~25") & " " & Format(Val(dtHdr.Rows(0).Item("VendorAcceptanceIntimationHours")) - iIntimationExpireDuration, "##0") & " (hrs.)</span>" 'Overdue by --- hrs.
            Else : sValue = "<span class='questext2'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~22") & "</span>" 'Pending
            End If

            Response.Write("<tr height='24px'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~26") & "&nbsp;</td>") 'Acceptance
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2'>&nbsp;&nbsp;&nbsp;&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~27") & "&nbsp;</td>") 'Accepted On
            Response.Write("<td nowrap width='28%' align='left' valign='middle' class='BorderRight BorderTopSilver'>")
            Response.Write("" & sValue & "&nbsp;</td>")

            Response.Write("<td nowrap colspan='2' width='69%' align='center' valign='middle' class='BorderTopSilver questext2'>&nbsp;")
            If bAcceptance AndAlso Trim(dtHdr.Rows(0).Item("VendorAcceptanceHostAddress")) <> "" Then Response.Write("at&nbsp;" & Trim(dtHdr.Rows(0).Item("VendorAcceptanceHostAddress")) & "")
            Response.Write("&nbsp;</td>")

            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
            If Not bAcceptance And blnCanAccept Then
                Response.Write("<input type='button' name='btnVendorAcceptanceOn' id='btnVendorAcceptanceOn' " _
                    & " value='  " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~28") & " ' onclick='javascript:callSubmit()' " _
                    & " class='InputButtonBorder XXSmall' style='width: 160px; height: 20px; margin: 2px;' />")
            End If
            Response.Write("&nbsp;&nbsp;&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Accepted By ---------------------------------------------------
            If bAcceptance Then
                sValue = Trim(dtHdr.Rows(0).Item("VendorAppectanceByUser"))
                If Trim(sValue) <> "" Then
                    sValue = "<span class='ErrorMessage Bold'>" & sValue & "</span>"
                Else
                    sValue = Trim(dtHdr.Rows(0).Item("VendorAppectanceByName"))
                    If Trim(sValue) = "" Then sValue = Trim(dtHdr.Rows(0).Item("VendorAppectanceByEmail"))
                    sValue = "<span class=' questext2 Bold'>" & sValue & "</span>"
                End If

                Dim str1 As String
                str1 = sValue
                sValue &= "<span class='questext2'> " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~568") & " <b>" & Format(Val(dtHdr.Rows(0).Item("VendorAcceptanceIntimationHours")), "##0") & " (hrs.)</b> " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~569") & ".</span>"
                str1 &= "<span class='questext2'> " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~568") & " <b>" & Format(Val(dtHdr.Rows(0).Item("VendorAcceptanceIntimationHours")), "##0") & " (hrs.)</b> " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~569") & ".</span>"
                sValue &= IIf(Trim(sValue) <> Trim(str1), " " & str1, "")

                Response.Write("<tr height='24px'>")
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~30") & "&nbsp;</td>") 'Accepted By
                Response.Write("<td width='98%' colspan='4' align='left' valign='middle' class='BorderTopSilver'>&nbsp;&nbsp;&nbsp;&nbsp;" & sValue & "&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' ------------------------------------------------------------------

            ' -- Acceptance Comments -------------------------------------------
            sValue = Trim(dtHdr.Rows(0).Item("VendorAcceptanceComment"))

            strAnchor = ""
            If Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) < 3 Then
                strAnchor = "INSP_REP_ENTRY_" & (Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) + 1)
                strAnchor = "javascript:jsOpenCrystalReport(" & Chr(34) & strAnchor & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ", 0, " & Chr(34) & Trim(strQRHdrID) & Chr(34) & ", " & Chr(34) & "INSP_REP_ENTRY" & Chr(34) & ")"

            ElseIf Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) = 8 Then
                strAnchor = "INSP_REP_ENTRY_" & (Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")))
                strAnchor = "javascript:jsOpenCrystalReport(" & Chr(34) & strAnchor & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ", 0, " & Chr(34) & Trim(strQRHdrID) & Chr(34) & ", " & Chr(34) & "INSP_REP_ENTRY" & Chr(34) & ")"
            End If
            If Trim(sValue) <> "" OrElse (Not bAcceptance And blnCanAccept) Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderTop questext2 Bold'>&nbsp;")
                If Trim(strAnchor) <> "" Then
                    Response.Write("<img style='cursor: pointer' alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~81") & "' onclick='" & strAnchor & "' " & _
                        " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/PDF.gif'/>")
                    Response.Write("<a href = '" & strAnchor & "' class = 'ErrorMessage'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~640") & "&nbsp;</a>") 'Download PDF
                End If
                Response.Write("</td>")
                Response.Write("<td nowrap colspan='5' width='98%' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2'>")
                'Response.Write("<textarea id='txtVendorAcceptanceComment' name='txtVendorAcceptanceComment' rows='4' cols='50' class='InputNoBorder questext2' " _
                '    & " style='width:96%' " & IIf(Not bAcceptance And blnCanAccept, "", "readOnly") & ">" & Trim(sValue) & "</textarea>")
                If Not bAcceptance And blnCanAccept Then
                    Response.Write("<textarea id='txtVendorAcceptanceComment' name='txtVendorAcceptanceComment' rows='4' cols='50' class='InputNoBorder questext2' " _
                        & " style='width:96%' >" & Trim(sValue) & "</textarea>")
                Else : Response.Write("<span class=' questext2 Bold'>" & sValue & "</span>")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' ------------------------------------------------------------------

            ' -- Bottom Gap ----------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='6' valign='top' class='BorderTopSilver FourPX'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
#End Region

#Region " Save "
        Private Sub btnSaveVendorAcceptance_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSaveVendorAcceptance.ServerClick
            Dim MailObj As New SendingMails(CommonFxn)

            Dim strQry, strVal, strVendorComments, sVendorHostAddress As String
            If Trim(strQRHdrID) = "" Then Exit Sub
            strVendorComments = Trim(Request("txtVendorAcceptanceComment"))
            sVendorHostAddress = Request.UserHostAddress
            strVal = ""

            ' -- Build User Details ---------------------------------------------
            If CommonFxn.User.LoggedIn Then
                If CommonFxn.User.ContactType < 1 Then
                    strVal &= " VendorAppectanceByID = '" & CommonFxn.User.ID & "', VendorAppectanceByName = NULL, VendorAppectanceByEmail = NULL, "
                Else  'If CommonFxn.User.ContactType = 2 Then
                    strVal &= " VendorAppectanceByID = NULL, VendorAppectanceByName = '" & Replace(Trim(CommonFxn.User.Name), "'", "''") & "', VendorAppectanceByEmail = NULL, "
                End If
            ElseIf Trim(strVendorEmailID) <> "" Then
                strVal &= " VendorAppectanceByID = NULL, VendorAppectanceByName = NULL, VendorAppectanceByEmail = '" & Replace(Trim(strVendorEmailID), "'", "''") & "', "
            End If
            ' -------------------------------------------------------------------

            ' -- Update Acceptance ----------------------------------------------
            strQry = " UPDATE QRFeedbackHdr SET " & _
                " VendorAcceptanceOn = getdate(), " & strVal & " " & _
                " VendorAcceptanceHostAddress = " & IIf(Trim(sVendorHostAddress) = "", "NULL", "'" & Replace(Trim(sVendorHostAddress), "'", "''") & "'") & ", " & _
                " VendorAcceptanceComment = " & IIf(Trim(strVendorComments) = "", "NULL", "'" & Replace(Trim(strVendorComments), "'", "''") & "'") & " " & _
                " From QRFeedbackhdr QRHdr " & _
                " Where QRHdr.pRowID = '" & Trim(strQRHdrID) & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~600")) '"Could not Update Vendor Acceptance Information !!"
                Exit Sub
            End If
            LoadDataTables()
            ' -------------------------------------------------------------------

            ' -- Send Mail To Inspector -----------------------------------------
            strQry = POFxn.QualityReport_SendIntimationViaMail(dtHdr.Rows(0), dtItemHdr, Nothing, intVendorAcceptance, _
                            Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")), Trim(dtHdr.Rows(0).Item("VendorAcceptanceComment")), True, True)
            If Trim(strQry) <> "" Then
                Dim str1, str2 As String
                str1 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~609") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, strQry))
                str2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~609") & " " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, strQry))
                ErrorCode2Msg(str1 & IIf(str1 <> str2, "<br/>" & str2, ""))
                Exit Sub
            End If
            ' -------------------------------------------------------------------

            ' -- Post Updation --------------------------------------------------
            'If Not CommonFxn.User.LoggedIn Then
            '    Session.Abandon()
            '    Response.Redirect("http://www.BuyerEase.com/")
            '    Exit Sub
            'End If
            ' -------------------------------------------------------------------

            ' -- Post Updation --------------------------------------------------
            'LoadDataTables()
            ErrorCode2Msg("")
            blnRefresh = True
            ' -------------------------------------------------------------------
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Build Client Side Script "
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            Dim strValue As String

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.QRInspectionReview,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('QRINSPECTIONREVIEW', QRInspectionReview, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            ' ------------------- Click Accept Button -------------------------
            sbScript.Append(" function callSubmit(){ " & vbNewLine)
            sbScript.Append("  if(IsBlank(GetValueByID('txtVendorAcceptanceComment'))) { " & vbNewLine)
            sbScript.Append("       alert('" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~598") & "'); " & vbNewLine) 'Comment can not be blank
            sbScript.Append("       return false; " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnSaveVendorAcceptance.ClientID & "', '', 'click', ''); " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            ' ------------------- Load Event -----------------------------------
            sbScript.Append(" function pLoad() { " & vbNewLine)

            If blnRefresh AndAlso Trim(sPostActionButton) <> "" Then sbScript.Append(" SetParentAttributeByID('" & sPostActionButton & "','','click','');" & vbNewLine)

            ' Set ifram
            If Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) < 3 Then
                strValue = "INSP_REP_ENTRY_" & (Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) + 1)
                strValue = "jRootPath + '/Reports/ReportViewer.aspx?rptType=" & strValue & "&OptionID=" & strOptionID & "&ParamInfo=" & Trim(strQRHdrID) & "&&OpenMode=0&CommunityID='"
                sbScript.Append(" SetAttributeByID('IFR_Attachment', '', 'src' , " & strValue & "); " & vbNewLine)
            ElseIf Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) = 8 Then
                strValue = "INSP_REP_ENTRY_" & (Val(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")))
                strValue = "jRootPath + '/Reports/ReportViewer.aspx?rptType=" & strValue & "&OptionID=" & strOptionID & "&ParamInfo=" & Trim(strQRHdrID) & "&&OpenMode=0&CommunityID='"
                sbScript.Append(" SetAttributeByID('IFR_Attachment', '', 'src' , " & strValue & "); " & vbNewLine)
            End If
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace