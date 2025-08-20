Namespace BuyerEaseBH

    Partial Class QRPOItemListHelp
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet
        Public dtQRHdr, dtPODtl As DataTable
        Public POFxn As POClass
        Public DicCapFxn As DictionaryCaption

        Public strOptionID, strQRHdrID, strQRPOItemHdrID, strQRPOItemDtlID, strNewInspectionID, strActivityID, strMaterialID, strItemTypeID, strPOTypeID, strCaptionConfigPrefix, _
                    strPOItemDtlRowID, arrParamString(), strParamString, strParamText, strAddQRPOString, sValue As String
        Public intInspectionVersion, intInspectionMode, intDtFormat, intLoop, intProductPicture As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnRefresh, IsPOApprovalEnabled, blnCurrentDt As Boolean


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
            Ajax.Utility.RegisterTypeForAjax(GetType(QRPOItemListHelp))

            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn, DicCapFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strQRHdrID = Trim(Request("QRHdrID"))
            strQRPOItemHdrID = Trim(Request("QRPOItemHdrID"))
            strQRPOItemDtlID = Trim(Request("QRDtlID"))
            strParamString = Trim(Request("ParamInfo"))
            strAddQRPOString = Trim(Request("AddQRPOString"))
            strPOItemDtlRowID = Trim(Request("POItemDtlRowID"))
            strActivityID = Trim(Request("ActivityID"))
            strMaterialID = Trim(Request("MaterialID"))
            strItemTypeID = Trim(Request("ItemTypeID"))
            strCaptionConfigPrefix = "76~21~"

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.GLogin)
            End If
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            intInspectionVersion = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionVersion, IIf(Trim(strActivityID) <> "", Trim(strActivityID), FrontCommon.InspectionActivityGroup.Final))
            intInspectionMode = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionMode, IIf(Trim(strActivityID) <> "", Trim(strActivityID), FrontCommon.InspectionActivityGroup.Final))
            intProductPicture = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.ProductPicture, IIf(Trim(strActivityID) <> "", Trim(strActivityID), FrontCommon.InspectionActivityGroup.Final))
            blnCurrentDt = CommonFxn.GetValidationValue(98) = 1      ' =========Added by vinay Rai for for Current Date in insepection---------------
            If Trim(strAddQRPOString) <> "" Then
                AddQualityReport(strAddQRPOString)
                Exit Sub
            End If

            If Trim(strQRHdrID) <> "" Then
                If Not LoadQRHeader() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            End If

            ' -- Advance Search String -----------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSELECTedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------
            If Trim(strQRHdrID) <> "" Then btnSaveData.Attributes.Add("onclick", "return SaveCheckBoxValue()")
            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtPODtl = FillDetail()
            DicCapFxn.LoadDictionaryCaption("51")
            Me.Title = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~541") ' PO Item Details
            btnSearchGo.Value = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~42") ' Go
            btnSaveData.Value = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~33") ' Select

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

#Region " Load QR Header "
        Private Function LoadQRHeader() As Boolean
            Dim strQry As String
            Dim ds As DataSet
            ' -------- Load Header ---------------------------------------------
            strQry = " SELECT QRHdr.pRowID, QRHdr.InspectionDt, QRHdr.POType, " & _
                " ISNULL(QRHdr.InspectionVersion,0) As InspectionVersion, ISNULL(QRHdr.InspectionMode,0) As InspectionMode," & _
                " ISNULL(QRHdr.Status, '') as StatusID, ISNULL(sysStatus.MainDescr,'') As StatusDescr, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, " & _
                " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(VenAddr.Address,'') As VendorAddressDescr, " & _
                " ISNULL(QRHdr.CompanyID, '') as CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(QRHdr.QRID,'') as QRID, ISNULL(shQR.UserName,'') As QR, " & _
                " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector, " & _
                " " & _
                " CONVERT(VARCHAR(10),'') As POID, CONVERT(int,0) As POStatus, " & _
                " CONVERT(VARCHAR(100),'') As PONo, CONVERT(DateTime, NULL) As PODt, " & _
                " CONVERT(VARCHAR(MAX),'') As BuyerPONo, CONVERT(DateTime, NULL) As BuyerPODt, " & _
                " CONVERT(VARCHAR(10),'') As POItemHdrID, CONVERT(int,0) As POItemStatus, " & _
                " CONVERT(VARCHAR(10),'') As ItemID, CONVERT(VARCHAR(100),'') As ItemNo, " & _
                " CONVERT(VARCHAR(10),'') As MaterialID, CONVERT(VARCHAR(100),'') As MaterialDescr, " & _
                " CONVERT(VARCHAR(10),'') As ColorID, CONVERT(VARCHAR(100),'') As ColorDescr, " & _
                " CONVERT(VARCHAR(100),'') As CustomerItemRef, CONVERT(VARCHAR(100),'') As VendorItemRef, " & _
                " CONVERT(DateTime, NULL) As LatestDeliveryDate, " & _
                " " & _
                " ISNULL((SELECT Count(*) From UserTeams " & _
                "           WHERE (UserTeams.UserType = '05' Or UserTeams.SubTeamID = QRHdr.QRID) " & _
                "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),0) As TeamMode " & _
                " From QRFeedbackhdr QRHdr " & _
                " LEFT JOIN AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " LEFT JOIN AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " LEFT JOIN AssoHeader Co On Co.pRowID = QRHdr.CompanyID " & _
                " LEFT JOIN AssoAddress VenAddr On VenAddr.prowId = QRHdr.VendorAddress and AssoMainID='02'" & _
                " LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " LEFT JOIN sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " LEFT JOIN GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId  " & _
                " WHERE QRHdr.pRowID = '" & Trim(strQRHdrID) & "' "

            ds = CommonFxn.GetData(strQry)
            dtQRHdr = ds.Tables(0)
            If dtQRHdr.Rows.Count < 1 Then Return False
            If dtQRHdr.Rows(0).Item("TeamMode") < 1 Then Return False
            '------------------------------------------------------------------

            '----- Initilize Variables ----------------------------------------
            strPOTypeID = dtQRHdr.Rows(0).Item("POType")
            intInspectionVersion = Val(dtQRHdr.Rows(0).Item("InspectionVersion"))
            intInspectionMode = Val(dtQRHdr.Rows(0).Item("InspectionMode"))
            intProductPicture = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.ProductPicture, Trim(dtQRHdr.Rows(0).Item("ActivityID")))
            strActivityID = Trim(dtQRHdr.Rows(0).Item("ActivityID"))
            '------------------------------------------------------------------

            '----- Load Additional Information --------------------------------
            If intInspectionMode > 0 Then
                strQry = " SELECT TOP 1 POHdr.pRowID As POID, POHdr.Status As POStatus, " & _
                    " ISNULL(POHdr.IIPONo,'') As PONo, ISNULL(POHdr.ReciptDate, POHdr.recAddDt) As PODt, " & _
                    " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo,  " & _
                    " POHdr.BuyerPODt, POItemHdr.pRowID As POItemHdrID, POItemHdr.Status As POItemStatus, " & _
                    " POItemDtl.ItemID, ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(DtlItm.ItemBriefDescr,'') As ItemBriefDescr, " & _
                    " ISNULL(POItemDtl.ColorID,'') As ColorID, ISNULL(genClr.MainDescr,'') As ColorDescr, " & _
                    " ISNULL(QRPOItemHdr.BaseMaterialID,'') as MaterialID, ISNULL(mm.ItemDescr,'') as MaterialDescr," & _
                    " ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef, " & _
                    " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) as LatestDeliveryDate " & _
                    " FROM QRPOItemDtl " & _
                    " INNER JOIN QRPOItemHdr ON QRPOItemHdr.pRowID = QRPOItemDtl.QRPOItemHdrID  " & _
                    " INNER JOIN POItemDtl ON POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID  " & _
                    " INNER JOIN POItemHdr ON POItemHdr.pRowID = POItemDtl.POItemHdrID   " & _
                    " INNER JOIN POHDR ON POHdr.pRowID = POItemHdr.POID   " & _
                    " INNER JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID  " & _
                    " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                    " LEFT JOIN vwMaterialMst mm on mm.pRowID = QRPOItemHdr.BaseMaterialID " & _
                    " WHERE QRPOItemDtl.QRHdrID = '" & Trim(strQRHdrID) & "' " & _
                    "       " & IIf(Trim(strQRPOItemHdrID) <> "", "AND QRPOItemDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "'", "") & " " & _
                    "       " & IIf(Trim(strQRPOItemDtlID) <> "", "AND QRPOItemDtl.pRowID = '" & Trim(strQRPOItemDtlID) & "'", "") & " " & _
                    " ORDER BY QRPOItemDtl.pRowID "
                ds = CommonFxn.GetData(strQry)

                If dtQRHdr.Rows.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    dtQRHdr.Rows(0).Item("POID") = Trim(ds.Tables(0).Rows(0).Item("POID"))
                    dtQRHdr.Rows(0).Item("POStatus") = Val(ds.Tables(0).Rows(0).Item("POStatus"))
                    dtQRHdr.Rows(0).Item("PONo") = Trim(ds.Tables(0).Rows(0).Item("PONo"))
                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("PODt")) Then
                        dtQRHdr.Rows(0).Item("PODt") = ds.Tables(0).Rows(0).Item("PODt")
                    End If
                    dtQRHdr.Rows(0).Item("BuyerPONo") = Trim(ds.Tables(0).Rows(0).Item("BuyerPONo"))
                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("BuyerPODt")) Then
                        dtQRHdr.Rows(0).Item("BuyerPODt") = ds.Tables(0).Rows(0).Item("BuyerPODt")
                    End If

                    dtQRHdr.Rows(0).Item("POItemHdrID") = Trim(ds.Tables(0).Rows(0).Item("POItemHdrID"))
                    dtQRHdr.Rows(0).Item("POItemStatus") = Val(ds.Tables(0).Rows(0).Item("POItemStatus"))
                    dtQRHdr.Rows(0).Item("ItemID") = Trim(ds.Tables(0).Rows(0).Item("ItemID"))
                    dtQRHdr.Rows(0).Item("ItemNo") = Trim(ds.Tables(0).Rows(0).Item("ItemNo"))
                    dtQRHdr.Rows(0).Item("ColorID") = Trim(ds.Tables(0).Rows(0).Item("ColorID"))
                    dtQRHdr.Rows(0).Item("ColorDescr") = Trim(ds.Tables(0).Rows(0).Item("ColorDescr"))
                    dtQRHdr.Rows(0).Item("MaterialID") = Trim(ds.Tables(0).Rows(0).Item("MaterialID"))
                    dtQRHdr.Rows(0).Item("MaterialDescr") = Trim(ds.Tables(0).Rows(0).Item("MaterialDescr"))
                    dtQRHdr.Rows(0).Item("CustomerItemRef") = Trim(ds.Tables(0).Rows(0).Item("CustomerItemRef"))
                    dtQRHdr.Rows(0).Item("VendorItemRef") = Trim(ds.Tables(0).Rows(0).Item("VendorItemRef"))
                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("LatestDeliveryDate")) Then
                        dtQRHdr.Rows(0).Item("LatestDeliveryDate") = ds.Tables(0).Rows(0).Item("LatestDeliveryDate")
                    End If
                End If
            End If
            '------------------------------------------------------------------
            Return True
        End Function
        Public Sub DisplayQRHeader()
            If Trim(strQRHdrID) = "" Then Exit Sub
            If IsNothing(dtQRHdr) Then Exit Sub
            If dtQRHdr.Rows.Count < 1 Then Exit Sub

            Dim strValue As String
            '' ---- Vendor, Vendor Address, & inspection level --------------------------
            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~" & IIf(Val(strPOTypeID) < 10 OrElse Val(strPOTypeID) > 40, "35", "31"))  'Caption = Vendor (00~35), Company (00~31)
            Response.Write("<tr>")
            Response.Write("<td width='2%' class='BorderRight BorderBottom' valign='Top' nowrap>&nbsp;" & strValue & "&nbsp;</td>")
            Response.Write("<td  width='38%'class='BorderRight BorderBottom' valign='Top'>")
            If Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40 Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtQRHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & dtQRHdr.Rows(0).Item("Vendor") & "</a>")
            Else
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtQRHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtQRHdr.Rows(0).Item("CompanyName") & "</a>")
            End If
            Response.Write("</td>")

            strValue = IIf(Trim(dtQRHdr.Rows(0).Item("VendorAddressDescr")) = "", "Off-site", Replace(Replace(dtQRHdr.Rows(0).Item("VendorAddressDescr"), Chr(10), ""), Chr(13), "<br />"))
            Response.Write("<td width='2%' class='BorderRight BorderBottom' rowspan='2' valign='top' nowrap>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~34") & "&nbsp;</td>") ' Caption = 'Location'
            Response.Write("<td  width='58%' rowspan='2' valign='top' class='BorderRight BorderBottom'>" & strValue & "</td>")
            Response.Write("</tr>")
            '' --------------------------------------------------------------------------

            '' ---- Customer ------------------------------------------------------------
            strValue = IIf(Val(strPOTypeID) < 50, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~30"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~31")) 'Caption =  'Customer' (00~30), 'Company' (00~31)
            Response.Write("<tr>")
            Response.Write("<td width='2%' class='BorderRight BorderBottom' valign='Top' nowrap>&nbsp;" & strValue & "&nbsp;</td>")
            Response.Write("<td  width='38%'class='BorderRight BorderBottom' valign='Top'>")

            If Val(strPOTypeID) < 50 Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtQRHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & dtQRHdr.Rows(0).Item("Customer") & "</a>")
            Else
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COENTRY" & Chr(34) & ", " & Chr(34) & dtQRHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='AncHomePage'>" & dtQRHdr.Rows(0).Item("CompanyName") & "</a>")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            '' --------------------------------------------------------------------------

            '' ---- QR, Date of Inspection, Activity, & Status --------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' class='BorderLeft BorderRight BorderBottom' valign='Top'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~03") & "&nbsp;</td>") 'Caption = 'QR'
            Response.Write("<td width='38%' class='BorderRight BorderBottom'  valign='Top'>")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "QR" & Chr(34) & ", " & Chr(34) & Trim(dtQRHdr.Rows(0).Item("QRID")) & Chr(34) & ")' class='AncHomePage'>")
            Response.Write(dtQRHdr.Rows(0).Item("QR") & "&nbsp;</a>")
            Response.Write("</td>")

            Response.Write("<td colspan='2' class='BorderLeft BorderRight BorderBottom' align='left' nowrap valign='Top'>")
            Response.Write("&nbsp;" & IIf(Trim(dtQRHdr.Rows(0).Item("Activity")) = "", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~547"), DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~548") & " <span class='Bold'>" & dtQRHdr.Rows(0).Item("Activity") & "</span>") & "&nbsp;")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtQRHdr.Rows(0).Item("inspectionDt"), intDtFormat, True) & "")
            Response.Write("&nbsp;<span class='ErorMessage'><sup>" & Trim(dtQRHdr.Rows(0).Item("StatusDescr")) & "</sup></span>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            '' --------------------------------------------------------------------------

            '' ---- PO No. * Latest Delivery Date ---------------------------------------
            If intInspectionMode = 1 And Trim(dtQRHdr.Rows(0).Item("POID")) <> "" Then
                strValue = Trim(dtQRHdr.Rows(0).Item("BuyerPONo"))
                If Trim(strValue) = "" Then strValue = Trim(dtQRHdr.Rows(0).Item("PONo"))
                Response.Write("<tr>")
                Response.Write("<td width='2%' class='BorderLeft BorderRight BorderBottom' valign='Top'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~525") & "&nbsp;</td>") ' Caption = 'PO No.'
                Response.Write("<td width='38%' class='BorderRight BorderBottom'  valign='Top'>")
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & Trim(dtQRHdr.Rows(0).Item("POID")) & Chr(34) & ")' class='AncHomePage'>")
                Response.Write(strValue & "</a>&nbsp;</td>")

                Response.Write("<td colspan='2' class='BorderLeft BorderRight BorderBottom' align='left' nowrap valign='Top'>")
                Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~553") & "&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, strCaptionConfigPrefix.Remove(0, 3) & "21") & "&nbsp;")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtQRHdr.Rows(0).Item("LatestDeliveryDate"), intDtFormat, True) & "")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            '' --------------------------------------------------------------------------

            '' ---- Item No. * Latest Delivery Date -------------------------------------
            'If (intInspectionMode = 2 Or intInspectionMode = 3) And Trim(strQRPOItemDtlID) <> "" And Trim(dtQRHdr.Rows(0).Item("ItemID")) <> "" Then
            '    strValue = Trim(dtQRHdr.Rows(0).Item("CustomerItemRef"))
            '    If Trim(strValue) = "" Then strValue = Trim(dtQRHdr.Rows(0).Item("VendorItemRef"))
            '    If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(Trim(dtQRHdr.Rows(0).Item("ItemNo")), 2)
            '    If intInspectionMode = 2 AND Trim(dtQRHdr.Rows(0).Item("ColorDescr")) <> "" Then strValue &= " (" & Trim(dtQRHdr.Rows(0).Item("ColorDescr")) & ")"

            '    Response.Write("<tr>")
            '    Response.Write("<td width='2%' class='BorderLeft BorderRight BorderBottom' valign='Top'>&nbsp;Item Ref.&nbsp;</td>")
            '    Response.Write("<td width='38%' class='BorderRight BorderBottom'  valign='Top'>")
            '    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & Trim(dtQRHdr.Rows(0).Item("POID")) & Chr(34) & ", " & Chr(34) & Trim(dtQRHdr.Rows(0).Item("POItemHdrID")) & Chr(34) & ")' class='AncHomePage'>")
            '    Response.Write(strValue & "</a>&nbsp;</td>")

            '    Response.Write("<td colspan='2' class='BorderLeft BorderRight BorderBottom' align='left' nowrap valign='Top'>")
            '    Response.Write("&nbsp;Latest " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "&nbsp;")
            '    Response.Write("" & CommonFxn.DateCheck.DateToString(dtQRHdr.Rows(0).Item("LatestDeliveryDate"), intDtFormat, True) & "")
            '    Response.Write("</td>")
            '    Response.Write("</tr>")
            'End If
            '' --------------------------------------------------------------------------

        End Sub
#End Region

#Region " Load & Display PO Data "
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strValue, strValue1 As String

            If intInspectionMode < 4 OrElse Trim(strActivityID) = "" Then
                strQry = BaseQuery()
            Else
                strQry = BaseMaterialQuery()
            End If

            If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2"
            If Trim(strProcRange) <> "" Then strQry &= " And POItemDtl.pRowID+'|'+gActivity.pGenRowID in (" & strProcRange & ") "

            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( POHdr.BuyerPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.IIPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(FrontObject.removeZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                    " Or DtlItm.ItemNo like '%" & Replace(FrontObject.removeZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                    " Or DtlItm.ItemBriefDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItemHdr.UPCNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(gActivity.MainDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(shMR.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " ) "
            End If

            ' == Advance Search ============================================================================
            ' -- PO Types --------------------------------------------
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) = 1 Then
                    strQry &= " And Convert(int, POHdr.POType) <= 1 "
                Else
                    strQry &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If
            strValue = ""
            If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("SOTypes"))
            If Trim(strValue) <> "" And Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= ", "
            If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("POTypes"))
            If Trim(strValue) <> "" Then strQry &= " And Convert(int, POHdr.POType) in (" & Trim(strValue) & ") "
            ' -- End - PO Types --------------------------------------

            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                    strQry &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 18
                    If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "POItemHdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "POItemHdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "POItemHdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "POItemHdr.DeliveryDt"
                    End If
                    strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 30, 31, 32, 33, 50, 51, 52, 53 ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                    strValue = IIf(Val(arrParamString(24)) < 50, "EstimatedDt", "ActualDt")
                    If InStr("__31__51__", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000001') = 1 "
                    ElseIf InStr("__32__52__", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000002') = 2 "
                    ElseIf InStr("__33__53__", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000003') = 3 "
                    Else
                        strValue1 = ""
                    End If

                    strQry &= " And POItemHdr.pRowID in (SELECT POItemDtl.POItemHdrID From POItemDtl " & _
                        "   INNER JOIN POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "       And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case 8      'Target Date
                    strQry &= " And POTnA.EstimatedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, POTnA.EstimatedDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Activity --------------------------------------------
            If Trim(arrParamString(25)) <> "" And Trim(arrParamString(25)) <> "0" Then strQry &= " And POTnA.ActivityID = '" & arrParamString(25) & "' "
            ' -- End Activity ----------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(26))
                Case 30, 31, 32, 33, 50, 51, 52         ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                    If InStr("--31--51--", Val(arrParamString(26))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000001') = 1 "
                    ElseIf InStr("--32--52--", Val(arrParamString(26))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000002') = 2 "
                    ElseIf InStr("--33--53--", Val(arrParamString(26))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000003') = 3 "
                    Else
                        strValue1 = ""
                    End If

                    strQry &= " And POItemHdr.pRowID in (SELECT POItemDtl.POItemHdrID From POItemDtl " & _
                        "   INNER JOIN POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "       And POTnA.ActualDt is " & IIf(Val(arrParamString(26)) < 50, " not ", "") & " null " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case 78        ' 78 - Intial Consolidation not done
                    strQry &= " And POItemHdr.pRowID not in (SELECT vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "                   WHERE vslItm.POItemHdrRowID = POItemHdr.pRowID) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(27)) > 0 Then strQry &= " And POHdr.OrderType = " & (Val(arrParamString(27)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(29)) <> "" Then strQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(29)) & "' "
            ' -- End - PO Level --------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 12             ' 12 - Customer
                        strQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " ) "

                    Case 13             ' 13 - Vendor
                        strQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 14             ' 14 - Team
                        strQry &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(shMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 21             ' 21 - Item
                        strQry &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or DtlItm.ItemBriefDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.pRowID in (SELECT POItemDtl.POItemHdrID From POItemDtl " & _
                            "           INNER JOIN ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           INNER JOIN GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           INNER JOIN GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           INNER JOIN GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "           ) " & _
                            "   ) "
                    Case 22             ' 22 - Voyage
                        strQry &= " And ( POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case Else           ' ALL
                        strQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(shMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or DtlItm.ItemBriefDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                            " Or POItemHdr.pRowID in (SELECT POItemDtl.POItemHdrID From POItemDtl " & _
                            "           INNER JOIN ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           INNER JOIN GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           INNER JOIN GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           INNER JOIN GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "           ) " & _
                            " Or POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            If Trim(strQRHdrID) = "" Then     ' Criteria from QR Nav
                ' Customer; Buyer; Department; Customer Country
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
                strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (SELECT aAddr.AssoID From AssoAddress aAddr " & _
                    " WHERE aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE## )")

                ' Vendor; Vendor Contact; Vendor Country
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
                strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (SELECT aAddr.AssoID From AssoAddress aAddr " & _
                    " WHERE aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

                ' MR; QR;
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(91)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(92)))
            End If

            ' Product Category
            strQry &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(88)), "DtlItm.ProdID IN (SELECT gdProd.pGenRowID FROM GenMst gdProd " & _
                " INNER JOIN GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " WHERE gdProd.pGenRowID = DtlItm.ProdID ##WHERE## )")

            ' Product
            strQry &= FrontObject.GetMultiSelectionHelp("DtlItm.ProdID", Trim(arrParamString(89)))

            ' Team; LR; QPA
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(90)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(93)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(94)))

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(95)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(96)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(97)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(98)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(99)))

            ' Ship Via
            strQry &= FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID ", Trim(arrParamString(100)))
            strQry &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(101)))
            strQry &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(102)))

            ' Project Name
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(103)))
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            strQry = " SELECT v.CustomerID, v.Customer, v.VendorID, v.Vendor, v.CompanyID, v.CompanyName, " & _
                " v.TeamID, v.Team, v.MRTeam, v.MR, v.QRID, v.QR, v.ActivityID, v.Activity, " & _
                " v.POID, v.PONO, v.BuyerPODt, v.IIPONo, v.ReciptDate, v.HotStatus, v.POStatus, " & _
                " v.ShipModeDescr, v.POLevelDescr, v.ProjectNameDescr, v.POCategoryDescr, v.POType, v.OrderType, " & _
                " v.Inspector,v.PlanDt, v.InspectorID, v.POHdrRowID, v.PODtlRowID, v.ItemStatus, v.POItemStatus, " & _
                " v.SetItemID, v.ItemID, v.ItemSet, v.SetNo, v.ItemNo, v.ItemBriefDescr, v.ProductCategory, v.ProductSubCategory, v.Product, " & _
                " v.CustomerItemRef, v.CustomerItemRef2, v.VendorItemRef, v.ColorDescr, v.ColorDescrDtl, " & _
                " v.MaterialID, v.MaterialDescr, v.MaterialAddOnInfo, v.OrderQty, v.InspectedTD, " & _
                " v.DeliveryDt, v.ConfirmDelDt, v.ShipTargetDt, v.ExFactory, v.ExtendedDt, v.NoOfExtension, v.LatestDelDt, v.ETD, v.EstimatedDt " & _
                " FROM (" & strQry & ") v " & _
                " WHERE v.InspectedTD <= v.OrderQty " & _
                " ORDER BY v.POID, v.ActivityID, v.POHdrRowID, v.PODtlRowID, v.MaterialID "
            DataSet = CommonFxn.GetData(strQry)
            FillDetail = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function

        Private Function BaseQuery() As String
            Dim strQry As String
            '------------Load PO Item details------------------------
            strQry = " SELECT DISTINCT ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(POHdr.POType,'') as POType, ISNULL(POHdr.IIPONo,'') As IIPONo, ISNULL(POHdr.pRowID,'') As POID, " & _
                " POHdr.OrderType, POHdr.Status POStatus, POItemHdr.Status As ItemStatus, " & _
                " POItemStatus = dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), POItemHdr.HotStatus, " & _
                " ISNULL(genPOLvl.MainDescr,'') As POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr,  " & _
                " POHdr.ReciptDate, POHdr.BuyerPODt, POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt) As ShipTargetDt, " & _
                " POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " ISNULL((SELECT Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   WHERE DlyExtn.POItemHdrID = POItemHdr.pRowID),0) As NoOfExtension, " & _
                " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) As LatestDelDt, " & _
                " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) As ETD, POTnA.EstimatedDt, POTnA.PlanDt, " & _
                " " & _
                " ISNULL(POItemHdr.ItemID,'') As SetItemID, POItemHdr.ItemSet, ISNULL(HdrItm.ItemNo,'') As SetNo, " & _
                " ISNULL(POItemHdr.pRowID,'') as POHdrRowID, ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, " & _
                " ISNULL(POItemHdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
                " ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef, ISNULL(gdShip.MainDescr,'') As ShipModeDescr, " & _
                " ISNULL(POItemDtl.pRowID,'') as PODtlRowID, ISNULL(POItemDtl.ItemID,'') as ItemID, POItemDtl.OrderQty, ISNULL(DtlItm.ItemNo,'') As ItemNo, " & _
                " ISNULL(DtlItm.ItemBriefDescr,ISNULL(DtlItm.ItemDescr,'')) As ItemBriefDescr, " & _
                " '' As MaterialID, '' As MaterialDescr, '' As MaterialAddOnInfo, " & _
                "  " & _
                " ISNULL(Cust.DisplayName,'') as Customer, POHdr.CustomerID, " & _
                " ISNULL(Ven.DisplayName,'') as Vendor, POHdr.VendorID, " & _
                " ISNULL(Team.TeamDescr,'') as Team, POHdr.TeamID, " & _
                " ISNULL(Co.DisplayName,'') as CompanyName, ISNULL(POHdr.CompanyID,'') As CompanyID, " & _
                " ISNULL(shMR.UserName,'') as MR, POHdr.MRTeam, " & _
                " ISNULL(shQR.UserName,'') as QR , POHdr.QRID, " & _
                " ISNULL(sdQR.UserName,'') as Inspector, ISNULL(POTnA.SubTeamMemberID,'') As InspectorID, " & _
                " ISNULL(POItemHdr.ColorID,'') As HdrColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(POItemDtl.ColorID,'') As DtlColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(gActivity.MainDescr,'') As Activity , POTnA.ActivityID," & _
                " ISNULL(GenDtlItm2.MainDescr,'') As ProductCategory, " & _
                " ISNULL(GenDtlItm1.MainDescr,'') As ProductSubCategory, " & _
                " ISNULL(GenDtlItm.MainDescr,'') As Product, " & _
                " ISNULL((SELECT Sum(Case " & _
                "                 When Convert(int, AnyQRHdr.Status) in (0, 10, 30) Then AnyQRPO.OrderQty " & _
                "                 When Convert(int, AnyQRHdr.Status) in (40, 45, 50) Then AnyQRItem.AcceptedQty " & _
                "                 Else AnyQRItem.AvailableQty " & _
                "           End) " & _
                " 	    From QRPOItemDtl AnyQRItem " & _
                " 	    INNER JOIN QRFeedbackHdr AnyQRHdr on AnyQRHdr.pRowID = AnyQRItem.QRHdrID " & _
                "         	    And AnyQRHdr.ActivityID = POTnA.ActivityID " & _
                "         	    And Convert(int, AnyQRHdr.Status) in (0, 10, 30, 40, 45, 50) " & _
                " 	    INNER JOIN POItemDtl AnyQRPO on AnyQRPO.pRowID = AnyQRItem.POItemDtlRowID " & _
                " 	    WHERE AnyQRItem.POItemDtlRowID = POItemDtl.pRowID),0) As InspectedTD " & _
                " FROM POTnA " & _
                "       INNER JOIN GenMst gActivity On gActivity.GenID = '045' And gActivity.LocID='SYS' AND gActivity.pGenRowID = POTnA.ActivityID " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                "       INNER JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                "       INNER JOIN AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                "       INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " LEFT JOIN GenMst GenDtlItm On GenDtlItm.pGenRowID= DtlItm.ProdID " & _
                " LEFT JOIN GenMst GenDtlItm1 On GenDtlItm1.pGenRowID = GenDtlItm.chrVal3 " & _
                " LEFT JOIN GenMst GenDtlItm2 On GenDtlItm2.pGenRowID = GenDtlItm1.chrVal1 " & _
                " LEFT JOIN ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID " & _
                " LEFT JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " LEFT JOIN AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " LEFT JOIN UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                " LEFT JOIN SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
                " LEFT JOIN SubTeamHeader shQR on shQR.pRowID = POHdr.QRID " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = POTna.SubTeamMemberID " & _
                " LEFT JOIN SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " LEFT JOIN SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " LEFT JOIN GenMst gdShip on gdShip.GenID = '175' And gdShip.pGenRowID = POItemHdr.ShipModeID " & _
                " LEFT JOIN GenMst gdLoad On gdLoad.pGenRowID = POItemHdr.PortofLoadingID " & _
                " LEFT JOIN GenMst gdDisc On gdDisc.pGenRowID = POItemHdr.PortofDischargeID " & _
                " LEFT JOIN GenMst On GenMst.pGenRowID = POItemHdr.ColorID And GenMst.GenID = '010' " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " LEFT JOIN GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " LEFT JOIN GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " LEFT JOIN GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                " LEFT JOIN GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                " LEFT JOIN GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                " LEFT JOIN GenMst genPOLvl On genPOLvl.pGenRowID = POHdr.POLevelID " & _
                " LEFT JOIN GenMst GenPrjName On GenPrjName.pGenRowID = POHdr.ProjectName " & _
                " LEFT JOIN GenMst GenPOCatg On GenPOCatg.pGenRowID = POHdr.POCatgID " & _
                " LEFT JOIN UserMaster um On um.pUserID = POHdr.recUser " & _
                " WHERE POTnA.ActualDt is null " & _
                "   AND Convert(int,POHdr.Status) in (0,20,70) And POItemHdr.Status <= 20 "

            If Trim(strQRHdrID) <> "" Then
                strQry &= " And POHdr.CustomerID = '" & Trim(dtQRHdr.Rows(0).Item("CustomerID")) & "' " & _
                    "       And POHdr.VendorID = '" & Trim(dtQRHdr.Rows(0).Item("VendorID")) & "' " & _
                    "       And Convert(int, POHdr.POType) " & IIf(Val(dtQRHdr.Rows(0).Item("POType")) < 20, "<20", " = " & Val(dtQRHdr.Rows(0).Item("POType"))) & " " & _
                    "       And POHdr.QRID = '" & Trim(dtQRHdr.Rows(0).Item("QRID")) & "' " & _
                    "       And POItemDtl.pRowID not in (SELECT thisQR.POItemDtlRowID " & _
                    "               From QRPOItemDtl thisQR " & _
                    "               WHERE thisQR.QRHdrID = '" & dtQRHdr.Rows(0).Item("pRowID") & "' " & _
                    "               And thisQR.POItemDtlRowID = POItemDtl.pRowID) "
                If intInspectionMode = 1 AndAlso Trim(dtQRHdr.Rows(0).Item("POID")) <> "" Then
                    strQry &= " And POHdr.pRowID = '" & Trim(dtQRHdr.Rows(0).Item("POID")) & "' "
                ElseIf (intInspectionMode = 2 OrElse intInspectionMode = 3) AndAlso Trim(strQRPOItemHdrID) <> "" AndAlso Trim(dtQRHdr.Rows(0).Item("ItemID")) <> "" Then
                    strQry &= " And POItemDtl.ItemID = '" & Trim(dtQRHdr.Rows(0).Item("ItemID")) & "' "
                    If intInspectionMode = 2 Then strQry &= " And ISNULL(POItemDtl.ColorID,'') = '" & Trim(dtQRHdr.Rows(0).Item("ColorID")) & "' "
                End If
            Else
                strQry &= " And POHdr.QRID in (SELECT sd.SubTeamHdrID From SubTeamDtl sd " & _
                    " WHERE sd.SubTeamHdrID = POHdr.QRID And sd.UserID = '" & Trim(CommonFxn.User.ID) & "' ) "

                '' Changes By Virendra Singh, 12/08/2015
                '' Remove PO which inspection already generated but in open mode 
                If CommonFxn.GetValidationValue(99) = 1 Then
                    strQry &= "  And POItemDtl.pRowID not in (select QRDtl.POItemDtlRowID from QRFeedbackHdr QRHdr inner join QRPOItemDtl QRDtl on QRHdr.pRowID=QRDtl.QRHdrID where QRHdr.Status in ('00','10','30') and QRHdr.ActivityID='" & strActivityID & "' ) "
                End If

                End If

                If Trim(strPOItemDtlRowID) <> "" Then
                    strQry &= " AND POHdr.pRowID in (SELECT Hdr1.POID From POItemHdr Hdr1 " & _
                        "       INNER JOIN POItemDtl Dtl1 on Dtl1.POItemHdrID = Hdr1.pRowID " & _
                        "       WHERE Hdr1.POID = POHdr.pRowID " & _
                        "           And Dtl1.pRowID = '" & Trim(strPOItemDtlRowID) & "' ) "
                End If
                If Trim(strActivityID) <> "" Then
                    strQry &= " AND gActivity.pGenRowID = '" & strActivityID & "' "
                Else
                    strQry &= " AND ISNULL(POTnA.MaterialID, '') = '' "
                End If
                ' --------------------------------------------------------

                Return strQry
        End Function

        Private Function BaseMaterialQuery() As String
            Dim strQry As String
            '------------Load PO Item details------------------------
            strQry = " SELECT DISTINCT ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(POHdr.POType,'') as POType, ISNULL(POHdr.IIPONo,'') As IIPONo, ISNULL(POHdr.pRowID,'') As POID, " & _
                " POHdr.OrderType, POHdr.Status POStatus, POItemHdr.Status As ItemStatus, " & _
                " POItemStatus = dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), POItemHdr.HotStatus, " & _
                " ISNULL(genPOLvl.MainDescr,'') As POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr,  " & _
                " POHdr.ReciptDate, POHdr.BuyerPODt, POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt) As ShipTargetDt, " & _
                " POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " ISNULL((SELECT Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   WHERE DlyExtn.POItemHdrID = POItemHdr.pRowID),0) As NoOfExtension, " & _
                " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) As LatestDelDt, " & _
                " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) As ETD, POTnA.EstimatedDt, POTnA.PlanDt, " & _
                " " & _
                " ISNULL(POItemHdr.ItemID,'') As SetItemID, POItemHdr.ItemSet, ISNULL(HdrItm.ItemNo,'') As SetNo, " & _
                " ISNULL(POItemHdr.pRowID,'') as POHdrRowID, ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, " & _
                " ISNULL(POItemHdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
                " ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef, ISNULL(gdShip.MainDescr,'') As ShipModeDescr, " & _
                " ISNULL(POItemDtl.pRowID,'') as PODtlRowID, ISNULL(POItemDtl.ItemID,'') as ItemID, ISNULL(DtlItm.ItemNo,'') As ItemNo, " & _
                " ISNULL(DtlItm.ItemBriefDescr,ISNULL(DtlItm.ItemDescr,'')) As ItemBriefDescr, " & _
                " ISNULL(POTnA.ReqdQty, 0) As OrderQty, ISNULL(POTnA.MaterialID, '') As MaterialID, ISNULL(mm.ItemDescr,'') As MaterialDescr, ISNULL(POTnA.AddOnInfo,'') As MaterialAddOnInfo," & _
                "  " & _
                " ISNULL(Cust.DisplayName,'') as Customer, POHdr.CustomerID, ISNULL(Ven.DisplayName,'') as Vendor, POHdr.VendorID, " & _
                " ISNULL(Team.TeamDescr,'') as Team, POHdr.TeamID, ISNULL(Co.DisplayName,'') as CompanyName, ISNULL(POHdr.CompanyID,'') As CompanyID, " & _
                " ISNULL(shMR.UserName,'') as MR, POHdr.MRTeam, ISNULL(shQR.UserName,'') as QR , POHdr.QRID, " & _
                " ISNULL(sdQR.UserName,'') as Inspector, ISNULL(POTnA.SubTeamMemberID,'') As InspectorID, " & _
                " ISNULL(POItemHdr.ColorID,'') As HdrColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(POItemDtl.ColorID,'') As DtlColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(gActivity.MainDescr,'') As Activity , POTnA.ActivityID," & _
                " ISNULL(GenDtlItm2.MainDescr,'') As ProductCategory, " & _
                " ISNULL(GenDtlItm1.MainDescr,'') As ProductSubCategory, " & _
                " ISNULL(GenDtlItm.MainDescr,'') As Product, " & _
                " ISNULL((SELECT Sum(Case " & _
                "                 When Convert(int, AnyQRHdr.Status) in (0, 10, 30) Then AnyPOTnA.ReqdQty " & _
                "                 When Convert(int, AnyQRHdr.Status) in (40, 45, 50) Then AnyQRItemDtl.AcceptedQty " & _
                "                 Else AnyQRItemDtl.AvailableQty " & _
                "           End) " & _
                " 	    From QRPOItemDtl AnyQRItemDtl " & _
                " 	    INNER JOIN QRPOItemHdr AnyQRItemHdr on AnyQRItemHdr.pRowID = AnyQRItemDtl.QRPOItemHdrID " & _
                " 	    INNER JOIN QRFeedbackHdr AnyQRHdr on AnyQRHdr.pRowID = AnyQRItemHdr.QRHdrID " & _
                "         	    And AnyQRHdr.ActivityID = POTnA.ActivityID " & _
                "         	    And Convert(int, AnyQRHdr.Status) in (0, 10, 30, 40, 45, 50) " & _
                " 	    INNER JOIN POTnA AnyPOTnA on AnyPOTnA.POItemDtlRowID = AnyQRItemDtl.POItemDtlRowID " & _
                " 	            And AnyPOTnA.ActivityID = POTnA.ActivityID " & _
                " 	            And AnyPOTnA.MaterialID = POTnA.MaterialID" & _
                " 	    WHERE AnyQRItemDtl.POItemDtlRowID = POItemDtl.pRowID And AnyQRItemHdr.BaseMaterialID = POTnA.MaterialID),0) As InspectedTD " & _
                " FROM POTnA " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                "       INNER JOIN GenMst gActivity On gActivity.GenID = '045' And gActivity.LocID='SYS' AND gActivity.pGenRowID = POTnA.ActivityID " & _
                "       INNER JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
                "       LEFT JOIN vwMaterialMst mm On mm.pRowID = POTnA.MaterialID " & _
                "       INNER JOIN AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                "       INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " LEFT JOIN GenMst GenDtlItm On GenDtlItm.pGenRowID= DtlItm.ProdID " & _
                " LEFT JOIN GenMst GenDtlItm1 On GenDtlItm1.pGenRowID = GenDtlItm.chrVal3 " & _
                " LEFT JOIN GenMst GenDtlItm2 On GenDtlItm2.pGenRowID = GenDtlItm1.chrVal1 " & _
                " LEFT JOIN ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID " & _
                " LEFT JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " LEFT JOIN AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " LEFT JOIN UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                " LEFT JOIN SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
                " LEFT JOIN SubTeamHeader shQR on shQR.pRowID = POHdr.QRID " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = POTna.SubTeamMemberID " & _
                " LEFT JOIN SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " LEFT JOIN SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " LEFT JOIN GenMst gdShip on gdShip.GenID = '175' And gdShip.pGenRowID = POItemHdr.ShipModeID " & _
                " LEFT JOIN GenMst gdLoad On gdLoad.pGenRowID = POItemHdr.PortofLoadingID " & _
                " LEFT JOIN GenMst gdDisc On gdDisc.pGenRowID = POItemHdr.PortofDischargeID " & _
                " LEFT JOIN GenMst On GenMst.pGenRowID = POItemHdr.ColorID And GenMst.GenID = '010' " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " LEFT JOIN GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " LEFT JOIN GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " LEFT JOIN GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                " LEFT JOIN GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                " LEFT JOIN GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                " LEFT JOIN GenMst genPOLvl On genPOLvl.pGenRowID = POHdr.POLevelID " & _
                " LEFT JOIN GenMst GenPrjName On GenPrjName.pGenRowID = POHdr.ProjectName " & _
                " LEFT JOIN GenMst GenPOCatg On GenPOCatg.pGenRowID = POHdr.POCatgID " & _
                " LEFT JOIN UserMaster um On um.pUserID = POHdr.recUser " & _
                " WHERE POTnA.ActualDt is null " & _
                "   AND Convert(int,POHdr.Status) in (0,20,70) And POItemHdr.Status <= 20 "

            If Trim(strQRHdrID) <> "" Then
                strQry &= " And POHdr.CustomerID = '" & Trim(dtQRHdr.Rows(0).Item("CustomerID")) & "' " & _
                    "       And POHdr.VendorID = '" & Trim(dtQRHdr.Rows(0).Item("VendorID")) & "' " & _
                    "       And Convert(int, POHdr.POType) " & IIf(Val(dtQRHdr.Rows(0).Item("POType")) < 20, "<20", " = " & Val(dtQRHdr.Rows(0).Item("POType"))) & " " & _
                    "       And POHdr.QRID = '" & Trim(dtQRHdr.Rows(0).Item("QRID")) & "' " & _
                    "       And POTnA.pRowID + '|' + POItemDtl.pRowID NOT IN (SELECT thisPOTnA.pRowID + '|' + thisQRDtl.POItemDtlRowID " & _
                    "                                             FROM POTnA thisPOTnA" & _
                    "                                             INNER JOIN QRPOItemDtl thisQRDtl ON thisQRDtl.POItemDtlRowID = thisPOTnA.POItemDtlRowID" & _
                    "                                             INNER JOIN QRPOItemHdr thisQRHdr ON thisQRHdr.pRowID = thisQRDtl.QRPOItemHdrID" & _
                    "                                                 WHERE thisQRHdr.QRHdrID = '" & Trim(dtQRHdr.Rows(0).Item("pRowID")) & "' " & _
                    "                                                     AND thisPOTnA.pRowID = POTnA.pRowID  AND thisQRDtl.POItemDtlRowID = POItemDtl.pRowID " & _
                    "                                                     AND thisPOTnA.MaterialID = thisQRHdr.BaseMaterialID " & _
                    "                                             ) "
                If intInspectionMode > 3 AndAlso Trim(strQRPOItemHdrID) <> "" AndAlso Trim(dtQRHdr.Rows(0).Item("MaterialID")) <> "" Then
                    strQry &= " AND POTnA.MaterialID = '" & Trim(dtQRHdr.Rows(0).Item("MaterialID")) & "' "
                    If intInspectionMode = 4 Then strQry &= " And ISNULL(POItemDtl.ColorID,'') = '" & Trim(dtQRHdr.Rows(0).Item("ColorID")) & "' "
                End If
            Else
                strQry &= " And POHdr.QRID in (SELECT sd.SubTeamHdrID From SubTeamDtl sd " & _
                    " WHERE sd.SubTeamHdrID = POHdr.QRID And sd.UserID = '" & Trim(CommonFxn.User.ID) & "' ) "
            End If

            If Trim(strActivityID) <> "" Then strQry &= " AND gActivity.pGenRowID = '" & Trim(strActivityID) & "' "

            If Trim(strPOItemDtlRowID) <> "" Then
                strQry &= " And POHdr.pRowID in (SELECT Hdr1.POID From POItemHdr Hdr1 " & _
                    "       INNER JOIN POItemDtl Dtl1 on Dtl1.POItemHdrID = Hdr1.pRowID " & _
                    "       WHERE Hdr1.POID = POHdr.pRowID " & _
                    "           And Dtl1.pRowID = '" & Trim(strPOItemDtlRowID) & "' ) "
                If Trim(strMaterialID) <> "" Then strQry &= " AND POTnA.MaterialID = '" & Trim(strMaterialID) & "' "
                If Trim(strItemTypeID) <> "" Then strQry &= " AND CONVERT(INT, POTnA.ItemType) = '" & Val(strItemTypeID) & "' "
            End If

            ' ''--------------------------------------------------------
            Return strQry
        End Function

        Protected Sub FillGrid()
            Dim iLoop0, i, iPOType, iCheckbox As Integer
            Dim strLastPOID, strLastActivity, strLastPOItemDtl, strPOItemDtl, strToolTip, strItemBody, strItemRef, _
                strSaveHdrParam, strSaveItemParam, strSaveMaterialParam, strBPOAnchor, strPOIAnchor, strValue, strValue2, strVal, strVal2 As String
            Dim blnShowCommercialInfo, blnShowPO, blnShowPOItem As Boolean
            Dim dr() As DataRow

            strLastPOID = "" : strLastActivity = "" : strLastPOItemDtl = "" : strToolTip = ""
            strSaveHdrParam = "" : strSaveItemParam = "" : strSaveMaterialParam = ""

            If IsNothing(dtPODtl) Then Exit Sub

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td colspan='" & IIf(Trim(strQRHdrID) <> "", 3, 2) & "' valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & IIf(Trim(strQRHdrID) <> "", "540", "525")) & "</td>")   '' IIf(Trim(strQRHdrID) <> "", "SELECT <br />", "") & "PO No." & "</td>")

            If Trim(strQRHdrID) = "" Then
                Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~524"), " ", "<br/>") & "</td>") 'SELECT<br/>Activity
                Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~35") & "</td>") 'Vendor
                Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~30") & "</td>") 'Customer
                Response.Write("<td nowrap valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~01"), " ", "<br/>") & "</td>") 'MR
                Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~03"), " ", "<br/>") & "</td>") 'SELECT<br/>QR
            End If

            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~533") & "</td>") 'Inspector
            Response.Write("<td colspan='" & IIf(Trim(strQRHdrID) <> "", 4, 3) & "' valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~51"), " ", "<br/>") & "</td>") 'Item<br/>Reference
            If intInspectionMode > 3 Then Response.Write("<td colspan='" & IIf(Trim(strQRHdrID) <> "", 2, 1) & "' valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~536"), " ", "<br/>") & "</td>") 'Material<br/>Descr
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~120"), " ", "<br/>") & "</td>") 'Item<br/>Descr
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & IIf(intInspectionMode < 4, "206", "539")) & "</td>") 'Order<br/>Quantity' , Required <br/>Quantity
            Response.Write("<td nowrap valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~528"), " ", "<br/>", 1, 1) & "</td>") 'Inspected<br/>Till Date
            Response.Write("<td nowrap valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~537"), " ", "<br/>", 1, 1) & "</td>") 'Balance<br/>To Inspect
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~530"), " ", "<br/>") & "</td>") 'PO<br/>Date
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~538"), " ", "<br/>") & "</td>") 'Plan<br/>Date
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~111"), " ", "<br/>") & "</td>") 'Target<br/>Date
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, strCaptionConfigPrefix.Remove(0, 3) & "24") & "</td>")
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~113"), " ", "<br/>") & "</td>") 'Ship<BR>Via
            Response.Write("</tr>")

            iCheckbox = 0
            For iLoop0 = (intSelectedPage * intPageSize) To dtPODtl.Rows.Count - 1
                If (iLoop0 >= ((intSelectedPage + 1) * intPageSize)) _
                    AndAlso (Trim(dtPODtl.Rows(iLoop0).Item("POID")) <> Trim(strLastPOID) OrElse Trim(dtPODtl.Rows(iLoop0).Item("ActivityID")) <> Trim(strLastActivity)) Then Exit For

                iPOType = Val(dtPODtl.Rows(iLoop0).Item("POType"))
                strCaptionConfigPrefix = "76~" & IIf(iPOType < 50, "21", "31") & "~"
                blnShowCommercialInfo = CommonFxn.GetOption(IIf(iPOType > 50, "302015", "301015") & "011") OrElse Not CommonFxn.GetOption(IIf(iPOType > 50, "302015", "301015") & "044")

                strSaveHdrParam = "" : strSaveItemParam = "" : strSaveMaterialParam = "" : blnShowPOItem = True

                blnShowPO = Trim(strLastPOID) <> Trim(dtPODtl.Rows(iLoop0).Item("POID")) OrElse Trim(strLastActivity) <> Trim(dtPODtl.Rows(iLoop0).Item("ActivityID"))
                If intInspectionMode > 3 Then blnShowPOItem = blnShowPO OrElse Trim(strLastPOItemDtl) <> Trim(dtPODtl.Rows(iLoop0).Item("PODtlRowID"))

                If Trim(strQRHdrID) = "" AndAlso blnShowPO Then
                    dr = dtPODtl.Select("POID = '" & dtPODtl.Rows(iLoop0).Item("POID") & "' And ActivityID = '" & dtPODtl.Rows(iLoop0).Item("ActivityID") & "' And POItemStatus = 0 ")
                    strVal = "" : strVal2 = "" : i = 0
                    While i < dr.Length
                        strPOItemDtl = Trim(dr(i).Item("PODtlRowID"))
                        strVal &= IIf(Trim(strVal) = "", "", "|") & strPOItemDtl

                        Do While i < dr.Length AndAlso Trim(strPOItemDtl) = Trim(dr(i).Item("PODtlRowID"))
                            If intInspectionMode > 3 Then
                                strVal &= Chr(29) & Trim(dr(i).Item("MaterialID")) & Chr(27) & FrontObject.FixJSText(Trim(dr(i).Item("MaterialAddOnInfo")))
                            End If
                            i += 1
                        Loop
                    End While

                    strSaveHdrParam = "<a class='AncHomePage' href='javascript:OnPOItemAnchorClick(" _
                        & Chr(34) & dtPODtl.Rows(iLoop0).Item("VendorID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("CustomerID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("QRID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("ActivityId") _
                        & "!~|" & CommonFxn.DateCheck.DateToString(IIf(blnCurrentDt, Now(), dtPODtl.Rows(iLoop0).Item("EstimatedDt")), 0) _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("POType") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("CompanyID") _
                        & "!~|" & strVal & Chr(34) & ")'>"
                End If


                If Trim(strQRHdrID) = "" AndAlso blnShowPOItem Then
                    strVal = dtPODtl.Rows(iLoop0).Item("PODtlRowID")
                    If intInspectionMode > 3 Then
                        dr = dtPODtl.Select("POID = '" & dtPODtl.Rows(iLoop0).Item("POID") & "' And ActivityID = '" & dtPODtl.Rows(iLoop0).Item("ActivityID") & "' And PODtlRowID = '" & dtPODtl.Rows(iLoop0).Item("PODtlRowID") & "'  And POItemStatus = 0 ")
                        For i = 0 To dr.Length - 1
                            strVal &= Chr(29) & Trim(dr(i).Item("MaterialID")) & Chr(27) & FrontObject.FixJSText(Trim(dr(i).Item("MaterialAddOnInfo")))
                        Next
                    End If
                    strSaveItemParam = "<a class='AncHomePage' href='javascript:OnPOItemAnchorClick(" _
                        & Chr(34) & dtPODtl.Rows(iLoop0).Item("VendorID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("CustomerID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("QRID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("ActivityID") _
                        & "!~|" & CommonFxn.DateCheck.DateToString(IIf(blnCurrentDt, Now(), dtPODtl.Rows(iLoop0).Item("EstimatedDt")), 0) _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("POType") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("CompanyID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("PODtlRowID") _
                        & "!~|" & strVal & Chr(34) & ")'>"
                End If

                If Trim(strQRHdrID) = "" AndAlso intInspectionMode > 3 Then
                    strVal = dtPODtl.Rows(iLoop0).Item("PODtlRowID") & Chr(29) & dtPODtl.Rows(iLoop0).Item("MaterialID") & Chr(27) & FrontObject.FixJSText(Trim(dtPODtl.Rows(iLoop0).Item("MaterialAddOnInfo")))
                    strSaveMaterialParam = "<a class='AncHomePage' href='javascript:OnPOItemAnchorClick(" _
                        & Chr(34) & dtPODtl.Rows(iLoop0).Item("VendorID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("CustomerID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("QRID") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("ActivityID") _
                        & "!~|" & CommonFxn.DateCheck.DateToString(IIf(blnCurrentDt, Now(), dtPODtl.Rows(iLoop0).Item("EstimatedDt")), 0) _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("POType") _
                        & "!~|" & dtPODtl.Rows(iLoop0).Item("CompanyID") _
                        & "!~|" & strVal & Chr(34) & ")'>"
                End If

                strItemRef = ""
                If iPOType < 50 Then
                    strItemRef &= Trim(dtPODtl.Rows(iLoop0).Item("CustomerItemRef"))
                Else
                    strItemRef &= Trim(dtPODtl.Rows(iLoop0).Item("VendorItemRef"))
                End If
                If Trim(strItemRef) <> "" Then
                    If Trim(dtPODtl.Rows(iLoop0).Item("SetItemID")) <> "" Then
                        strItemRef &= " (" & FrontObject.removeZeros(dtPODtl.Rows(iLoop0).Item("SetNo"), 2) & ") "
                    Else
                        strItemRef &= " (" & dtPODtl.Rows(iLoop0).Item("ItemSet") & ") "
                    End If
                End If
                If Trim(strItemRef) = "" Then
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemRef = Trim(dtPODtl.Rows(iLoop0).Item("ItemNo"))
                    Else
                        strItemRef = FrontObject.removeZeros(Trim(dtPODtl.Rows(iLoop0).Item("ItemNo")), 2)
                    End If
                End If

                If Trim(dtPODtl.Rows(iLoop0).Item("ColorDescrDtl")) <> "" Then strItemRef &= " (" & Replace(Trim(dtPODtl.Rows(iLoop0).Item("ColorDescrDtl")), "'", "&#039;") & ")"
                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtPODtl.Rows(iLoop0).Item("PONO")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.:</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("PONO")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>PO No.:</b> " & FrontObject.removeZeros(Trim(dtPODtl.Rows(iLoop0).Item("IIPONO")), 3) & "<br />"
                If iPOType < 50 And Trim(dtPODtl.Rows(iLoop0).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & ":</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                If iPOType < 10 Or iPOType > 40 And Trim(dtPODtl.Rows(iLoop0).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & ":</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(iLoop0).Item("CustomerItemRef2")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & ":</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("CustomerItemRef2")), "'", "&#039;") & "<br />"
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("ItemNo")), "'", "&#039;") & "<br />"
                Else                 
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtPODtl.Rows(iLoop0).Item("ItemNo")), 2)), "'", "&#039;") & "<br />"
                End If
                strItemBody &= "<b>Product Category:</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("ProductCategory")), "'", "&#039;")
                strItemBody &= "<b>Product Sub Category:</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("ProductSubCategory")), "'", "&#039;")
                strItemBody &= "<b>Product:</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("Product")), "'", "&#039;")
                If Trim(dtPODtl.Rows(iLoop0).Item("ColorDescrDtl")) <> "" Then strItemBody &= " (" & Replace(Trim(dtPODtl.Rows(iLoop0).Item("ColorDescrDtl")), "'", "&#039;") & ")"
                '  If Trim(dtPODtl.Rows(intLoop).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Description:</b> " & Replace(Replace(Replace(dtPODtl.Rows(intLoop).Item("CustomerItemDescr"), "'", "&#039;"), Chr(10), ""), Chr(13), "<br />") & "<br />"
                strItemBody &= "<br /><br />"

                If dtPODtl.Rows(iLoop0).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtPODtl.Rows(iLoop0).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If Trim(dtPODtl.Rows(iLoop0).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("ProjectNameDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(iLoop0).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("POLevelDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(iLoop0).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Replace(Trim(dtPODtl.Rows(iLoop0).Item("POCategoryDescr")), "'", "&#039;") & "<br />"
                If dtPODtl.Rows(iLoop0).Item("POStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>PO is " & IIf(dtPODtl.Rows(iLoop0).Item("POStatus") = "65", "Closed", IIf(dtPODtl.Rows(iLoop0).Item("POStatus") = "50", "Cancelled", IIf(dtPODtl.Rows(iLoop0).Item("POStatus") = "70", "Approved", IIf(dtPODtl.Rows(iLoop0).Item("POStatus") = "20", "On Hold", "In-progress")))) & "</b></span><br />"
                End If
                If dtPODtl.Rows(iLoop0).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>Item is " & IIf(dtPODtl.Rows(iLoop0).Item("ItemStatus") = "65", "Closed", IIf(dtPODtl.Rows(iLoop0).Item("ItemStatus") = "50", "ItemStatus", IIf(dtPODtl.Rows(iLoop0).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                End If
                strItemBody &= "<br />"

                ' If Not IsDBNull(dtPODtl.Rows(intLoop).Item("EndDt")) Then strItemBody &= "<b>TnA End Date:</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("EndDt"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ExtendedDt")) Then
                    strItemBody &= "<span class=ErrorMessage>" _
                        & "<b>" & FrontObject.ConvertInt2String(dtPODtl.Rows(iLoop0).Item("NoOfExtension")) & " Extention:</b> " _
                        & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ExtendedDt"), intDtFormat, True, False) _
                        & "</span><br />"
                End If
                If Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ETD"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ShipTargetDt"), intDtFormat, True, False) & "<br />"
                If blnShowCommercialInfo And Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ConfirmDelDt")) Then
                    strItemBody &= "<span " & IIf(IsDBNull(dtPODtl.Rows(iLoop0).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
                End If
                If Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ExFactory"), intDtFormat, True, False) & "<br />"

                strToolTip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strToolTip = "title='header=[" & IIf(Trim(dtPODtl.Rows(iLoop0).Item("PONO")) = "", Trim(dtPODtl.Rows(iLoop0).Item("IIPONO")), Trim(dtPODtl.Rows(iLoop0).Item("PONO"))) _
                        & "&nbsp;-&nbsp;" _
                        & Replace(Trim(strItemRef), "'", "&#039;") _
                        & "<br />" _
                        & Replace(Trim(dtPODtl.Rows(iLoop0).Item("Activity")), "'", "&#039;") _
                        & "" & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                Response.Write("<tr " & strToolTip & ">")
                strValue = ""
                ' PO Status Icon
                Response.Write("<td align='left' valign='top' class='BorderBottom'>")
                If blnShowPO Then
                    strValue = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop0).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                    strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop0).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                    Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Check Box for PO No. 
                If Trim(strQRHdrID) <> "" Then
                    Response.Write("<td align='left' valign='top'  class='BorderBottom'>")
                    Response.Write("<input type='checkbox' name='chkPO_" & iCheckbox & "' id='chkPO_" & iCheckbox & "' " _
                        & " value='" & dtPODtl.Rows(iLoop0).Item("POID") & "' onclick='javascript:OnPOChecked(" & (iCheckbox) & ")' " _
                        & " style='visibility: " & IIf(dtPODtl.Rows(iLoop0).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) AndAlso blnShowPO, "none", "hidden") & "' />")
                    Response.Write("</td>")
                End If

                strBPOAnchor = "javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(iPOType > 50, "302015000", "301015000") & Chr(34) & ")"
                strPOIAnchor = "javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("POID") & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(iPOType > 50, "302015000", "301015000") & Chr(34) & ")"

                ' Buyer or Temporary PO No
                Response.Write("<td align='left' valign='top'  class='BorderRight BorderBottom'>")
                If blnShowPO Then
                    If Trim(strQRHdrID) = "" And dtPODtl.Rows(iLoop0).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) Then
                        Response.Write(strSaveHdrParam)
                    Else : Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                    End If
                    Response.Write(IIf(Trim(dtPODtl.Rows(iLoop0).Item("PONO")) = "", Trim(dtPODtl.Rows(iLoop0).Item("IIPONO")), Trim(dtPODtl.Rows(iLoop0).Item("PONO"))) & " " & IIf(Trim(strQRHdrID) = "", "</a>", "") & "")
                End If
                Response.Write("<input type='hidden' name='hdPORowID_" & iCheckbox & "' id='hdPORowID_" & iCheckbox & "' value='" & dtPODtl.Rows(iLoop0).Item("POID") & "' />")
                Response.Write("<input type='hidden' name='hdActivityID_" & iCheckbox & "' id='hdActivityID_" & iCheckbox & "' value='" & dtPODtl.Rows(iLoop0).Item("ActivityID") & "' />")
                Response.Write("<input type='hidden' name='hdPOItemRowID_" & iCheckbox & "' id='hdPOItemRowID_" & iCheckbox & "' value='" & dtPODtl.Rows(iLoop0).Item("PODtlRowID") & "' />")
                Response.Write("<input type='hidden' name='hdMaterialID_" & iCheckbox & "' id='hdMaterialID_" & iCheckbox & "' value='" & dtPODtl.Rows(iLoop0).Item("MaterialID") & "' />")
                Response.Write("<input type='hidden' name='hdMaterialAddOnInfo_" & iCheckbox & "' id='hdMaterialAddOnInfo_" & iCheckbox & "' value='" & dtPODtl.Rows(iLoop0).Item("MaterialAddOnInfo") & "' />")
                Response.Write("&nbsp;</td>")

                If Trim(strQRHdrID) = "" Then
                    Response.Write("<td class='BorderRight BorderBottom' align='left' valign='top'>")
                    If blnShowPO Then
                        If dtPODtl.Rows(iLoop0).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) Then
                            Response.Write(strSaveHdrParam)
                        Else : Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        End If
                        Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("Activity")))
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If blnShowPO Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("Vendor")))
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If blnShowPO Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("Customer")))
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If blnShowPO Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("MR")))
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If blnShowPO Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("QR")))
                    End If
                    Response.Write("</a>&nbsp;</td>")
                End If

                ' Inspector
                strVal = ""
                If Not IsNothing(dtQRHdr) AndAlso dtQRHdr.Rows.Count > 0 Then strVal = Trim(dtQRHdr.Rows(0).Item("InspectorID"))
                strVal2 = Trim(dtPODtl.Rows(iLoop0).Item("InspectorID"))

                If Trim(strVal) <> "" AndAlso Trim(strVal2) <> "" AndAlso Trim(strVal2) <> Trim(strVal) Then
                    strVal = "ErrorMessage Bold"
                Else : strVal = "questions"
                End If
                Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                If blnShowPOItem Then
                    Response.Write("<a class='" & Trim(strVal) & "' href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("PODtlRowID") & Chr(34) & ", " & Chr(34) & IIf(iPOType > 50, "302016000", "301016000") & Chr(34) & ")'>")
                    Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("Inspector")))
                    Response.Write("</a>")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Hot Status
                Response.Write("<td class='BorderBottom' align='left' valign='top'>")
                If blnShowPOItem Then
                    Response.Write("<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~19") & "' src='" & POFxn.GetPOItemVisibilityIcon(Val(dtPODtl.Rows(iLoop0).Item("HotStatus"))) & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Item Status Icon
                Response.Write("<td class='BorderBottom' align='left' valign='top'>")
                If blnShowPOItem Then
                    strValue = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop0).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                    strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(iLoop0).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                    Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                    Response.Write("</a>")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Check Box for Customer Item No. 
                If Trim(strQRHdrID) <> "" Then
                    Response.Write("<td align='left' valign='top' class='BorderBottom'>")
                    If blnShowPOItem Then
                        strVal = IIf(dtPODtl.Rows(iLoop0).Item("POStatus") <> IIf(IsPOApprovalEnabled, 70, 0) Or Val(dtPODtl.Rows(iLoop0).Item("POItemStatus")) <> 0, "hidden", "none")
                        Response.Write("<input type='checkbox' name='chkPOItem_" & iCheckbox & "' id='chkPOItem_" & iCheckbox & "' style='visibility: " & strVal & "' onclick='javascript:OnPOItemChecked(" & (iCheckbox) & ")'  />")
                        Response.Write("</a>")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                End If

                ' Customer Item Ref Or Set No And Color
                Response.Write("<td class='BorderRight BorderBottom' align='left' valign='top'>")
                If blnShowPOItem Then
                    If Trim(strQRHdrID) = "" AndAlso dtPODtl.Rows(iLoop0).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) AndAlso Val(dtPODtl.Rows(iLoop0).Item("POItemStatus")) = 0 Then
                        Response.Write(strSaveItemParam)
                    Else : Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                    End If
                    Response.Write(strItemRef & "</a>")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                If intInspectionMode > 3 Then
                    If Trim(strQRHdrID) <> "" Then
                        strVal = IIf(dtPODtl.Rows(iLoop0).Item("POStatus") <> IIf(IsPOApprovalEnabled, 70, 0) Or Val(dtPODtl.Rows(iLoop0).Item("POItemStatus")) <> 0, "hidden", "none")
                        Response.Write("<td align='left' valign='top'  class='BorderBottom'>")
                        Response.Write("<input type='checkbox' name='chkMaterial_" & iCheckbox & "' id='chkMaterial_" & iCheckbox & "' value='1' style='visibility: " & strVal & "'  />")
                        Response.Write("</td>")
                    End If

                    Response.Write("<td class='BorderRight BorderBottom' align='left' valign='top'>")
                    If Trim(strQRHdrID) = "" AndAlso dtPODtl.Rows(iLoop0).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) AndAlso Val(dtPODtl.Rows(iLoop0).Item("POItemStatus")) = 0 Then
                        Response.Write(strSaveMaterialParam)
                    Else : Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                    End If
                    Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("MaterialDescr")) & IIf(Trim(dtPODtl.Rows(iLoop0).Item("MaterialAddOnInfo")) <> "", ", " & Trim(dtPODtl.Rows(iLoop0).Item("MaterialAddOnInfo")), ""))
                    Response.Write("</a></td>")
                End If

                ' Item Descr
                Response.Write("<td class='BorderRight BorderBottom questext2' align='left' valign='top'>")
                Response.Write(Replace(Trim(dtPODtl.Rows(iLoop0).Item("ItemBriefDescr")), "'", "&#39;") & "&nbsp;</td>")

                ' Order Qty
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign='top'>")
                If intInspectionMode > 3 Then Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("ItemID") & Chr(34) & ")'>")
                Response.Write(Format(dtPODtl.Rows(iLoop0).Item("OrderQty"), "##,##0") & "&nbsp;")
                Response.Write("</a>")
                Response.Write("</td>")

                ' Inspected-T-D
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign='top'>" & Format(dtPODtl.Rows(iLoop0).Item("InspectedTD"), "##,##0") & "&nbsp;</td>")

                ' Balance = Order Qty - Inspected-T-D
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign='top'>" & Format(dtPODtl.Rows(iLoop0).Item("OrderQty") - dtPODtl.Rows(iLoop0).Item("InspectedTD"), "##,##0") & "&nbsp;</td>")

                ' PO Date
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom '>")
                Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                If Not IsDBNull(dtPODtl.Rows(iLoop0).Item("BuyerPODt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("BuyerPODt"), intDtFormat, True, False))
                ElseIf Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ReciptDate")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ReciptDate"), intDtFormat, True, False))
                Else
                    Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Activity Plan Date
                strVal = ""
                If Not IsNothing(dtQRHdr) AndAlso dtQRHdr.Rows.Count > 0 Then strVal = CommonFxn.DateCheck.DateToString(dtQRHdr.Rows(0).Item("InspectionDt"), intDtFormat)
                strVal2 = CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("PlanDt"), intDtFormat)

                If Trim(strVal) <> "" AndAlso Trim(strVal2) <> "" AndAlso CommonFxn.DateCheck.GetStringDatesDifference(strVal, strVal2, intDtFormat) < 0 Then
                    strVal = "ErrorMessage"
                Else : strVal = "questions"
                End If
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom '>")
                Response.Write("<a class='" & strVal & "' href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("PODtlRowID") & Chr(34) & ", " & Chr(34) & IIf(iPOType > 50, "302016000", "301016000") & Chr(34) & ")'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("PlanDt"), intDtFormat, True, False))
                Response.Write("</a>&nbsp;</td>")

                ' Activity Target Date
                strVal = ""
                If Not IsNothing(dtQRHdr) AndAlso dtQRHdr.Rows.Count > 0 Then strVal = CommonFxn.DateCheck.DateToString(dtQRHdr.Rows(0).Item("InspectionDt"), intDtFormat)
                strVal2 = CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("EstimatedDt"), intDtFormat)

                If Trim(strVal) <> "" AndAlso Trim(strVal2) <> "" AndAlso CommonFxn.DateCheck.GetStringDatesDifference(strVal, strVal2, intDtFormat) < 0 Then
                    strVal = "ErrorMessage"
                Else : strVal = "questions"
                End If
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom '>")
                Response.Write("<a class='" & strVal & "' href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(iLoop0).Item("PODtlRowID") & Chr(34) & ", " & Chr(34) & IIf(iPOType > 50, "302016000", "301016000") & Chr(34) & ")'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("EstimatedDt"), intDtFormat, True, False))
                Response.Write("</a>&nbsp;</td>")

                ' Ex-Factory
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom '>")
                Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                If Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ExFactory")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ExFactory"), intDtFormat, True, False))
                ElseIf Not IsDBNull(dtPODtl.Rows(iLoop0).Item("ConfirmDelDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("ConfirmDelDt"), intDtFormat, True, False))
                ElseIf Not IsDBNull(dtPODtl.Rows(iLoop0).Item("DeliveryDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop0).Item("DeliveryDt"), intDtFormat, True, False))
                Else
                    Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Ship Via
                Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                Response.Write(Trim(dtPODtl.Rows(iLoop0).Item("ShipModeDescr")))
                Response.Write("</a>&nbsp;</td>")

                Response.Write("</tr>")

                strLastPOID = Trim(dtPODtl.Rows(iLoop0).Item("POID"))
                strLastActivity = Trim(dtPODtl.Rows(iLoop0).Item("ActivityID"))
                strLastPOItemDtl = Trim(dtPODtl.Rows(iLoop0).Item("PODtlRowID"))
                iCheckbox += 1
            Next
            iLoop0 = IIf(intInspectionMode > 3, IIf(strQRHdrID <> "", 2, 1), 0)
            iLoop0 += IIf(strQRHdrID <> "", 17, 20)
            Response.Write("<tr><td colspan='" & iLoop0 & "' class='silver BorderPageBottom'>")
            Response.Write(" <input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub

        Private Function FillDetailV1(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strValue, strValue1 As String
            '------------Load PO Item details------------------------
            strQry = " SELECT DISTINCT ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(POHdr.POType,'') as POType, ISNULL(POHdr.IIPONo,'') As IIPONo, ISNULL(POHdr.pRowID,'') As POID, " & _
                " POHdr.OrderType, POHdr.Status POStatus, POItemHdr.Status As ItemStatus, " & _
                " POItemStatus = dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), POItemHdr.HotStatus, " & _
                " ISNULL(genPOLvl.MainDescr,'') As POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr,  " & _
                " POHdr.ReciptDate, POHdr.BuyerPODt, POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt) As ShipTargetDt, " & _
                " POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " ISNULL((SELECT Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   WHERE DlyExtn.POItemHdrID = POItemHdr.pRowID),0) As NoOfExtension, " & _
                " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) As LatestDelDt, " & _
                " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) As ETD, POTnA.EstimatedDt, POTnA.PlanDt, " & _
                " " & _
                " ISNULL(POItemHdr.ItemID,'') As SetItemID, POItemHdr.ItemSet, ISNULL(HdrItm.ItemNo,'') As SetNo, " & _
                " ISNULL(POItemHdr.pRowID,'') as POHdrRowID, ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, " & _
                " ISNULL(POItemHdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
                " ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef, ISNULL(gdShip.MainDescr,'') As ShipModeDescr, " & _
                " ISNULL(POItemDtl.pRowID,'') as PODtlRowID, ISNULL(POItemDtl.ItemID,'') as ItemID, POItemDtl.OrderQty, ISNULL(DtlItm.ItemNo,'') As ItemNo, " & _
                " ISNULL(DtlItm.ItemBriefDescr,'') As ItemBriefDescr, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, POHdr.CustomerID, " & _
                " ISNULL(Ven.DisplayName,'') as Vendor, POHdr.VendorID, " & _
                " ISNULL(Team.TeamDescr,'') as Team, POHdr.TeamID, " & _
                " ISNULL(Co.DisplayName,'') as CompanyName, ISNULL(POHdr.CompanyID,'') As CompanyID, " & _
                " ISNULL(shMR.UserName,'') as MR, POHdr.MRTeam, " & _
                " ISNULL(shQR.UserName,'') as QR , POHdr.QRID, " & _
                " ISNULL(sdQR.UserName,'') as Inspector, ISNULL(POTnA.SubTeamMemberID,'') As InspectorID, " & _
                " ISNULL(POItemHdr.ColorID,'') As HdrColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(POItemDtl.ColorID,'') As DtlColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(gActivity.MainDescr,'') As Activity , POTnA.ActivityID," & _
                " ISNULL(GenDtlItm2.MainDescr,'') As ProductCategory, " & _
                " ISNULL(GenDtlItm1.MainDescr,'') As ProductSubCategory, " & _
                " ISNULL(GenDtlItm.MainDescr,'') As Product, " & _
                " ISNULL((SELECT Sum(Case " & _
                "                 When AnyQRHdr.Status in ('00','10','30') Then AnyQRPO.OrderQty " & _
                "                 When AnyQRHdr.Status in ('40','45','50') Then AnyQRItem.AcceptedQty " & _
                "                 Else AnyQRItem.AvailableQty " & _
                "           End) " & _
                " 	    From QRPOItemDtl AnyQRItem " & _
                " 	    INNER JOIN QRFeedbackHdr AnyQRHdr on AnyQRHdr.pRowID = AnyQRItem.QRHdrID " & _
                "         	    And AnyQRHdr.ActivityID = POTnA.ActivityID " & _
                "         	    And AnyQRHdr.Status in ('00','10','30','40','45','50') " & _
                " 	    INNER JOIN POItemDtl AnyQRPO on AnyQRPO.pRowID = AnyQRItem.POItemDtlRowID " & _
                " 	    WHERE AnyQRItem.POItemDtlRowID = POItemDtl.pRowID),0) As InspectedTD " & _
                " FROM POTnA " & _
                "       INNER JOIN GenMst gActivity On gActivity.GenID = '045' And gActivity.LocID='SYS' AND gActivity.pGenRowID = POTnA.ActivityID " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                "       INNER JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                "       INNER JOIN AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                "       INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " LEFT JOIN GenMst GenDtlItm On GenDtlItm.pGenRowID= DtlItm.ProdID " & _
                " LEFT JOIN GenMst GenDtlItm1 On GenDtlItm1.pGenRowID = GenDtlItm.chrVal3 " & _
                " LEFT JOIN GenMst GenDtlItm2 On GenDtlItm2.pGenRowID = GenDtlItm1.chrVal1 " & _
                " LEFT JOIN ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID " & _
                " LEFT JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " LEFT JOIN AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " LEFT JOIN UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                " LEFT JOIN SubTeamHeader shMR on shMR.pRowID = POHdr.MRTeam " & _
                " LEFT JOIN SubTeamHeader shQR on shQR.pRowID = POHdr.QRID " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = POTna.SubTeamMemberID " & _
                " LEFT JOIN SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " LEFT JOIN SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " LEFT JOIN GenMst gdShip on gdShip.GenID = '175' And gdShip.pGenRowID = POItemHdr.ShipModeID " & _
                " LEFT JOIN GenMst gdLoad On gdLoad.pGenRowID = POItemHdr.PortofLoadingID " & _
                " LEFT JOIN GenMst gdDisc On gdDisc.pGenRowID = POItemHdr.PortofDischargeID " & _
                " LEFT JOIN GenMst On GenMst.pGenRowID = POItemHdr.ColorID And GenMst.GenID = '010' " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " LEFT JOIN GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " LEFT JOIN GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " LEFT JOIN GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                " LEFT JOIN GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                " LEFT JOIN GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                " LEFT JOIN GenMst genPOLvl On genPOLvl.pGenRowID = POHdr.POLevelID " & _
                " LEFT JOIN GenMst GenPrjName On GenPrjName.pGenRowID = POHdr.ProjectName " & _
                " LEFT JOIN GenMst GenPOCatg On GenPOCatg.pGenRowID = POHdr.POCatgID " & _
                " LEFT JOIN UserMaster um On um.pUserID = POHdr.recUser " & _
                " WHERE POTnA.ActualDt is null " & _
                "   AND Convert(int,POHdr.Status) in (0,20,70) And POItemHdr.Status <= 20 "

            If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2"
            If Trim(strProcRange) <> "" Then strQry &= " And POItemDtl.pRowID+'|'+gActivity.pGenRowID in (" & strProcRange & ") "

            If Trim(strQRHdrID) <> "" Then
                strQry &= " And POHdr.CustomerID = '" & Trim(dtQRHdr.Rows(0).Item("CustomerID")) & "' " & _
                    "       And POHdr.VendorID = '" & Trim(dtQRHdr.Rows(0).Item("VendorID")) & "' " & _
                    "       And Convert(int, POHdr.POType) " & IIf(Val(dtQRHdr.Rows(0).Item("POType")) < 20, "<20", " = " & Val(dtQRHdr.Rows(0).Item("POType"))) & " " & _
                    "       And POHdr.QRID = '" & Trim(dtQRHdr.Rows(0).Item("QRID")) & "' " & _
                    "       And gActivity.pGenRowID = '" & Trim(dtQRHdr.Rows(0).Item("ActivityID")) & "' " & _
                    "       And POItemDtl.pRowID not in (SELECT thisQR.POItemDtlRowID " & _
                    "               From QRPOItemDtl thisQR " & _
                    "               WHERE thisQR.QRHdrID = '" & dtQRHdr.Rows(0).Item("pRowID") & "' " & _
                    "               And thisQR.POItemDtlRowID = POItemDtl.pRowID) "
                If intInspectionMode = 1 AndAlso Trim(dtQRHdr.Rows(0).Item("POID")) <> "" Then
                    strQry &= " And POHdr.pRowID = '" & Trim(dtQRHdr.Rows(0).Item("POID")) & "' "
                    'ElseIf (intInspectionMode = 2 OrElse intInspectionMode = 3) AndAlso Trim(dtQRHdr.Rows(0).Item("ItemID")) <> "" Then
                    '    strQry &= " And POItemDtl.ItemID = '" & Trim(dtQRHdr.Rows(0).Item("ItemID")) & "' "
                    '    If intInspectionMode = 2 Then strQry &= " And ISNULL(POItemDtl.ColorID,'') = '" & Trim(dtQRHdr.Rows(0).Item("ColorID")) & "' "
                End If
            Else
                strQry &= " And POHdr.QRID in (SELECT sd.SubTeamHdrID From SubTeamDtl sd " & _
                    " WHERE sd.SubTeamHdrID = POHdr.QRID And sd.UserID = '" & Trim(CommonFxn.User.ID) & "' ) "
            End If

            If Trim(strPOItemDtlRowID) <> "" Then
                strQry &= " And POHdr.pRowID in (SELECT Hdr1.POID From POItemHdr Hdr1 " & _
                    "       INNER JOIN POItemDtl Dtl1 on Dtl1.POItemHdrID = Hdr1.pRowID " & _
                    "       WHERE Hdr1.POID = POHdr.pRowID " & _
                    "           And Dtl1.pRowID = '" & Trim(strPOItemDtlRowID) & "' ) "
                If Trim(strActivityID) <> "" Then strQry &= " And gActivity.pGenRowID = '" & strActivityID & "' "
            End If
            ' ''--------------------------------------------------------

            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( POHdr.BuyerPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.IIPONo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(FrontObject.removeZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                    " Or DtlItm.ItemNo like '%" & Replace(FrontObject.removeZeros(Trim(txtSearch.Value), 2), "'", "''") & "%' " & _
                    " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "' " & _
                    " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POItemHdr.UPCNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(gActivity.MainDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(shMR.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " ) "
            End If

            ' == Advance Search ============================================================================
            ' -- PO Types --------------------------------------------
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) = 1 Then
                    strQry &= " And Convert(int, POHdr.POType) <= 1 "
                Else
                    strQry &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If
            strValue = ""
            If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("SOTypes"))
            If Trim(strValue) <> "" And Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= ", "
            If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("POTypes"))
            If Trim(strValue) <> "" Then strQry &= " And Convert(int, POHdr.POType) in (" & Trim(strValue) & ") "
            ' -- End - PO Types --------------------------------------

            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                    strQry &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 18
                    If Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "POItemHdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "POItemHdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "POItemHdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "POItemHdr.DeliveryDt"
                    End If
                    strQry &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 30, 31, 32, 33, 50, 51, 52, 53 ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                    strValue = IIf(Val(arrParamString(24)) < 50, "EstimatedDt", "ActualDt")
                    If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000001') = 1 "
                    ElseIf InStr("--32--52--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000002') = 2 "
                    ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000003') = 3 "
                    Else
                        strValue1 = ""
                    End If

                    strQry &= " And POItemHdr.pRowID in (SELECT POItemDtl.POItemHdrID From POItemDtl " & _
                        "   INNER JOIN POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "       And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case 8      'Target Date
                    strQry &= " And POTnA.EstimatedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, POTnA.EstimatedDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Activity --------------------------------------------
            If Trim(arrParamString(25)) <> "" And Trim(arrParamString(25)) <> "0" Then strQry &= " And POTnA.ActivityID = '" & arrParamString(25) & "' "
            ' -- End Activity ----------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(26))
                Case 30, 31, 32, 33, 50, 51, 52         ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                    If InStr("--31--51--", Val(arrParamString(26))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000001') = 1 "
                    ElseIf InStr("--32--52--", Val(arrParamString(26))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000002') = 2 "
                    ElseIf InStr("--33--53--", Val(arrParamString(26))) > 0 Then
                        strValue1 = " And [dbo].[GetActivityGroupID]('SYS0000003') = 3 "
                    Else
                        strValue1 = ""
                    End If

                    strQry &= " And POItemHdr.pRowID in (SELECT POItemDtl.POItemHdrID From POItemDtl " & _
                        "   INNER JOIN POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "       And POTnA.ActualDt is " & IIf(Val(arrParamString(26)) < 50, " not ", "") & " null " & _
                        "       " & strValue1 & " " & _
                        "   ) "

                Case 78        ' 78 - Intial Consolidation not done
                    strQry &= " And POItemHdr.pRowID not in (SELECT vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "                   WHERE vslItm.POItemHdrRowID = POItemHdr.pRowID) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(27)) > 0 Then strQry &= " And POHdr.OrderType = " & (Val(arrParamString(27)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(29)) <> "" Then strQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(29)) & "' "
            ' -- End - PO Level --------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 12             ' 12 - Customer
                        strQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " ) "

                    Case 13             ' 13 - Vendor
                        strQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 14             ' 14 - Team
                        strQry &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(shMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 21             ' 21 - Item
                        strQry &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or DtlItm.ItemBriefDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.pRowID in (SELECT POItemDtl.POItemHdrID From POItemDtl " & _
                            "           INNER JOIN ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           INNER JOIN GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           INNER JOIN GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           INNER JOIN GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "           ) " & _
                            "   ) "
                    Case 22             ' 22 - Voyage
                        strQry &= " And ( POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case Else           ' ALL
                        strQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(shMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(shQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or DtlItm.ItemBriefDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                            " Or POItemHdr.pRowID in (SELECT POItemDtl.POItemHdrID From POItemDtl " & _
                            "           INNER JOIN ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           INNER JOIN GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           INNER JOIN GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           INNER JOIN GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdP.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdSC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or gdC.MainDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "           ) " & _
                            " Or POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdLoad.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDisc.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            If Trim(strQRHdrID) = "" Then     ' Criteria from QR Nav
                ' Customer; Buyer; Department; Customer Country
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
                strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (SELECT aAddr.AssoID From AssoAddress aAddr " & _
                    " WHERE aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE## )")

                ' Vendor; Vendor Contact; Vendor Country
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
                strQry &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (SELECT aAddr.AssoID From AssoAddress aAddr " & _
                    " WHERE aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

                ' MR; QR;
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(91)))
                strQry &= FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(92)))
            End If

            ' Product Category
            strQry &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(88)), "DtlItm.ProdID IN (SELECT gdProd.pGenRowID FROM GenMst gdProd " & _
                " INNER JOIN GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " WHERE gdProd.pGenRowID = DtlItm.ProdID ##WHERE## )")

            ' Product
            strQry &= FrontObject.GetMultiSelectionHelp("DtlItm.ProdID", Trim(arrParamString(89)))

            ' Team; LR; QPA
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(90)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(93)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(94)))

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(95)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(96)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(97)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(98)))
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(99)))

            ' Ship Via
            strQry &= FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID ", Trim(arrParamString(100)))
            strQry &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(101)))
            strQry &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(102)))

            ' Project Name
            strQry &= FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(103)))
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            strQry = " SELECT v.CustomerID, v.Customer, v.VendorID, v.Vendor, v.CompanyID, v.CompanyName, " & _
                " v.TeamID, v.Team, v.MRTeam, v.MR, v.QRID, v.QR, v.ActivityID, v.Activity, " & _
                " v.POID, v.PONO, v.BuyerPODt, v.IIPONo, v.ReciptDate, v.HotStatus, v.POStatus, " & _
                " v.ShipModeDescr, v.POLevelDescr, v.ProjectNameDescr, v.POCategoryDescr, v.POType, v.OrderType, " & _
                " v.Inspector,v.PlanDt, v.InspectorID, v.POHdrRowID, v.PODtlRowID, v.ItemStatus, v.POItemStatus, " & _
                " v.SetItemID, v.ItemID, v.ItemSet, v.SetNo, v.ItemNo, v.ProductCategory, v.ProductSubCategory, v.Product, " & _
                " v.CustomerItemRef, v.CustomerItemRef2, v.VendorItemRef, v.ColorDescr, v.ColorDescrDtl, " & _
                " v.DeliveryDt, v.ConfirmDelDt, v.ShipTargetDt, v.ExFactory, v.ExtendedDt, v.NoOfExtension, v.LatestDelDt, v.ETD, v.EstimatedDt, " & _
                " v.OrderQty, v.InspectedTD " & _
                " FROM (" & strQry & ") v " & _
                " WHERE v.InspectedTD < v.OrderQty " & _
                " ORDER BY v.POID, v.ActivityID, v.POHdrRowID, v.PODtlRowID "
            DataSet = CommonFxn.GetData(strQry)
            FillDetailV1 = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function

        Protected Sub FillGridV1()
            Dim intLoop, intI, intPOType, iCheckbox As Integer
            Dim strLastPOID, strLastActivity, strToolTip, strItemBody, strItemRef As String
            Dim strSaveHdrParam, strSaveItemParam, strBPOAnchor, strPOIAnchor, strVal, strVal2 As String
            Dim dr() As DataRow
            Dim blnShowCommercialInfo As Boolean

            strLastPOID = "" : strLastActivity = "" : strToolTip = ""
            strSaveHdrParam = "" : strSaveItemParam = ""

            If IsNothing(dtPODtl) Then Exit Sub

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td colspan='" & IIf(Trim(strQRHdrID) <> "", 3, 2) & "' valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & IIf(Trim(strQRHdrID) <> "", "540", "525")), " ", "<br/>", 1, 1) & "</td>") ' IIf(Trim(strQRHdrID) <> "", "SELECT <br />", "") & "PO No." & "</td>")

            If Trim(strQRHdrID) = "" Then
                Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~524"), " ", "<br/>") & "</td>") 'SELECT<br />Activity
                Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~531") & "</td>") 'Vendor
                Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~30") & "</td>") 'Customer
                Response.Write("<td nowrap valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~01"), " ", "<br/>") & "</td>") 'MR
                Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~527"), " ", "<br/>") & "</td>") 'SELECT<br />QR
            End If
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~533") & "</td>") ' Inspector
            Response.Write("<td colspan='" & IIf(Trim(strQRHdrID) <> "", 4, 3) & "' valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~51") & "</td>") 'Item<br/>Reference
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~120"), " ", "<br/>") & "</td>") 'Item<br/>Descr
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~206"), " ", "<br/>") & "</td>") 'Order <br/> Quantity
            Response.Write("<td nowrap valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~528"), " ", "<br/>", 1, 1) & "</td>") 'Inspected<br />Till Date
            Response.Write("<td nowrap valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~537"), " ", "<br/>", 1, 1) & "</td>") 'Balance<br />To Inspect
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~530"), " ", "<br/>") & "</td>") 'PO<br />Date
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~538"), " ", "<br/>") & "</td>") 'Plan<br />Date
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~111"), " ", "<br/>") & "</td>") 'Target<br />Date
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, strCaptionConfigPrefix.Remove(0, 3) & "24") & "</td>") ' & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24"))     strCaptionConfigPrefix = "76~21~"
            Response.Write("<td valign='middle' align='center' class='silver questext2 Bold BorderRightWhite BorderBottomWhite'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~113"), " ", "<br/>") & "</td>") 'Ship<BR>Via
            Response.Write("</tr>")

            Dim intStartRow As Integer
            Dim strValue, strValue2 As String
            intStartRow = (intSelectedPage * intPageSize) : iCheckbox = 0

            For intLoop = intStartRow To dtPODtl.Rows.Count - 1
                If (intLoop >= ((intSelectedPage + 1) * intPageSize)) _
                    AndAlso (Trim(dtPODtl.Rows(intLoop).Item("POID")) <> Trim(strLastPOID) OrElse Trim(dtPODtl.Rows(intLoop).Item("ActivityID")) <> Trim(strLastActivity)) Then Exit For
                intPOType = Val(dtPODtl.Rows(intLoop).Item("POType"))
                strCaptionConfigPrefix = "76~" & IIf(intPOType < 50, "21", "31") & "~"
                blnShowCommercialInfo = CommonFxn.GetOption(IIf(intPOType > 50, "302015", "301015") & "011") _
                    Or Not CommonFxn.GetOption(IIf(intPOType > 50, "302015", "301015") & "044")

                strSaveHdrParam = "" : strSaveItemParam = ""
                If Trim(strQRHdrID) = "" AndAlso (strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") OrElse strLastActivity <> dtPODtl.Rows(intLoop).Item("ActivityID")) Then
                    dr = dtPODtl.Select("POID = '" & dtPODtl.Rows(intLoop).Item("POID") & "' And ActivityID = '" & dtPODtl.Rows(intLoop).Item("ActivityID") & "' And POItemStatus = 0 ")
                    strVal = ""
                    For intI = 0 To dr.Length - 1
                        strVal &= IIf(Trim(strVal) = "", "", "|") & dr(intI).Item("PODtlRowID")
                    Next

                    strSaveHdrParam = "<a class='AncHomePage' href='javascript:OnPOItemAnchorClick(" _
                        & Chr(34) & dtPODtl.Rows(intLoop).Item("VendorID") _
                        & "!~|" & dtPODtl.Rows(intLoop).Item("CustomerID") _
                        & "!~|" & dtPODtl.Rows(intLoop).Item("QRID") _
                        & "!~|" & dtPODtl.Rows(intLoop).Item("ActivityId") _
                        & "!~|" & CommonFxn.DateCheck.DateToString(IIf(blnCurrentDt, Now(), dtPODtl.Rows(intLoop).Item("EstimatedDt")), 0) _
                        & "!~|" & dtPODtl.Rows(intLoop).Item("POType") _
                        & "!~|" & dtPODtl.Rows(intLoop).Item("CompanyID") _
                        & "!~|" & strVal _
                        & Chr(34) & ")'>"

                End If

                strSaveItemParam = "<a class='AncHomePage' href='javascript:OnPOItemAnchorClick(" _
                    & Chr(34) & dtPODtl.Rows(intLoop).Item("VendorID") _
                    & "!~|" & dtPODtl.Rows(intLoop).Item("CustomerID") _
                    & "!~|" & dtPODtl.Rows(intLoop).Item("QRID") _
                    & "!~|" & dtPODtl.Rows(intLoop).Item("ActivityID") _
                    & "!~|" & CommonFxn.DateCheck.DateToString(IIf(blnCurrentDt, Now(), dtPODtl.Rows(intLoop).Item("EstimatedDt")), 0) _
                    & "!~|" & dtPODtl.Rows(intLoop).Item("POType") _
                    & "!~|" & dtPODtl.Rows(intLoop).Item("CompanyID") _
                    & "!~|" & dtPODtl.Rows(intLoop).Item("PODtlRowID") _
                    & Chr(34) & ")'>"
                strItemRef = ""
                If intPOType < 50 Then
                    strItemRef &= Trim(dtPODtl.Rows(intLoop).Item("CustomerItemRef"))
                Else
                    strItemRef &= Trim(dtPODtl.Rows(intLoop).Item("VendorItemRef"))
                End If
                If Trim(strItemRef) <> "" Then
                    If Trim(dtPODtl.Rows(intLoop).Item("SetItemID")) <> "" Then
                        strItemRef &= FrontObject.removeZeros(dtPODtl.Rows(intLoop).Item("SetNo"), 2)
                    Else
                        strItemRef &= dtPODtl.Rows(intLoop).Item("ItemSet")
                    End If
                End If
                If Trim(strItemRef) = "" Then
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemRef = Trim(dtPODtl.Rows(intLoop).Item("ItemNo"))
                    Else
                        strItemRef = FrontObject.removeZeros(Trim(dtPODtl.Rows(intLoop).Item("ItemNo")), 2)
                    End If
                End If

                If Trim(dtPODtl.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemRef &= " (" & Replace(Trim(dtPODtl.Rows(intLoop).Item("ColorDescrDtl")), "'", "&#039;") & ")"
                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtPODtl.Rows(intLoop).Item("PONO")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("PONO")), "'", "&#039;") & "<br />"
                strItemBody &= "<b>PO No.:</b> " & FrontObject.removeZeros(Trim(dtPODtl.Rows(intLoop).Item("IIPONO")), 3) & "<br />"
                If intPOType < 50 And Trim(dtPODtl.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & ":</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                If intPOType < 10 Or intPOType > 40 And Trim(dtPODtl.Rows(intLoop).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & ":</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("CustomerItemRef2")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & ":</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("CustomerItemRef2")), "'", "&#039;") & "<br />"
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("ItemNo")), "'", "&#039;") & "<br />"
                Else
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtPODtl.Rows(intLoop).Item("ItemNo")), 2)), "'", "&#039;") & "<br />"
                End If
                strItemBody &= "<b>Product Category:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("ProductCategory")), "'", "&#039;")
                strItemBody &= "<b>Product Sub Category:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("ProductSubCategory")), "'", "&#039;")
                strItemBody &= "<b>Product:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("Product")), "'", "&#039;")
                If Trim(dtPODtl.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemBody &= " (" & Replace(Trim(dtPODtl.Rows(intLoop).Item("ColorDescrDtl")), "'", "&#039;") & ")"
                '  If Trim(dtPODtl.Rows(intLoop).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Description:</b> " & Replace(Replace(Replace(dtPODtl.Rows(intLoop).Item("CustomerItemDescr"), "'", "&#039;"), Chr(10), ""), Chr(13), "<br />") & "<br />"
                strItemBody &= "<br /><br />"

                If dtPODtl.Rows(intLoop).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtPODtl.Rows(intLoop).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("ProjectNameDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("POLevelDescr")), "'", "&#039;") & "<br />"
                If Trim(dtPODtl.Rows(intLoop).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Replace(Trim(dtPODtl.Rows(intLoop).Item("POCategoryDescr")), "'", "&#039;") & "<br />"
                If dtPODtl.Rows(intLoop).Item("POStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>PO is " & IIf(dtPODtl.Rows(intLoop).Item("POStatus") = "65", "Closed", IIf(dtPODtl.Rows(intLoop).Item("POStatus") = "50", "Cancelled", IIf(dtPODtl.Rows(intLoop).Item("POStatus") = "70", "Approved", IIf(dtPODtl.Rows(intLoop).Item("POStatus") = "20", "On Hold", "In-progress")))) & "</b></span><br />"
                End If
                If dtPODtl.Rows(intLoop).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>Item is " & IIf(dtPODtl.Rows(intLoop).Item("ItemStatus") = "65", "Closed", IIf(dtPODtl.Rows(intLoop).Item("ItemStatus") = "50", "ItemStatus", IIf(dtPODtl.Rows(intLoop).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                End If
                strItemBody &= "<br />"

                ' If Not IsDBNull(dtPODtl.Rows(intLoop).Item("EndDt")) Then strItemBody &= "<b>TnA End Date:</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("EndDt"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ExtendedDt")) Then
                    strItemBody &= "<span class=ErrorMessage>" _
                        & "<b>" & FrontObject.ConvertInt2String(dtPODtl.Rows(intLoop).Item("NoOfExtension")) & " Extention:</b> " _
                        & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ExtendedDt"), intDtFormat, True, False) _
                        & "</span><br />"
                End If
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ETD"), intDtFormat, True, False) & "<br />"
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ShipTargetDt"), intDtFormat, True, False) & "<br />"
                If blnShowCommercialInfo And Not IsDBNull(dtPODtl.Rows(intLoop).Item("ConfirmDelDt")) Then
                    strItemBody &= "<span " & IIf(IsDBNull(dtPODtl.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
                End If
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "<br />"

                strToolTip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strToolTip = "title='header=[" & IIf(Trim(dtPODtl.Rows(intLoop).Item("PONO")) = "", Trim(dtPODtl.Rows(intLoop).Item("IIPONO")), Trim(dtPODtl.Rows(intLoop).Item("PONO"))) _
                            & "&nbsp;-&nbsp;" _
                            & Replace(Trim(strItemRef), "'", "&#039;") _
                            & "<br />" _
                            & Replace(Trim(dtPODtl.Rows(intLoop).Item("Activity")), "'", "&#039;") _
                            & "" & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                Response.Write("<tr " & strToolTip & ">")
                strValue = ""
                ' PO Status Icon
                Response.Write("<td align='left' valign='top'  class='BorderBottom'>")
                If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") OrElse strLastActivity <> dtPODtl.Rows(intLoop).Item("ActivityID") Then
                    strValue = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                    strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                    Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Check Box for PO No. 
                If Trim(strQRHdrID) <> "" Then
                    Response.Write("<td align='left' valign='top'  class='BorderBottom'>")
                    Response.Write("<input type='checkbox' name='chkPO_" & iCheckbox & "' id='chkPO_" & iCheckbox & "' " _
                        & " value='" & dtPODtl.Rows(intLoop).Item("POID") & "' onclick='javascript:OnPOChecked(" & (iCheckbox) & ")' " _
                        & " style='visibility: " & IIf(dtPODtl.Rows(intLoop).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) And (strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Or strLastActivity <> dtPODtl.Rows(intLoop).Item("ActivityID")), "none", "hidden") & "' />")
                    Response.Write("</td>")
                End If

                strBPOAnchor = "javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(intPOType > 50, "302015000", "301015000") & Chr(34) & ")"
                strPOIAnchor = "javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOType > 50, "302015000", "301015000") & Chr(34) & ")"

                ' Buyer or Temporary PO No
                Response.Write("<td align='left' valign='top'  class='BorderRight BorderBottom'>")
                If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Or strLastActivity <> dtPODtl.Rows(intLoop).Item("ActivityID") Then
                    If Trim(strQRHdrID) = "" And dtPODtl.Rows(intLoop).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) Then
                        Response.Write(strSaveHdrParam)
                    Else : Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                    End If
                    Response.Write(IIf(Trim(dtPODtl.Rows(intLoop).Item("PONO")) = "", Trim(dtPODtl.Rows(intLoop).Item("IIPONO")), Trim(dtPODtl.Rows(intLoop).Item("PONO"))) & " " & IIf(Trim(strQRHdrID) = "", "</a>", "") & "")
                End If
                Response.Write("<input type='hidden' name='hdPORowID_" & iCheckbox & "' id='hdPORowID_" & iCheckbox & "' value='" & dtPODtl.Rows(intLoop).Item("POID") & "' />")
                Response.Write("<input type='hidden' name='hdActivityID_" & iCheckbox & "' id='hdActivityID_" & iCheckbox & "' value='" & dtPODtl.Rows(intLoop).Item("ActivityID") & "' />")
                Response.Write("<input type='hidden' name='hdPOItemRowID_" & iCheckbox & "' id='hdPOItemRowID_" & iCheckbox & "' value='" & dtPODtl.Rows(intLoop).Item("PODtlRowID") & "' />")
                Response.Write("&nbsp;</td>")

                If Trim(strQRHdrID) = "" Then
                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Or strLastActivity <> dtPODtl.Rows(intLoop).Item("ActivityID") Then
                        If dtPODtl.Rows(intLoop).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) Then
                            Response.Write(strSaveHdrParam)
                        Else : Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        End If
                        Response.Write(Trim(dtPODtl.Rows(intLoop).Item("Activity")))
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Or strLastActivity <> dtPODtl.Rows(intLoop).Item("ActivityID") Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(intLoop).Item("Vendor")))
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Or strLastActivity <> dtPODtl.Rows(intLoop).Item("ActivityID") Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(intLoop).Item("Customer")))
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Or strLastActivity <> dtPODtl.Rows(intLoop).Item("ActivityID") Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(intLoop).Item("MR")))
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                    If strLastPOID <> dtPODtl.Rows(intLoop).Item("POID") Or strLastActivity <> dtPODtl.Rows(intLoop).Item("ActivityID") Then
                        Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                        Response.Write(Trim(dtPODtl.Rows(intLoop).Item("QR")))
                    End If
                    Response.Write("</a>&nbsp;</td>")
                End If

                ' Inspector
                strVal = ""
                If Not IsNothing(dtQRHdr) AndAlso dtQRHdr.Rows.Count > 0 Then strVal = Trim(dtQRHdr.Rows(0).Item("InspectorID"))
                strVal2 = Trim(dtPODtl.Rows(intLoop).Item("InspectorID"))

                If Trim(strVal) <> "" And Trim(strVal2) <> "" And Trim(strVal2) <> Trim(strVal) Then
                    strVal = "ErrorMessage Bold"
                Else : strVal = "questions"
                End If
                Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                Response.Write("<a class='" & Trim(strVal) & "' href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("PODtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOType > 50, "302016000", "301016000") & Chr(34) & ")'>")
                Response.Write(Trim(dtPODtl.Rows(intLoop).Item("Inspector")))
                Response.Write("</a>&nbsp;</td>")

                ' Hot Status
                Response.Write("<td class='BorderBottom ' align='left' valign='top'>")
                Response.Write("<img alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~19") & "' src='" & POFxn.GetPOItemVisibilityIcon(Val(dtPODtl.Rows(intLoop).Item("HotStatus"))) & "' />")
                Response.Write("</td>")

                ' Item Status Icon
                Response.Write("<td class='BorderBottom ' align='left' valign='top'>")
                strValue = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(intLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                strValue2 = FrontObject.PurchaseOrderStatus(Val(dtPODtl.Rows(intLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")

                Response.Write("</td>")

                ' Check Box for Customer Item No. 
                If Trim(strQRHdrID) <> "" Then
                    strVal = IIf(dtPODtl.Rows(intLoop).Item("POStatus") <> IIf(IsPOApprovalEnabled, 70, 0) Or Val(dtPODtl.Rows(intLoop).Item("POItemStatus")) <> 0, "hidden", "none")
                    Response.Write("<td align='left' valign='top'  class='BorderBottom'>")
                    Response.Write("<input type='checkbox' name='chkPOItem_" & iCheckbox & "' id='chkPOItem_" & iCheckbox & "' value='" & dtPODtl.Rows(intLoop).Item("PODtlRowID") & "' " _
                        & " style='visibility: " & strVal & "' onclick='javascript:OnPOItemChecked(this)'  />")
                    Response.Write("</td>")
                End If

                ' Customer Item Ref Or Set No And Color
                Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                If Trim(strQRHdrID) = "" And dtPODtl.Rows(intLoop).Item("POStatus") = IIf(IsPOApprovalEnabled, 70, 0) And Val(dtPODtl.Rows(intLoop).Item("POItemStatus")) = 0 Then
                    Response.Write(strSaveItemParam)
                Else : Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                End If
                Response.Write(strItemRef & "</a>&nbsp;</td>")

                ' Item Descr
                Response.Write("<td class='BorderRight BorderBottom questext2' align='left' valign='top'>" & Replace(Trim(dtPODtl.Rows(intLoop).Item("ItemBriefDescr")), "'", "&#39;") & "&nbsp;</td>")

                ' Order Qty
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign='top'>" & Format(dtPODtl.Rows(intLoop).Item("OrderQty"), "##,##0") & "&nbsp;</td>")

                ' Inspected-T-D
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign='top'>" & Format(dtPODtl.Rows(intLoop).Item("InspectedTD"), "##,##0") & "&nbsp;</td>")

                ' Balance = Order Qty - Inspected-T-D
                Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign='top'>" & Format(dtPODtl.Rows(intLoop).Item("OrderQty") - dtPODtl.Rows(intLoop).Item("InspectedTD"), "##,##0") & "&nbsp;</td>")

                ' PO Date
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom '>")
                Response.Write("<a class='questions' href='" & strBPOAnchor & "'>")
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("BuyerPODt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("BuyerPODt"), intDtFormat, True, False))
                ElseIf Not IsDBNull(dtPODtl.Rows(intLoop).Item("ReciptDate")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ReciptDate"), intDtFormat, True, False))
                Else
                    Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Activity Plan Date
                strVal = ""
                If Not IsNothing(dtQRHdr) AndAlso dtQRHdr.Rows.Count > 0 Then strVal = CommonFxn.DateCheck.DateToString(dtQRHdr.Rows(0).Item("InspectionDt"), intDtFormat)
                strVal2 = CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("PlanDt"), intDtFormat)

                If Trim(strVal) <> "" And Trim(strVal2) <> "" And CommonFxn.DateCheck.GetStringDatesDifference(strVal, strVal2, intDtFormat) < 0 Then
                    strVal = "ErrorMessage"
                Else : strVal = "questions"
                End If
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom '>")
                Response.Write("<a class='" & strVal & "' href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("PODtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOType > 50, "302016000", "301016000") & Chr(34) & ")'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("PlanDt"), intDtFormat, True, False))
                Response.Write("</a>&nbsp;</td>")

                ' Activity Target Date
                strVal = ""
                If Not IsNothing(dtQRHdr) AndAlso dtQRHdr.Rows.Count > 0 Then strVal = CommonFxn.DateCheck.DateToString(dtQRHdr.Rows(0).Item("InspectionDt"), intDtFormat)
                strVal2 = CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("EstimatedDt"), intDtFormat)

                If Trim(strVal) <> "" And Trim(strVal2) <> "" And CommonFxn.DateCheck.GetStringDatesDifference(strVal, strVal2, intDtFormat) < 0 Then
                    strVal = "ErrorMessage"
                Else : strVal = "questions"
                End If
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom '>")
                Response.Write("<a class='" & strVal & "' href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtPODtl.Rows(intLoop).Item("PODtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOType > 50, "302016000", "301016000") & Chr(34) & ")'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("EstimatedDt"), intDtFormat, True, False))
                Response.Write("</a>&nbsp;</td>")

                ' Ex-Factory
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderBottom '>")
                Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                If Not IsDBNull(dtPODtl.Rows(intLoop).Item("ExFactory")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False))
                ElseIf Not IsDBNull(dtPODtl.Rows(intLoop).Item("ConfirmDelDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, False))
                ElseIf Not IsDBNull(dtPODtl.Rows(intLoop).Item("DeliveryDt")) Then
                    Response.Write(CommonFxn.DateCheck.DateToString(dtPODtl.Rows(intLoop).Item("DeliveryDt"), intDtFormat, True, False))
                Else
                    Response.Write("- N A -")
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Ship Via
                Response.Write("<td class='BorderRight BorderBottom ' align='left' valign='top'>")
                Response.Write("<a class='questions' href='" & strPOIAnchor & "'>")
                Response.Write(Trim(dtPODtl.Rows(intLoop).Item("ShipModeDescr")))
                Response.Write("</a>&nbsp;</td>")

                Response.Write("</tr>")

                strLastPOID = dtPODtl.Rows(intLoop).Item("POID")
                strLastActivity = dtPODtl.Rows(intLoop).Item("ActivityID")
                iCheckbox += 1
            Next
            Response.Write("<tr><td colspan='" & IIf(strQRHdrID <> "", "16", "19") & "' class='silver BorderPageBottom'>")
            Response.Write(" <input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub

#End Region

#Region " Save Information "
        Protected Sub btnSaveData_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSaveData.ServerClick
            If Trim(hdSaveValue.Value) = "" Then Exit Sub

            If Trim(strQRHdrID) = "" Then
                AddQualityReport(hdSaveValue.Value)
                Exit Sub
            End If

            If IsNothing(dtQRHdr) Then Exit Sub
            If dtQRHdr.Rows.Count < 1 Then Exit Sub

            ' Insert QR PO Item Details
            If Not POFxn.AddQRItemDetails(strQRHdrID, hdSaveValue.Value, Trim(dtQRHdr.Rows(0).Item("CustomerID")), Trim(dtQRHdr.Rows(0).Item("VendorID")), intInspectionMode, intProductPicture) Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~549")) ' Could not insert PO Items!!
                Exit Sub
            End If
            dtPODtl = FillDetail()
            blnRefresh = True
        End Sub
        Private Sub AddQualityReport(ByVal strAddQRParam As String)
            Dim iLoop, i, iCriticalAllowed, iAQLFormula, iDefectListType, iQRParamFormat As Integer
            Dim sQry, sValue, sPOItemDtlID, sActivityID, sInspectorID, sVendorAddressID, sInspectionLevel, sQLMajor, sQLMinor, sPOQAStatus As String
            Dim arrPOItemDtlID(), arrTemp() As String
            Dim dr() As DataRow

            If Trim(strQRHdrID) <> "" Or Trim(strAddQRParam) = "" Then Exit Sub

            arrTemp = Split(strAddQRParam, "!~|")
            If arrTemp.Length < 8 Then ReDim Preserve arrTemp(7)

            ' -- Load Default Values ---------------------------------
            sInspectorID = "" : sVendorAddressID = ""
            sInspectionLevel = "" : sQLMajor = "" : sQLMinor = "" : sPOQAStatus = ""
            sActivityID = Trim(arrTemp(3))
            sPOItemDtlID = Trim(arrTemp(7))
            ' Load default AQL Formula From Rules & Configurations
            intInspectionVersion = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionVersion, sActivityID)
            intInspectionMode = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionMode, sActivityID)
            iAQLFormula = IIf(intInspectionMode < 4, FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.AQLCalculations, sActivityID), 2)
            iDefectListType = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.DefectListType, sActivityID)
            intProductPicture = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.ProductPicture, sActivityID)
            If iDefectListType < 1 Then iDefectListType = 4 'iDefectListType = 1

            ' Check If QR More Paramerer is applicable and available
            iQRParamFormat = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.MoreParamFormat, sActivityID)
            If iQRParamFormat > 0 Then iQRParamFormat += 60
            If iQRParamFormat > 0 Then If Val(CommonFxn.GetValidationValue(iQRParamFormat)) < 1 Then iQRParamFormat = 0
            If iQRParamFormat > 0 Then If Val(FrontObject.RetrieveInfo("QRPOItemMoreParamHdr", "Format = " & iQRParamFormat & " ", "Count(*)")) < 1 Then iQRParamFormat = 0

            ' Load default Inspection & Quality Levels
            sQry = "SELECT Top 1 ISNULL(InspectionLevel,'') As InspectionLevel, ISNULL(CriticalAllowed,0) As CriticalAllowed, " & _
                " ISNULL(QLMajor,'') As QLMajor, ISNULL(QLMinor,'') As QLMinor " & _
                " From CompanyMaster "

            ' Load Inspector ID
            sQry &= "         " & Chr(253) & "          " & _
                " SELECT sd.pRowID From SubTeamDtl sd, SubTeamHdr sh " & _
                " WHERE sh.pRowID = sd.SubTeamHdrID And sh.UserType = '03' " & _
                " And sd.UserID = sh.HeadUserID And sh.pRowID = '" & arrTemp(2) & "' "

            ' Load Default Vendor Address
            sQry &= "         " & Chr(253) & "          " & _
                " SELECT vAdd.pRowID, ISNULL(qHdr.pRowID,'') As QRHdrID, " & _
                " AddressType = (Case When vAdd.AddrType='21' Then '99' Else vAdd.AddrType End) " & _
                " From AssoAddress vAdd " & _
                " LEFT JOIN QRFeedBackHdr qHdr on qHdr.VendorID = vAdd.AssoID And qHdr.VendorAddress = vAdd.pRowID " & _
                " WHERE vAdd.AssoType = '02' And vAdd.AssoID = '" & arrTemp(0) & "' " & _
                " 	And vAdd.AddrType in ('01', '21', '23') " & _
                " Order By QRHdrID Desc, AddressType Desc, vAdd.pRowID Asc "

            ' Load Default PO QA Status
            sQry &= "         " & Chr(253) & "          " & _
                " SELECT Top 1 pGenRowID From GenMst WHERE Genid='360' and numVal1=1 Order by pGenRowID "

            DataSet = CommonFxn.GetData(sQry)

            If DataSet.Tables(0).Rows.Count > 0 Then
                iCriticalAllowed = DataSet.Tables(0).Rows(0).Item("CriticalAllowed")
                sInspectionLevel = DataSet.Tables(0).Rows(0).Item("InspectionLevel")
                sQLMajor = DataSet.Tables(0).Rows(0).Item("QLMajor")
                sQLMinor = DataSet.Tables(0).Rows(0).Item("QLMinor")
            End If
            If DataSet.Tables(1).Rows.Count > 0 Then
                sInspectorID = DataSet.Tables(1).Rows(0).Item("pRowID")
            End If
            If DataSet.Tables(2).Rows.Count > 0 Then
                sVendorAddressID = DataSet.Tables(2).Rows(0).Item("pRowID")
            End If

            'to Set POQAStatus
            If DataSet.Tables(3).Rows.Count > 0 Then
                sPOQAStatus = DataSet.Tables(3).Rows(0).Item("pGenRowID")
            End If

            ' Load Base Material 
            If intInspectionMode > 3 AndAlso Trim(sPOItemDtlID) <> "" AndAlso InStr("__" & Chr(29) & "__", sPOItemDtlID) < 1 Then 'AndAlso Trim(strAddQRPOString) <> ""
                sQry = " SELECT POItemDtlRowID, MaterialID, AddOnInfo " & _
                    " FROM POTnA " & _
                    " WHERE POItemDtlRowID in('" & Replace(Replace(Trim(sPOItemDtlID), "'", "''"), "|", "','") & "') " & _
                    "   AND ActivityID = '" & Trim(sActivityID) & "' " & _
                    "   AND MaterialID IS NOT NULL"
                DataSet = CommonFxn.GetData(sQry)

                If DataSet.Tables(0).Rows.Count > 0 Then
                    sValue = ""
                    arrPOItemDtlID = Split(Trim(sPOItemDtlID), "|")

                    For iLoop = 0 To arrPOItemDtlID.Length - 1
                        If Trim(arrPOItemDtlID(iLoop)) = "" Then Continue For
                        sValue &= IIf(Trim(sValue) <> "", "|", "") & Trim(arrPOItemDtlID(iLoop))
                        dr = DataSet.Tables(0).Select("POItemDtlRowID = '" & Trim(arrPOItemDtlID(iLoop)) & "' ")
                        i = 0
                        While i < dr.Length
                            sValue &= Chr(29) & Trim(dr(i).Item("MaterialID"))
                            sValue &= Chr(27) & Trim(dr(i).Item("AddOnInfo"))
                            i += 1
                        End While
                    Next
                    sPOItemDtlID = sValue
                End If
            End If

            ' -------------------------------------------------------

            ' -- Save Inspection Header to Database --------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~608")) 'Could not connect to Database, Contact Administrator!!!
                Exit Sub
            End If

            ' Insert QR Header
            strNewInspectionID = CommonFxn.GenerateNewID("QRFeedbackHdr")
            sQry = " Insert into QRFeedbackHdr (pRowID, LocID, AQLFormula, DefectListType, QRParamFormat, InspectionDt, " & _
                " POType, ActivityID, CustomerID, VendorID, CompanyID, QRID, InspectorID, " & _
                " VendorAddress, InspectionLevel, QLMajor, QLMinor, CritialDefectsAllowed, " & _
                " Status, POQAStatusID, InspectionVersion, InspectionMode, recAddUser, recEnable, recDirty, recUser) " & _
                " Values ( '" & strNewInspectionID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " " & iAQLFormula & ", " & iDefectListType & ", " & iQRParamFormat & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrTemp(4)), 0) & ", " & _
                " '" & IIf(Val(arrTemp(5)) > 0, Format(Val(arrTemp(5)), "00"), "") & "', " & _
                " " & IIf(Trim(sActivityID) = "", "Null", "'" & Trim(sActivityID) & "'") & ", " & _
                " " & IIf(Trim(arrTemp(1)) = "", "Null", "'" & Trim(arrTemp(1)) & "'") & ", " & _
                " " & IIf(Trim(arrTemp(0)) = "", "Null", "'" & Trim(arrTemp(0)) & "'") & ", " & _
                " " & IIf(Trim(arrTemp(6)) = "", "Null", "'" & Trim(arrTemp(6)) & "'") & ", " & _
                " " & IIf(Trim(arrTemp(2)) = "", "Null", "'" & Trim(arrTemp(2)) & "'") & ", " & _
                " " & IIf(Trim(sInspectorID) = "", "Null", "'" & Trim(sInspectorID) & "'") & ", " & _
                " " & IIf(Trim(sVendorAddressID) = "", "Null", "'" & Trim(sVendorAddressID) & "'") & ", " & _
                " " & IIf(Trim(sInspectionLevel) = "", "Null", "'" & Trim(sInspectionLevel) & "'") & ", " & _
                " " & IIf(Trim(sQLMajor) = "", "Null", "'" & Trim(sQLMajor) & "'") & ", " & _
                " " & IIf(Trim(sQLMinor) = "", "Null", "'" & Trim(sQLMinor) & "'") & ", " & _
                " " & iCriticalAllowed & ", '00', " & _
                " " & IIf(Trim(sPOQAStatus) = "", "Null", "'" & Trim(sPOQAStatus) & "'") & ", " & _
                " " & intInspectionVersion & "," & intInspectionMode & ",'" & CommonFxn.User.ID & "', 1, 1, '" & CommonFxn.User.ID & "' ) "
            If CommonFxn.ExecuteQuery(sQry, strNewInspectionID, "Insertion", "QRFeedbackHdr") < 0 Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~550"))
                CommonFxn.ExecuteQuery("Rollback Tran")
                strNewInspectionID = ""
                Exit Sub
            End If

            ' Insert QR PO Item Details
            If Not POFxn.AddQRItemDetails(strNewInspectionID, sPOItemDtlID, arrTemp(1), arrTemp(0), intInspectionMode, intProductPicture) Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~549")) ' Could not insert PO Items!!
                CommonFxn.ExecuteQuery("Rollback Tran")
                strNewInspectionID = ""
                Exit Sub
            End If
            ' ------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            blnRefresh = True
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            Dim strValue, strValue1 As String

            ' ----- Register AJAX --------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.QRPOItemListHelp,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('QRPOITEMLISTHELP', QRPOItemListHelp, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            If Trim(strQRHdrID) = "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & " SetAttributeByID('" & btnSaveData.ClientID & "', '', 'display', 'none');" & Chr(34) & ",500); " & vbNewLine)
            End If
            ' ----------------------------------------------------------------------

            ' ---- Save Selected checkbox Values -----------------------------------
            sbScript.Append(" function SaveCheckBoxValue() { " & vbNewLine)
            sbScript.Append("   var i, iLen, sSave = '', sVal, sMat;" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount',''));" & vbNewLine)

            sbScript.Append("  for(i = 0; i < iLen; i++){ " & vbNewLine)
            sbScript.Append("       if(GetObjectByID('chkPOItem_' + i) == null || GetAttributeByID('chkPOItem_' + i, '', 'visibility') == 'hidden') continue;" & vbNewLine)
            sbScript.Append("    sVal = GetValueByID('hdPOItemRowID_' + i, ''); " & vbNewLine)
            sbScript.Append("    if(IsBlank(sVal)) continue; " & vbNewLine)
            If intInspectionMode < 4 Then
                sbScript.Append("    if(!GetValueByID('chkPOItem_' + i, 'chk')) continue; " & vbNewLine)
            Else
                sbScript.Append("  sMat = GetSelectedMaterialValue(sVal, i, iLen); " & vbNewLine)
                sbScript.Append("  if(IsBlank(sMat)) continue; " & vbNewLine)
                sbScript.Append("  sVal += sMat;" & vbNewLine)
            End If
            sbScript.Append("    sSave +=((!IsBlank(sSave)) ? '|':'') + sVal;" & vbNewLine)
            sbScript.Append("   } //for " & vbNewLine)
            sbScript.Append("  SetValueByID('" & hdSaveValue.ClientID & "', '', sSave);" & vbNewLine)
            sbScript.Append("  return true;" & vbNewLine)
            sbScript.Append("} " & vbNewLine)

            sbScript.Append(" function GetSelectedMaterialValue(sPOItemRowID, iRow, iLen) { " & vbNewLine)
            sbScript.Append("   if(sPOItemRowID == null || IsBlank(sPOItemRowID)) return '';" & vbNewLine)
            sbScript.Append("   var sMat = '', sVal, i, iLen; " & vbNewLine)
            sbScript.Append("   for(i = iRow; i < iLen; i++){ " & vbNewLine)
            sbScript.Append("       if(GetValueByID('hdPOItemRowID_'+ i,'') != sPOItemRowID) return sMat; " & vbNewLine)
            sbScript.Append("       if(!GetValueByID('chkMaterial_' + i, 'chk') || GetAttributeByID('chkMaterial_' + i, '', 'visibility') == 'hidden') continue; " & vbNewLine)
            sbScript.Append("       sVal = GetValueByID('hdMaterialID_' + i, ''); " & vbNewLine)
            sbScript.Append("       if(IsBlank(sVal)) continue; " & vbNewLine)
            sbScript.Append("       sVal += '" & Chr(27) & "' + GetValueByID('hdMaterialAddOnInfo_' + i, ''); " & vbNewLine)
            sbScript.Append("       sMat += '" & Chr(29) & "' + sVal;" & vbNewLine)
            sbScript.Append("   } //for " & vbNewLine)
            sbScript.Append("   return sMat;" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- EDIT QR - PO Checkbox Functionality -----------------------------
            sbScript.Append("function OnPOChecked(jIdx) { " & vbNewLine)
            sbScript.Append("   var i, iLen, sPOID, sActID, IsPOChecked, objSelItem;" & vbNewLine)
            sbScript.Append("   sPOID = GetValueByID('hdPORowID_' + jIdx, '');" & vbNewLine)
            sbScript.Append("   sActID = GetValueByID('hdActivityID_' + jIdx, '');" & vbNewLine)
            sbScript.Append("   IsPOChecked = GetValueByID('chkPO_' + jIdx, 'chk');" & vbNewLine)
            sbScript.Append("   if(IsBlank(sPOID) || IsBlank(sActID)) return;" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount',''));" & vbNewLine)

            sbScript.Append("  for(i = jIdx; i < iLen; i++){ " & vbNewLine)
            sbScript.Append("       if(GetValueByID('hdPORowID_'+ i,'') != sPOID || GetValueByID('hdActivityID_' + i,'') != sActID) break; " & vbNewLine)
            sbScript.Append("       objSelItem = GetObjectByID('chkPOItem_' + i);" & vbNewLine)
            sbScript.Append("       if(objSelItem == null || objSelItem.style.visibility == 'hidden') continue; " & vbNewLine)
            sbScript.Append("       objSelItem.checked = IsPOChecked; " & vbNewLine)
            sbScript.Append("       OnPOItemChecked(i); " & vbNewLine)
            sbScript.Append("   } //for " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- EDIT QR - Item Checkbox Functionality ---------------------------
            sbScript.Append("function OnPOItemChecked(jIdx) { " & vbNewLine)
            sbScript.Append("   var chkPOItem, IsPOItemChecked, objMatItem; " & vbNewLine)
            sbScript.Append("   chkPOItem = GetObjectByID('chkPOItem_' + jIdx);" & vbNewLine)
            sbScript.Append("   if(chkPOItem == null || chkPOItem.style.visibility == 'hidden') return; " & vbNewLine)
            sbScript.Append("   sPOItemRowID = GetValueByID('hdPOItemRowID_' + jIdx, ''); " & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount',''));" & vbNewLine)

            sbScript.Append("   for(i = jIdx; i < iLen; i++){ " & vbNewLine)
            sbScript.Append("       if(GetValueByID('hdPOItemRowID_'+ i,'') != sPOItemRowID) break; " & vbNewLine)
            sbScript.Append("       objMatItem = GetObjectByID('chkMaterial_' + i);" & vbNewLine)
            sbScript.Append("       if(objMatItem == null || objMatItem.style.visibility == 'hidden') continue;" & vbNewLine)
            sbScript.Append("       objMatItem.checked = chkPOItem.checked; " & vbNewLine)
            sbScript.Append("     } " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- ADD QR - PO / Item - Anchor -------------------------------------
            sbScript.Append("function OnPOItemAnchorClick(sParam) {" & vbNewLine)
            sbScript.Append("  SetValueByID('" & hdSaveValue.ClientID & "', '', sParam); " & vbNewLine)
            sbScript.Append("  SetAttributeByID('" & btnSaveData.ClientID & "', '', 'click', ''); " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- Fill CheckBoxs --------------------------------------------------
            'sbScript.Append("   FillCheckBoxs();  " & vbNewLine)
            'sbScript.Append("function FillCheckBoxs() { " & vbNewLine)
            'sbScript.Append("   var objChk, hdVal, i, iLen; " & vbNewLine)
            'sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount',''));" & vbNewLine)
            'sbScript.Append("   hdVal = GetValueByID('" & hdSaveValue.ClientID & "',''); " & vbNewLine)

            'sbScript.Append("   if(iLen < 1 || hdVal.length < 10) return; " & vbNewLine)
            'sbScript.Append("   for(i = 0; i < iLen; i++) { " & vbNewLine)
            'sbScript.Append("       objChk = GetObjectByID('chkPOItem_' + i); " & vbNewLine)
            'sbScript.Append("       if(objChk!=null && hdVal.indexOf(objChk.value) >= 0) objChk.checked=true; " & vbNewLine)
            'sbScript.Append("   } //for " & vbNewLine)
            'sbScript.Append("} " & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function jsContentPageLoad() { " & vbNewLine)
            If blnRefresh Then
                strValue = Trim(strQRHdrID) : If Trim(strValue) = "" Then strValue = Trim(strNewInspectionID)
                If Trim(strValue) <> "" Then
                    sbScript.Append(" SetParentValueByID('hdRowID', '', '" & strValue & "'); " & vbNewLine)
                    sbScript.Append(" SetParentAttributeByID('btnRefreshFromChild','','click',''); " & vbNewLine)
                End If

                ' Added By Amit Tiwari On 05-Feb-2015
                If Trim(strNewInspectionID) <> "" Then
                    If intInspectionMode > 1 Or FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionVersion, FrontCommon.InspectionActivityGroup.None) > 0 Then
                        If (strActivityID = "SYS0000001" Or strActivityID = "SYS0000002" Or strActivityID = "SYS0000003" Or strActivityID = "SYS0000011") Then
                            strValue = "InspectionReportEntry.aspx"
                        ElseIf (strActivityID = "SYS0000010") Then
                            strValue = "InspectionReportEntrySBMS.aspx"
                        Else
                            strValue = IIf(intInspectionMode = 1, "InspectionEntryX.aspx", "InspectionEntry.aspx")
                        End If
                        'End
                    Else
                        strValue = IIf(intInspectionMode = 1, "InspectionEntryX.aspx", "InspectionEntry.aspx")
                    End If
                    strValue1 = "OptionID=" & strOptionID & "&Mode=1&pRowID=" & strNewInspectionID & "&openAdd=0&Param="
                    sbScript.Append(" OpenFormParamEx('" & strValue & "', '" & strValue1 & "', '', '', 1); " & vbNewLine)
                End If
            End If
            sbScript.Append(" SetValueByID('" & hdSaveValue.ClientID & "', '', ''); " & vbNewLine)

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(760, 550, true);" & vbNewLine)
            End If
            sbScript.Append("} ")
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
