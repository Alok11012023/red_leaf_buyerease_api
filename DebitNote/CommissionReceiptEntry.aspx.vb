Namespace BuyerEaseBH

    Partial Class CommissionReceiptEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtInvDtl, dtWaiveReason, dtFormConfig, dt_TaxCalculation, dt_PaymentMode As DataTable
        Public DataSet As DataSet
        Public Ndr As DataRow
        Public strOptionID, strAssoType, strAssoID, strCurrConValue, strpRowID, strRemoveStatus As String
        Public strParamString, strQry, strAuditLog, strSearchPageForString, strVPOTypeID, strPaymentMode, strRefNo, strBankNo As String
        Public intDtFormat, intMode, intCloseMe As Integer
        Public blnRefresh As Boolean
        Public TaxStatus As Boolean = False
        Public intExShowNoShow As BuyerEaseBH.FrontCommon.FormContentShow
        Public strTaxesCalculation As String = "CREDITNOTEENTRY"

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(CommissionReceiptEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '------------------------------------------------------------------

            strOptionID = Trim(Request("OptionID"))
            strAssoType = Trim(Request("AssoType"))
            strAssoID = Trim(Request("AssoID"))
            strpRowID = Trim(Request("pRowID"))

            Dim strVal() As String
            strVal = Trim(Request("HelpValue")).Split("|")
            If (strVal.Length > 2) Then
                strAssoType = Trim(strVal(0))
                strAssoID = Trim(strVal(1))
                '' strCompanyID = Trim(strVal(2))
            End If
            If Trim(Request("hdHdrRowID")) <> "" Then strpRowID = Trim(Request("hdHdrRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            TaxStatus = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")
            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the Commission Receipt?');")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the Commission Receipt?');")
            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the Commission Receipt?');")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the Commission Receipt?');")
            btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the Commission Receipt?');")

            ErrorCode2Msg("")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("COMMISSIONRECEIPTENTRY")
            BuildClientSideScript()
        End Sub
#Region " Display Taxes Calculation "
        Protected Sub DisplayHTMLTaxesCal(ByVal sSectionName As String)
            Dim intShowNoShow As FrontCommon.FormContentShow
            intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)
            'Response.Write("<table name='VPODebitNoteCalculation_TBL' id='VPODebitNoteCalculation_TBL' " _
            '    & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
            '    & " cellspacing='0' cellpadding='0' width='60%' border='0' align='Center'>")
            '' -- Item Header --------------------------------------
            'Response.Write("<tr class='silver' height='22'>")

            'Response.Write("<td colspan='2' class='BorderLeftSilver BorderTopSilver'>")
            'Response.Write("&nbsp;<img style='cursor: pointer' " & _
            ' " onclick='ShowTree(" & Chr(34) & "VPODebitNoteCalculation" & Chr(34) & ", true)' " & _
            ' " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            '         & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
            ' " name='exImgVPODebitNoteCalculation' id='exImgVPODebitNoteCalculation' />")
            'Response.Write("&nbsp;<a id='aVPODebitNoteCalculation' name='aVPODebitNoteCalculation' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPODebitNoteCalculation" & Chr(34) & ", true)'>")
            'Response.Write("Debit Note Calculation</a>")
            'Response.Write("</td>")

            'Response.Write("<td " _
            '                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
            '                & " colspan='3' align='right' class='BorderTopSilver'>&nbsp;")

            'Response.Write("</td>")



            'Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            'Response.Write("</td>")

            'Response.Write("</tr>")

            'Response.Write("<tr id='exVPODebitNoteCalculation' name='exVPODebitNoteCalculation' " _
            '               & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            'Response.Write("<td colspan='6' width='100%' valign='top' class='BorderBottomSilver BorderRightSilver' >")
            If TaxStatus = True Then
                Response.Write("<table width='100%' border='0' cellspacing='0' cellpadding='0'><tr><td width='100%' align='center' valign='top'>")

                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='1'>")

                Response.Write("<tr height='22' class='silver'>")

                Response.Write("<td colspan='3' valign='top' width='78.5%'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                 " onclick='ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' " & _
                 " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                         & "/sysImages/" & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                 " name='exImg" & sSectionName & "' id='exImg" & sSectionName & "' />")



                Response.Write("&nbsp;<a id='txtCal' name='txtCal' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' style='Font-Weight:" & IIf(intShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";'>")
                Response.Write("Taxes Calculation</a>")
                Response.Write("</td>")



                'Response.Write("<td id='ex" & sSectionName & "' name='ex" & sSectionName & "' " _
                '                & " style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                '                & " colspan='2' align='right' class=''>&nbsp;")

                'Response.Write("</td>")

                Response.Write("<td align='right' valign='top'>")

                Response.Write("<input type='hidden' name='hdID_" & sSectionName & "' id='hdID_" & sSectionName & "' />")
                Response.Write("<input type='hidden' name='hdTxt_" & sSectionName & "' id='hdTxt_" & sSectionName & "' />")
                Response.Write("<input type='hidden' name='hdSave_" & sSectionName & "' id='hdSave_" & sSectionName & "' />")
                Response.Write("<input type='hidden' name='hdSave_" & strTaxesCalculation & "' id='hdSave_" & strTaxesCalculation & "'/>")

                Response.Write("<input type='button' name='btnSelected_" & sSectionName & "' id='btnSelected_" & sSectionName & "' " _
                                  & " onclick='Section_HelpSelected(" & Chr(34) & sSectionName & Chr(34) & ")' style='width:0px;height:0px;visibility:hidden;' />")

                Response.Write("<img title='Add New' style='cursor: pointer' onclick='javascript:jsOpenHelp(" & Chr(34) & "1022" & Chr(34) & "," & Chr(34) & "hdTxt_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "hdID_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "btnSelected_" & sSectionName & "" & Chr(34) & ")' " _
                       & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                       & " alt='Select Taxes Type' name='imgHelp' />&nbsp;")


                Response.Write("<img title='Configuration' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & "115" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                    & " alt='Configure Taxes' name='imgHelp' />")
                Response.Write("  <a href='#Top' class='AncHomePage XXSmall'>Top</a>")
                Response.Write("</tr>")



                Response.Write("<tr id='ex" + sSectionName + "' name='ex" + sSectionName + "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")

                Response.Write("<td nowrap colspan = '6' align='left' valign='top'>")

                Response.Write("<table id='TBL_" + sSectionName + "' name='TBL_" + sSectionName + "' cellspacing='0' cellpadding='1' width='100%' border='0'></table> ")

                Response.Write("</td>")

                Response.Write("</tr>")
                Response.Write("</table>")
                ' Response.Write("<br>")

                Response.Write("</td></tr></table>")


                Response.Write("</td>")

                Response.Write("</tr>")
            End If
            Response.Write("<tr id='exVPODebitNoteCalculation' name='exVPODebitNoteCalculation' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver BorderRightSilver yellow Bold'>")
            Response.Write("</td></tr></table>")
            ' Response.Write("<table width='100%'><tr><td>")

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='1'><tr height='22px'>")
            Response.Write("<td class='InputNoBorder questext2 yellow Bold'>")
            'TotalValue = IIf(strVPOTypeID = "31", CalculateTotalAmount(), 0)
            Response.Write("&nbsp;Total Amount:<input id='txtTotalCost' name='txtTotalCost' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            Response.Write("<td class='InputNoBorder questext2 yellow Bold'>")
            Response.Write("&nbsp;Total Tax:<input id='txtVPOTotalTax' name='txtVPOTotalTax' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")


            Response.Write("<td class='InputNoBorder questext2 yellow Bold'>")
            Response.Write("&nbsp;Net Amount:<input id='txtValueTotalAmount' name='txtValueTotalAmount' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            Response.Write("</tr></table>")

            Response.Write("</td>")

            Response.Write("</tr>")
            'Response.Write("<tr >")
            'Response.Write("<td colspan='6' width='100%' class='BorderTopSilver'>")
            'Response.Write("</td></tr>")

            Response.Write("</table>")
            Response.Write("<br><br>")
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strView As String
            Dim blnDelete, blnApprove As Boolean

            If CommonFxn.User.ContactType > 0 Then Return False
            '======== Load Query ==========================================================================
            ' -------- Load Header ---------------------------------------------
            strQry = "Select DNRcptHdr.pRowID, DNRcptHdr.RcptDt, DNRcptHdr.RcptAmount, DNRcptHdr.UnadjustedAmount, " & _
                " DNRcptHdr.RcptRemarks, DNRcptHdr.AutoCompute, " & _
                " DNRcptHdr.AssociateTypeID, sys.SubDescr As AssociateTypeName, DNRcptHdr.AssoID, ISNULL(Asso.DisplayName,'') as AssoName, " & _
                " ISNULL(DNRcptHdr.CurrencyID,'') as CurrencyID, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", DNRcptHdr.recAddDt) As recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", DNRcptHdr.recDt) As recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, DNRcptHdr.Status, " & _
                " IsNull(DNRcptHdr.PaymentModeID,'') As PaymentModeID,Isnull(DNRcptHdr.PMRefNo,'') As PMRefNo,Isnull(DNRcptHdr.PMBankNo,'') As PMBankNo,DNRcptHdr.PMTranxDate " & _
                " From DNRcptHdr " & _
                " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = DNRcptHdr.AssociateTypeID " & _
                " Inner Join AssoHeader Asso On Asso.pRowID = DNRcptHdr.AssoID  " & _
                " Left Join UserMaster um On um.pUserID = DNRcptHdr.recUser " & _
                " Where DNRcptHdr.pRowID = '" & strpRowID & "' "
            ' ------------------------------------------------------------------
            ' -------- Load Waive Reason ---------------------------------------
            strQry &= "            " & Chr(253) & "            " & _
              " Select '' As WaiveReasonID, '[not selected]' As WaiveReason, 0 as recType " & _
              "                     UNION                                                 " & _
              " Select GM.pGenRowID As WaiveReasonID, GM.Maindescr As WaiveReason, 1 as recType " & _
              " From Genmst GM  Where GM.recEnable = 1 And GM.GenID = '355' " & _
              " Order by recType, WaiveReason "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            dtWaiveReason = DataSet.Tables(1)
            '==============================================================================================

            '======== Set Add Mode ========================================================================
            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                Ndr = dtHdr.NewRow()
                Ndr.Item("pRowID") = ""
                Ndr.Item("RcptDt") = System.DateTime.Now
                Ndr.Item("RcptAmount") = 0
                Ndr.Item("UnadjustedAmount") = 0
                Ndr.Item("RcptRemarks") = ""
                Ndr.Item("AutoCompute") = 1

                Ndr.Item("AssociateTypeID") = strAssoType
                Ndr.Item("AssociateTypeName") = ""
                Ndr.Item("AssoID") = strAssoID
                Ndr.Item("AssoName") = ""
                Ndr.Item("CurrencyID") = ""
                Ndr.Item("recUserName") = ""
                Ndr.Item("Status") = 0

                'PaymentMode
                Ndr.Item("PaymentModeID") = ""
                Ndr.Item("PMRefNo") = ""
                Ndr.Item("PMBankNo") = ""
                Ndr.Item("PMTranxDate") = System.DateTime.Now


                '-------- Load Default Values -------------------------------------
                strQry = "Select sys.SubDescr As AssociateTypeName, ISNULL(Asso.DisplayName,'') As AssoName, " & _
                    " ISNULL(Asso.CurrencyID,'') As CurrencyID " & _
                    " From AssoHeader Asso " & _
                    " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = Asso.AssociateTypeID " & _
                    " Where Asso.AssociateTypeID = '" & strAssoType & "' And Asso.pRowID='" & strAssoID & "'"
                DataSet = CommonFxn.GetData(strQry)
                Ndr.Item("AssociateTypeName") = Trim(DataSet.Tables(0).Rows(0).Item("AssociateTypeName"))
                Ndr.Item("AssoName") = Trim(DataSet.Tables(0).Rows(0).Item("AssoName"))
                Ndr.Item("CurrencyID") = Trim(DataSet.Tables(0).Rows(0).Item("CurrencyID"))
                '------------------------------------------------------------------
                dtHdr.Rows.Add(Ndr)
            Else
                intMode = 0
                strAssoType = Trim(dtHdr.Rows(0).Item("AssociateTypeID"))
                strAssoID = Trim(dtHdr.Rows(0).Item("AssoID"))

                'PaymentMode
                strPaymentMode = Trim(dtHdr.Rows(0).Item("PaymentModeID"))
                strRefNo = Trim(dtHdr.Rows(0).Item("PMRefNo"))
                strBankNo = Trim(dtHdr.Rows(0).Item("PMBankNo"))

                ' Audit Log
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            '==============================================================================================

            '======== Set Form Objects ====================================================================
            If Not IsPostBack Then
                FrontObject.FillGenDef(cboCurrency, "180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End") ' , "", "[not selected]")
                FrontObject.FindDropDown(cboCurrency, Trim(dtHdr.Rows(0).Item("CurrencyID")))
            End If
            '==============================================================================================

            '======== Check User Access Rights ============================================================
            If intMode = 1 Then     ' Add Mode
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            ElseIf Val(dtHdr.Rows(0).Item("Status")) < 20 Then
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
                If intMode = 0 Then If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") Then Return False
            End If
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            '==============================================================================================

            '======== Load Invoices =======================================================================
            '-------- View for Selected Invoices for the Debit Note -----------
            strView = " Select DNDtl.pRowID As DNDtlID, DNDtl.DNHdrID, DNDtl.InvHdrID, DNHdr.AssociateTypeID, DNHdr.AssoID, " & _
                " DNHdr.CurrencyID As DNCurrencyID, isnull(DNDtl.DNAmount,0) DNAmount, DNHdr.DNNo,isnull(DNHdr.DNRefNo,'') DNRefNo, DNHdr.DNDt, DNHdr.DNDueDt, DNHdr.DNRemarks, " & _
                " DNRcptDtl.pRowID As DNRcptDtlID, DNRcptDtl.CurrConv, DNRcptDtl.RcptAmount, " & _
                " DNRcptDtl.WaivedAmount, ISNULL(DNRcptDtl.WaiveReasonID,'') As WaiveReasonID, DNRcptDtl.Remarks, DNHdr.Status As DNStatus" & _
                " From DNRcptDtl " & _
                " Inner Join DNDtl on DNDtl.pRowID = DNRcptDtl.DNDtlID " & _
                " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
                " Where DNRcptDtl.RcptHdrID = '" & Trim(strpRowID) & "' "
            '------------------------------------------------------------------

            '-------- View for Invoices pending for Debit Note ----------------
            If intMode > 0 Then
                strView &= "            UNION               " & _
                    " Select DNDtl.pRowID As DNDtlID, DNDtl.DNHdrID, DNDtl.InvHdrID, DNHdr.AssociateTypeID, DNHdr.AssoID, " & _
                    " DNHdr.CurrencyID As DNCurrencyID, isnull(DNDtl.DNAmount,0) DNAmount, DNHdr.DNNo, isnull(DNHdr.DNRefNo,'') DNRefNo, DNHdr.DNDt, DNHdr.DNDueDt, DNHdr.DNRemarks, " & _
                    " Convert(char(10), '') As DNRcptDtlID, Convert(money, 1) As CurrConv, Convert(money, 0) As RcptAmount, " & _
                    " Convert(money, 0) As WaivedAmount, Convert(char(10), '') As WaiveReasonID, Convert(varchar(100), '') As Remarks, DNHdr.Status As DNStatus " & _
                    " From DNDtl " & _
                    " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
                    " Where DNHdr.Status < 20 " & _
                    "       And Convert(int, DNHdr.AssociateTypeID) = " & Val(strAssoType) & " And DNHdr.AssoID = '" & Trim(strAssoID) & "' " & _
                    "       And DNDtl.pRowID not in " & _
                    "               (Select ThisRcptDtl.DNDtlID From DNRcptDtl ThisRcptDtl " & _
                    "                       Where ThisRcptDtl.DNDtlID = DNDtl.pRowID " & _
                    " And ThisRcptDtl.RcptHdrID = '" & Trim(strpRowID) & "' )  " & _
                    " And " & _
                    " Isnull(DNDtl.DNAmount,0)  /* +isnull(TaxAmount,0) */- " & _
                    " Isnull((  Select SUM((AnyRcptDtl.RcptAmount+AnyRcptDtl.WaivedAmount) /  (Case When AnyRcptDtl.CurrConv > 0  Then AnyRcptDtl.CurrConv Else 1 End) ) From DNRcptDtl AnyRcptDtl Inner Join DNRcptHdr AnyRcptHdr on AnyRcptHdr.pRowID = AnyRcptDtl.RcptHdrID And AnyRcptHdr.Status <> 50 Where AnyRcptDtl.DNDtlID = DNDtl.pRowID And AnyRcptDtl.RcptHdrID <> ''),0)>0  " & _
                    ""
                'Divine Customization Multiple Receipt Option By DK(25June2015)

                'Old Code Before 25June2015

                '/* Change by Virendra Singh 11-12-2014 for Remove Usered Debit Notes   */
                ' "                       And ThisRcptDtl.RcptHdrID = '" & Trim(strpRowID) & "' " & _
                ' "               ) "
            End If
            '------------------------------------------------------------------

            '-------- Load Invoice Details ------------------------------------
            strQry = " Select tbl.DNDtlID, tbl.DNRcptDtlID, tbl.CurrConv, tbl.RcptAmount, " & _
                " tbl.WaivedAmount, tbl.WaiveReasonID, tbl.Remarks, " & _
                " " & _
                " tbl.DNAmount, ISNULL(tbl.DNCurrencyID,'') As DNCurrencyID, " & _
                " DNCurrencyDescr = (Case ISNULL(gdCurrDN.Abbrv,'') When '' Then ISNULL(gdCurrDN.MainDescr,'') Else ISNULL(gdCurrDN.Abbrv,'') End), " & _
                " tbl.DNHdrID, tbl.DNNo, tbl.DNRefNo, tbl.DNDt, tbl.DNDueDt, tbl.DNRemarks, " & _
                " " & _
                " tbl.InvHdrID, iHdr.InvNo, iHdr.InvDt, ISNULL(umLR.UserName,'') As LR, " & _
                " ISNULL(vAWB.pRowID,'') As AWBID, ISNULL(vAWB.AWBNo,'') As AWBNo, vAWB.AwbDate, " & _
                " ISNULL(VH.pRowID,'') as VesselID, ISNULL(VH.VesselDescr,'') As VesselDescr, VH.ETD, VH.ActETD, " & _
                " ISNULL(iHdr.CurrencyID,'') As InvCurrencyID, dn.InvAmount, " & _
                " InvCurrencyDescr = (Case ISNULL(gdCurrInv.Abbrv,'') When '' Then ISNULL(gdCurrInv.MainDescr,'') Else ISNULL(gdCurrInv.Abbrv,'') End), " & _
                " " & _
                " RecdTDinDNCurrency = ISNULL((Select SUM( (AnyRcptDtl.RcptAmount+AnyRcptDtl.WaivedAmount) / (Case When AnyRcptDtl.CurrConv > 0 Then AnyRcptDtl.CurrConv Else 1 End) ) " & _
                " 	    From DNRcptDtl AnyRcptDtl " & _
                " 	    Inner Join DNRcptHdr AnyRcptHdr on AnyRcptHdr.pRowID = AnyRcptDtl.RcptHdrID And AnyRcptHdr.Status <> 50 " & _
                " 	    Where AnyRcptDtl.DNDtlID = tbl.DNDtlID And AnyRcptDtl.RcptHdrID <> '" & Trim(strpRowID) & "'),0), " & _
                " ClaimSettled = ISNULL((Select Sum(cDtl.AdjustNow) From ClaimBHAdjustDtl cDtl Where cDtl.DNDtlID = tbl.DNDtlID), 0), " & _
                " 0 As recDirty, tbl.DNStatus " & _
                " From (" & strView & ") tbl " & _
                " Left Join GenMst gdCurrDN on gdCurrDN.pGenRowID = tbl.DNCurrencyID " & _
                " " & _
                " Inner Join InvoiceHdr iHdr on iHdr.pRowID = tbl.InvHdrID " & _
                " Inner Join DNInvoiceDtl dn on dn.AssociateTypeID = tbl.AssociateTypeID And dn.AssoID = tbl.AssoID And dn.InvHdrID = tbl.InvHdrID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = iHdr.LRID " & _
                " Left Join GenMst gdCurrInv on gdCurrInv.pGenRowID = iHdr.CurrencyID " & _
                " Left Join VesselAwbDtl vAWB on vAWB.pRowID = iHdr.AWBNo " & _
                " Left Join VesselHeader VH on VH.pRowID = vAWB.VesselHdrID " & _
                " Where 1=1 " & _
                " Order by tbl.DNDueDt, tbl.DNDt, tbl.DNHdrID, tbl.DNDtlID "
            '------------------------------------------------------------------

            '------------------------------------------------------------------------------------
            strQry += "                " + Chr(13) + "                         "
            strQry += " SELECT * FROM ( SELECT pRowID ,InvoiceHdrID ,TaxHeadID ,TaxFormulaType ," & _
                " (CASE WHEN TaxFormulaType =0 THEN TaxFormulaValue WHEN TaxFormulaType = 1 THEN TaxCalculateValue END)tax_value FROM CommisionNoteTaxCalculation " & _
                "  " & _
                ") AS SourceTable "
            '--- Where DNRcptDtl.RcptHdrID = '" + Trim(strpRowID) + "' 
            '------------------------------------------------------------------------------------


            DataSet = CommonFxn.GetData(strQry)
            dtInvDtl = DataSet.Tables(0)
            Dim dtTax As DataTable = DataSet.Tables(1)
            Dim count As Integer = 0
            Dim amt As Double = 0
            Dim tax_amt As Double = 0
            Dim dt4 As DataTable
            dt4 = GroupBy("DNHdrID", "DNHdrID", dtInvDtl)
            For Each drowinv As DataRow In dtInvDtl.Rows
                Dim str = "DNHdrID='" + drowinv("DNHdrID") + "'"
                count = Convert.ToInt32(dt4.Compute("min(Count)", str))
                amt = drowinv("DNAmount")
                For Each drowTax As DataRow In dtTax.Rows
                    tax_amt = drowTax("tax_value")
                    If drowinv("DNHdrID") = drowTax("InvoiceHdrID") Then
                        If drowTax("TaxFormulaType") = 0 Then
                            drowinv("DNAmount") = Math.Round((drowinv("DNAmount") + ((amt * drowTax("tax_value")) / 100)), 2)
                        ElseIf drowTax("TaxFormulaType") = 1 Then
                            drowinv("DNAmount") = Math.Round((drowinv("DNAmount") + (tax_amt / count)), 2)
                        End If
                    End If
                Next
            Next

            '==============================================================================================
            LoadTaxCalculationData(strpRowID)

            'Load Payment Mode Divine Customization By DK(24June15)
            LoadPaymentMode()

            '======== Set Form Objects ====================================================================
            cboCurrency.Visible = intMode > 0 And cboCurrency.Items.Count > 1 ' And Val(dtHdr.Rows(0).Item("RcptAmount")) = 0
            cboCurrency.Enabled = dtInvDtl.Select("RcptAmount+WaivedAmount > 0").Length < 1

            btnSubmit.Visible = intMode > 0
            btnDelete.Visible = intMode > 0 And blnDelete And strpRowID <> ""
            btnCancel.Visible = intMode > 0 And blnApprove And strpRowID <> ""
            btnClose.Visible = intMode > 0 And blnApprove And strpRowID <> ""
            btnHold.Visible = intMode > 0 And blnApprove And strpRowID <> "" And Val(dtHdr.Rows(0).Item("Status")) < 20
            btnRework.Visible = intMode > 0 And blnApprove And strpRowID <> "" And Val(dtHdr.Rows(0).Item("Status")) >= 20
            '==============================================================================================

            Return True
        End Function
        Function GroupBy(ByVal i_sGroupByColumn As String, ByVal i_sAggregateColumn As String, ByVal i_dSourceTable As DataTable) As DataTable
            Dim dv As New DataView(i_dSourceTable)
            Dim dtGroup As DataTable = dv.ToTable(True, New String() {i_sGroupByColumn})
            dtGroup.Columns.Add("Count", GetType(Integer))
            For Each dr As DataRow In dtGroup.Rows
                dr("Count") = i_dSourceTable.Compute("Count(" & i_sAggregateColumn & ")", i_sGroupByColumn & " = '" & dr(i_sGroupByColumn) & "'")
            Next
            Return dtGroup
        End Function


        Private Function LoadTaxCalculationData(ByVal pRowID As String) As Boolean
            Dim strSql As String
            Dim DS As DataSet
            strSql = "  Select VTax.pRowID As Row_ID, Isnull(VTax.InvoiceHdrID,'') As InvoiceHdrID, VTax.TaxHeadID, Isnull(MainDescr,'') As TaxHeadName, "
            strSql &= " Isnull(VTax.SeqNo,0) As SeqNo, Isnull(VTax.TaxFormulaType,0) As TaxFormulaType, "
            strSql &= " Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue, Isnull(TaxCalculateValue,0) As TaxCalculateValue, VTax.recEnable, VTax.recDirty from CommisionRecieptTaxCalculation VTax "
            strSql &= " Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID   "
            strSql &= " Where "
            strSql &= " Gen.GenID='115' And VTax.recEnable=1 "
            strSql &= " And Isnull(VTax.InvoiceHdrID,'')='" & pRowID & "' "
            strSql &= " UNION "
            strSql &= "   Select '' As Row_ID, '' As InvoiceHdrID,pgenrowid TaxHeadID, Isnull(MainDescr,'') As TaxHeadName,'' As SeqNo, '' As TaxFormulaType,0 As TaxFormulaValue, "
            strSql &= "  0 As TaxCalculateValue,'' recEnable,'' recDirty from GenMst Gen Where  Gen.GenID='115' And numval3>0 and gen.pgenrowid NOT IN ("
            strSql &= "  Select distinct VTax.TaxHeadID from CommisionRecieptTaxCalculation VTax  Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID    Where  Gen.GenID='115' And "
            strSql &= "  VTax.recEnable=1  And Isnull(VTax.InvoiceHdrID,'')='" & pRowID & "' "
            strSql &= " )"

            DS = CommonFxn.GetData(strSql)
            If IsNothing(DS) Then Return False
            dt_TaxCalculation = DS.Tables(0)
            Return True
        End Function

        Private Sub LoadPaymentMode()
            strQry = "Select Isnull(MainDescr,'') As Descr,pGenRowID As ID,Numval1,Numval2,Numval3 from GenMSt Where GenID='110' Order By Isnull(MainDescr,'') "
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Exit Sub
            dt_PaymentMode = DataSet.Tables(0)
        End Sub

#End Region

#Region " Display Data "
        Public Sub DisplayInvoiceDetails()

            Dim intLoop, intDNLoop, intInvCount As Integer
            Dim strDebitRowID, strAnchorDebitEntry, strAnchorInvoiceEntry, strAnchorAWBEntry, strAnchorVesselEntry, strValue As String
            Dim dblDtlBalDNAmount, dblDtlBalDNAmountInRcptCurr, dblBalDNAmount, dblRcvdAmount, dblWaivedAmount As Double
            Dim blnDNSelected, blnInvoiceSelected, blnWaived, blnShowClaim As Boolean

            blnShowClaim = Val(CommonFxn.GetValidationValue(51)) > 0


            '======== Column Heading ======================================================================
            '-------- Table Caption -------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='" & (25 + IIf(blnShowClaim, 2, 0)) & "' class='BorderLeftSilver BorderTopSilver  BorderRightSilver BorderBottomWhite'>")
            Response.Write("<a id='CommissionNoteDetail' class='questext Bold SmallCaps' href='#Top'>Commission Note Details</a></td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------

            '-------- Row 1 ---------------------------------------------------
            Response.Write("<tr height='18'>")
            Response.Write("<td colspan='4' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderBottomWhite Bold XXSmall'>Commission Note</td>")
            Response.Write("<td colspan='6' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Invoice Details</td>")
            Response.Write("<td colspan='4' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Shipment Details</td>")
            Response.Write("<td colspan='" & (4 + IIf(blnShowClaim, 2, 0)) & "' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>Commission Details</td>")
            Response.Write("<td colspan='7' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>Receipt Details [In <span id='ancCurrCaption'>" & Trim(cboCurrency.SelectedItem.Text) & "</span>]</td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------

            '-------- Row 2 ---------------------------------------------------
            Response.Write("<tr height='18'>")
            Response.Write("<td width='2%' colspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>No.</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Due Date</td>")

            Response.Write("<td width='2%' colspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~71~71")) & "</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date</td>")
            Response.Write("<td width='2%' colspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Invoice Amount</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>L R</td>")

            Response.Write("<td width='1%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>BL/AWB No.</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>BL/AWB Date</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Sailed-out</td>")
            Response.Write("<td width='4%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Vessel</td>")

            Response.Write("<td width='2%' colspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Commission Amount</td>")
            If blnShowClaim Then Response.Write("<td width='2%' colspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Claims Settled</td>")
            Response.Write("<td width='2%' colspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Received-T-D</td>")

            Response.Write("<td width='1%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>")
            Response.Write("<a class='AncHomePage XXSmall' " & IIf(intMode > 0, "href='javascript:FeedCurrencyConversion()'", "") & " >Conv. Rate to <span id='ancCurrCaption'>" & Trim(cboCurrency.SelectedItem.Text) & "</span></a>")
            If intMode > 0 Then Response.Write("&nbsp;<img style='CURSOR: pointer' alt='Enter Currency Conversion' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif' onclick='javascript:FeedCurrencyConversion()' />")
            Response.Write("</td>")

            Response.Write("<td width='1%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Balance To Receive</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Receive Now</td>")
            Response.Write("<td width='2%' colspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Amount Waived</td>")
            Response.Write("<td width='6%' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'><a href='javascript:CallForm(" & Chr(34) & "355" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' class='AncHomePage XXSmall'>Reason</a></td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Remarks</td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------
            '==============================================================================================

            intLoop = 0 : intDNLoop = 0 : intInvCount = 0 : dblBalDNAmount = 0 : dblRcvdAmount = 0 : dblWaivedAmount = 0
            While intLoop < dtInvDtl.Rows.Count
                strDebitRowID = Trim(dtInvDtl.Rows(intLoop).Item("DNHdrID"))
                strAnchorDebitEntry = "javascript:CallForm(" & Chr(34) & "DBN" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(intLoop).Item("DNHdrID")) & Chr(34) & ")"
                intInvCount = 0
                blnDNSelected = dtInvDtl.Select("DNHdrID = '" & strDebitRowID & "' And RcptAmount+WaivedAmount > 0").Length > 0

                Do While intLoop < dtInvDtl.Rows.Count
                    If strDebitRowID <> Trim(dtInvDtl.Rows(intLoop).Item("DNHdrID")) Then Exit Do

                    strAnchorInvoiceEntry = "javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(intLoop).Item("InvHdrID")) & Chr(34) & ")"
                    strAnchorAWBEntry = "javascript:CallForm(" & Chr(34) & "AWB" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(intLoop).Item("VesselID")) & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(intLoop).Item("AWBID")) & Chr(34) & ")"
                    strAnchorVesselEntry = "javascript:CallForm(" & Chr(34) & "VESSEL" & Chr(34) & "," & Chr(34) & Trim(dtInvDtl.Rows(intLoop).Item("VesselID")) & Chr(34) & ")"
                    blnInvoiceSelected = dtInvDtl.Rows(intLoop).Item("RcptAmount") + dtInvDtl.Rows(intLoop).Item("WaivedAmount") > 0
                    blnWaived = dtInvDtl.Rows(intLoop).Item("WaivedAmount") > 0

                    dblDtlBalDNAmount = (dtInvDtl.Rows(intLoop).Item("DNAmount") - dtInvDtl.Rows(intLoop).Item("RecdTDinDNCurrency") - dtInvDtl.Rows(intLoop).Item("ClaimSettled"))
                    If dblDtlBalDNAmount < 0 Then dblDtlBalDNAmount = 0
                    dblDtlBalDNAmountInRcptCurr = dblDtlBalDNAmount * IIf(dtInvDtl.Rows(intLoop).Item("CurrConv") > 0, dtInvDtl.Rows(intLoop).Item("CurrConv"), 1)

                    dblBalDNAmount += dblDtlBalDNAmountInRcptCurr
                    dblRcvdAmount += dtInvDtl.Rows(intLoop).Item("RcptAmount")
                    dblWaivedAmount += dtInvDtl.Rows(intLoop).Item("WaivedAmount")

                    Response.Write("<tr>")

                    ' -------- Print Debit Note Details --------------------------------
                    ' Debit Note Checkbox
                    Response.Write("<td width='1%' align='center' valign='top' class='BorderLeftSilver " & IIf(intInvCount = 0, " BorderTopSilver", "") & " questext2'>")
                    If intInvCount = 0 Then
                        Response.Write("<input type=checkbox id='chkDBN' name='chkDBN' value='1' " & IIf(intMode > 0, " onclick='SelectDebitNote(this.checked, " & Chr(34) & Trim(dtInvDtl.Rows(intLoop).Item("DNHdrID")) & Chr(34) & ")' ", " disabled ") & " " & IIf(blnDNSelected, "checked", "") & " />")
                    Else
                        Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Debit Note Number
                    Response.Write("<td nowrap width='1%' align='left' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", "") & " questext2'>")
                    If intInvCount = 0 Then
                        strValue = Trim(dtInvDtl.Rows(intLoop).Item("DNNo"))
                        If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(Trim(dtInvDtl.Rows(intLoop).Item("DNHdrID")), 3)
                        If Trim(dtInvDtl.Rows(intLoop).Item("DNRefNo")) <> "" Then strValue &= " (" & Trim(dtInvDtl.Rows(intLoop).Item("DNRefNo")) & ")"

                        Response.Write("<a class='questext' href='" & strAnchorDebitEntry & "'>")
                        Response.Write(strValue & "</a>")
                        Response.Write("<input type='hidden' id='txtDNHdrID' name='txtDNHdrID' value='" & Trim(dtInvDtl.Rows(intLoop).Item("DNHdrID")) & "' />")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Debit Note Date
                    Response.Write("<td nowrap width='1%' align='left' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", "") & " questext2'>")
                    If intInvCount = 0 Then
                        Response.Write("<a class='questext' href='" & strAnchorDebitEntry & "'>" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(intLoop).Item("DNDt"), intDtFormat, True) & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Debit Note Due Date
                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRightSilver " & IIf(intInvCount = 0, " BorderTopSilver", "") & " questext2'>")
                    If intInvCount = 0 Then
                        Response.Write("<a class='questext' href='" & strAnchorDebitEntry & "'>")
                        If Not IsDBNull(dtInvDtl.Rows(intLoop).Item("DNDueDt")) Then
                            Response.Write(CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(intLoop).Item("DNDueDt"), intDtFormat, True))
                        ElseIf Not IsDBNull(dtInvDtl.Rows(intLoop).Item("DNDt")) Then
                            Response.Write(CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(intLoop).Item("DNDt"), intDtFormat, True) & "<sup class='ErrorMessage'>*</sup>")
                        End If
                        Response.Write("</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' -------- Print Invoice Details -----------------------------------
                    ' Invoice Checkbox
                    Response.Write("<td width='1%' align='center' valign='top' class='" & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<input type=checkbox id='chkInvoice' name='chkInvoice' value='1' " & IIf(intMode > 0, " onclick='SelectAnInvoice(" & intLoop & ")' ", " disabled ") & " " & IIf(blnInvoiceSelected, "checked", "") & " />")
                    Response.Write("<input type='hidden' id='txtDtlDNHdrID' name='txtDtlDNHdrID' value='" & Trim(dtInvDtl.Rows(intLoop).Item("DNHdrID")) & "' />")
                    Response.Write("<input type='hidden' id='txtDtlDNDtlID' name='txtDtlDNDtlID' value='" & Trim(dtInvDtl.Rows(intLoop).Item("DNDtlID")) & "' />")
                    Response.Write("<input type='hidden' id='txtDtlInvHdrID' name='txtDtlInvHdrID' value='" & Trim(dtInvDtl.Rows(intLoop).Item("InvHdrID")) & "' />")
                    Response.Write("<input type='hidden' id='txtDtlRowID' name='txtDtlRowID' value='" & Trim(dtInvDtl.Rows(intLoop).Item("DNRcptDtlID")) & "' />")
                    Response.Write("</td>")

                    ' Invoice No.
                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<a class='questext' href='" & strAnchorInvoiceEntry & "'>" & Trim(dtInvDtl.Rows(intLoop).Item("InvNo")) & "</a>&nbsp;</td>")

                    ' Invoice Date
                    Response.Write("<td nowrap width='1%' align='left' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<a class='questext' href='" & strAnchorInvoiceEntry & "'>" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(intLoop).Item("InvDt"), intDtFormat, True, False) & "</a>&nbsp;</td>")

                    ' Invoice Currency for Invoice Amount
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='" & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>&nbsp;" & Trim(dtInvDtl.Rows(intLoop).Item("InvCurrencyDescr")) & "</td>")

                    ' Invoice Amount
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<a class='questext' href='" & strAnchorInvoiceEntry & "'>" & Format(dtInvDtl.Rows(intLoop).Item("InvAmount"), "##,##0") & "</a>&nbsp;</td>")

                    ' Invoice LR
                    Response.Write("<td width='2%' align='left' valign='top' class='BorderRightSilver " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<a class='questext' href='" & strAnchorInvoiceEntry & "'>" & Trim(dtInvDtl.Rows(intLoop).Item("LR")) & "</a>&nbsp;</td>")

                    ' BL/AWB No.
                    Response.Write("<td width='1%' align='left' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<a class='questext' href='" & strAnchorAWBEntry & "'>" & Trim(dtInvDtl.Rows(intLoop).Item("AWBNo")) & "</a>&nbsp;</td>")

                    ' BL/AWB Date
                    Response.Write("<td nowrap width='1%' align='left' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<a class='questext' href='" & strAnchorAWBEntry & "'>" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(intLoop).Item("AWBDate"), intDtFormat, True, False) & "</a>&nbsp;</td>")

                    ' Sailed-out
                    Response.Write("<td nowrap width='1%' align='left' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<a class='questext2' href='" & strAnchorVesselEntry & "'>")
                    If Not IsDBNull(dtInvDtl.Rows(intLoop).Item("ActETD")) Then
                        Response.Write(CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(intLoop).Item("ActETD"), intDtFormat, True, False))
                    ElseIf Not IsDBNull(dtInvDtl.Rows(intLoop).Item("ETD")) Then
                        Response.Write("" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(intLoop).Item("ETD"), intDtFormat, True, False) & "<sup class='ErrorMessage'>*</sup>")
                    End If
                    Response.Write("</a>&nbsp;</td>")

                    ' Vessel
                    Response.Write("<td width='4%' align='left' valign='top' class='BorderRightSilver " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<a class='questext' href='" & strAnchorVesselEntry & "'>" & Trim(dtInvDtl.Rows(intLoop).Item("VesselDescr")) & "</a>&nbsp;</td>")

                    ' -------- Print Commission Details --------------------------------
                    ' Commission Note Currency for Commission Amount
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='" & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>&nbsp;" & Trim(dtInvDtl.Rows(intLoop).Item("DNCurrencyDescr")) & "</td>")

                    ' Commission Amount
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<input type='text' id='txtDtlDNAmount' name='txtDtlDNAmount' value='" & IIf(dtInvDtl.Rows(intLoop).Item("DNAmount") > 0, Format(dtInvDtl.Rows(intLoop).Item("DNAmount"), "0.00"), "") & "' readOnly class='InputNoBorder questext2' style='width:60px;text-align:right' />")
                    Response.Write("</td>")

                    If blnShowClaim Then ' Claim Settled
                        Response.Write("<td nowrap width='1%' align='right' valign='top' class='" & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>&nbsp;" & Trim(dtInvDtl.Rows(intLoop).Item("DNCurrencyDescr")) & "</td>")
                        Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                        Response.Write("<input type='text' id='txtDtlClaimSettled' name='txtDtlClaimSettled' value='" & IIf(dtInvDtl.Rows(intLoop).Item("ClaimSettled") > 0, Format(dtInvDtl.Rows(intLoop).Item("ClaimSettled"), "0.00"), "") & "' readOnly class='InputNoBorder questext2' style='width:60px;text-align:right' />")
                        Response.Write("</td>")
                    End If
                    ' Commission Note Currency for Commission Amount
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='" & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>&nbsp;" & Trim(dtInvDtl.Rows(intLoop).Item("DNCurrencyDescr")) & "</td>")

                    ' Received-T-D Amount
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<input type='text' id='txtDtlRecdTDinDNCurrency' name='txtDtlRecdTDinDNCurrency' value='" & Format(dtInvDtl.Rows(intLoop).Item("RecdTDinDNCurrency"), "0.00") & "' readOnly class='InputNoBorder questext2' style='width:60px;text-align:right' />")
                    Response.Write("<input type='hidden' id='txtDtlBalDNAmountinDNCurrency' name='txtDtlBalDNAmountinDNCurrency' value='" & IIf(dblDtlBalDNAmount > 0, Format(dblDtlBalDNAmount, "0.00"), "") & "' />")
                    Response.Write("</td>")

                    ' Currency Conversion
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<input type='hidden' id='txtDtlCurrencyID' name='txtDtlCurrencyID' value='" & Trim(dtInvDtl.Rows(intLoop).Item("DNCurrencyID")) & "' />")
                    Response.Write("<input type='hidden' id='txtDtlCurrencyDescr' name='txtDtlCurrencyDescr' value='" & Trim(dtInvDtl.Rows(intLoop).Item("DNCurrencyDescr")) & "' />")
                    Response.Write("<input type='text' id='txtDtlCurrConv' name='txtDtlCurrConv' value='" & Format(dtInvDtl.Rows(intLoop).Item("CurrConv"), "0.00") & "' readOnly class='InputNoBorder questext2' style='width:100%;text-align:right; " & IIf(blnInvoiceSelected, "", "visibility:hidden") & "' />")
                    Response.Write("</td>")

                    ' Balance Commission Amount
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<input type='text' id='txtDtlBalDNAmountInRcptCurr' name='txtDtlBalDNAmountInRcptCurr' value='" & IIf(dblDtlBalDNAmountInRcptCurr > 0, Format(dblDtlBalDNAmountInRcptCurr, "0.00"), "") & "' readOnly class='InputNoBorder questext2' style='width:60px;text-align:right; " & IIf(blnInvoiceSelected, "", "visibility:hidden") & "' />")
                    Response.Write("</td>")

                    ' Receive Now
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='yellow BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<input type='text' id='txtDtlRcptAmount' name='txtDtlRcptAmount' value='" & Format(dtInvDtl.Rows(intLoop).Item("RcptAmount"), "0.00") & "' " & IIf(intMode > 0, "", " readOnly ") & " onchange='javascript:CalcTotalRcptAmount()' class='InputNoBorder yellow questext2' style='width:60px;text-align:right; " & IIf(blnInvoiceSelected, "", "visibility:hidden") & "' />")
                    Response.Write("</td>")

                    ' Waive Checkbox
                    Response.Write("<td width='1%' align='center' valign='top' class='" & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<input type=checkbox id='chkWaive' name='chkWaive' value='1' " & IIf(intMode > 0, " onclick='WaiveRcpt(" & intLoop & ")' ", " disabled ") & " " & IIf(blnWaived, "checked", "") & " " & IIf(blnInvoiceSelected, "", "style='visibility:hidden'") & " />")
                    Response.Write("</td>")

                    ' Waived Amount
                    Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<input type='text' id='txtDtlWaivedAmount' name='txtDtlWaivedAmount' value='" & Format(dtInvDtl.Rows(intLoop).Item("WaivedAmount"), "0.00") & "' " & IIf(intMode > 0, "", " readOnly ") & " onchange='javascript:CalcTotalRcptAmount()' class='InputNoBorder questext2' style='width:100%;text-align:right; " & IIf(blnInvoiceSelected And blnWaived, "", "visibility:hidden") & "' />")
                    Response.Write("</td>")

                    ' Waive Reason
                    Response.Write("<td nowrap width='4%' align='center' valign='top' class='BorderRight " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<select id='cboDtlWaiveReason" & intLoop & "' name='cboDtlWaiveReason" & intLoop & "' onclick='SetComboValue(this.value, document.Form1.txtDtlWaiveReasonID" & intLoop & ")' class='InputBorder questext2' style='width:100%;" & IIf(blnInvoiceSelected And blnWaived, "", "visibility:hidden") & "'></select>")
                    Response.Write("<input type='hidden' name='txtDtlWaiveReasonID" & intLoop & "' id='txtDtlWaiveReasonID" & intLoop & "' value='" & dtInvDtl.Rows(intLoop).Item("WaiveReasonID") & "' />")
                    Response.Write("</td>")

                    ' Remarks
                    Response.Write("<td nowrap width='2%' align='left' valign='top' class='yellow BorderRightSilver " & IIf(intInvCount = 0, " BorderTopSilver", " BorderTop") & " questext2'>")
                    Response.Write("<input type='text' id='txtDtlRemarks' name='txtDtlRemarks' value='" & Replace(Trim(dtInvDtl.Rows(intLoop).Item("Remarks")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readOnly ") & " maxlength='50' class='InputNoBorder yellow questext2' style='width:60px; " & IIf(blnInvoiceSelected, "", "visibility:hidden") & "' />")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    ' ------------------------------------------------------------------
                    intInvCount += 1 : intLoop += 1
                Loop
                intDNLoop += 1
            End While
            ''==============================================================================================

            '-------- Total Band ----------------------------------------------
            Response.Write("<tr class='silver Bold'>")
            Response.Write("<td colspan='" & (19 + IIf(blnShowClaim, 2, 0)) & "' align='right' valign='middle' class='BorderLeftSilver BorderRightWhite BorderTopSilver questext2'>&nbsp;Total&nbsp;&nbsp;</td>")

            ' Balance Commission Amount
            Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRightWhite BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtDtlTotalBalDNAmount' name='txtDtlTotalBalDNAmount' value='" & Format(dblBalDNAmount, "0.00") & "' readOnly class='InputNoBorder silver questext2 Bold' style='width:60px;text-align:right' />")
            Response.Write("</td>")

            ' Received Amount
            Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRightWhite BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtDtlTotalRcvdAmount' name='txtDtlTotalRcvdAmount' value='" & Format(dblRcvdAmount, "0.00") & "' readOnly class='InputNoBorder silver questext2 Bold' style='width:60px;text-align:right' />")
            Response.Write("</td>")

            ' Waived Amount
            Response.Write("<td nowrap colspan='2' width='1%' align='right' valign='top' class='BorderRightWhite BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtDtlTotalWaivedAmount' name='txtDtlTotalWaivedAmount' value='" & IIf(dblRcvdAmount > 0, Format(dblWaivedAmount, "0.00"), "") & "' readOnly class='InputNoBorder silver questext2 Bold' style='width:60px;text-align:right' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' width='6%' align='right' valign='top' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------

            '-------- Total Band ----------------------------------------------
            Response.Write("<tr class='silver Bold'>")
            Response.Write("<td colspan='" & (20 + IIf(blnShowClaim, 2, 0)) & "' align='right' valign='middle' class='BorderLeftSilver BorderRightWhite BorderTopWhite BorderBottomSilver questext2'>&nbsp;Unadjusted Amount&nbsp;&nbsp;</td>")

            ' Unadjusted Amount
            Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRightWhite BorderTopWhite BorderBottomSilver questext2'>")
            Response.Write("<input type='text' id='txtDtlTotalUnadjustedAmount' name='txtDtlTotalUnadjustedAmount' value='" & Format(dtHdr.Rows(0).Item("UnadjustedAmount"), "0.00") & "' readOnly class='InputNoBorder silver questext2 Bold' style='width:60px;text-align:right;" & IIf(dtHdr.Rows(0).Item("UnadjustedAmount") < 0, "color:red;", "") & "' />")
            Response.Write("</td>")

            ' Waived Amount
            Response.Write("<td nowrap colspan='4' width='8%' align='right' valign='top' class='BorderRightSilver BorderTopWhite BorderBottomSilver questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------


            Response.Write(" <tr><td class='NinePX' colspan='" & (22 + IIf(blnShowClaim, 2, 0)) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCurrencyConversionRate(ByVal strInvCurrID As String, ByVal strDNCurrID As String) As String
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            GetCurrencyConversionRate = Format(POFxn.GetCurrencyConversionRate(strInvCurrID, strDNCurrID), "0.00##")
        End Function
#End Region

#Region " Save Data "
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnHdrDirty, blnDtlDirty As Boolean
            Dim strDtlProwID As String
            strDtlProwID = ""
            Dim i As Integer

            ' -- Get Form Values to Datatables ----------------------------------------
            blnHdrDirty = GetCommissionReceiptHeader()
            blnDtlDirty = GetCommissionReceiptDetails()
            ' -------------------------------------------------------------------------

            ' -- Server Side Validation -----------------------------------------------
            '   - None -
            ' -------------------------------------------------------------------------

            '======== Save Data ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' -- Save Debit Note Header -----------------------------------------------
            If Trim(strpRowID) = "" Then
                strpRowID = CommonFxn.GenerateNewID("DNRcptHdr")
                strQry = "Insert into DNRcptHdr ( pRowID, LocID, AssociateTypeID, AssoID, CurrencyID, " & _
                    " RcptDt, RcptAmount, UnadjustedAmount, RcptRemarks, AutoCompute, " & _
                    " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt, TaxAmount,NetAmount,PaymentModeID,PMRefNo,PMBankNo,PMTranxDate)" & _
                    " values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(dtHdr.Rows(0).Item("AssociateTypeID")) & "', " & _
                    " '" & Trim(dtHdr.Rows(0).Item("AssoID")) & "', " & _
                    " '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'," & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RcptDt"), intDtFormat), intDtFormat) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("RcptAmount")) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("UnadjustedAmount")) & ", " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("RcptRemarks")), "'", "''") & "', " & _
                    " " & Val(dtHdr.Rows(0).Item("AutoCompute")) & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "', getDate(),'" & CommonFxn.User.ID & "', getDate(), " & IIf(Val(Request("txtVPOTotalTax")) = 0, "NULL", Val(Request("txtVPOTotalTax"))) & ",'" & (Val(Request("txtValueTotalAmount"))) & "','" & Trim(dtHdr.Rows(0).Item("PaymentModeID")) & "','" & Trim(dtHdr.Rows(0).Item("PMRefNo")) & "','" & Trim(dtHdr.Rows(0).Item("PMBankNo")) & "'," & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PMTranxDate"), intDtFormat), intDtFormat) & ") "
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "DNRcptHdr") < 0 Then
                    ErrorCode2Msg("Could not Insert the  Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            ElseIf blnHdrDirty Then
                strQry = " Update DNRcptHdr set " & _
                    " CurrencyID = '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'," & _
                    " RcptDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RcptDt"), intDtFormat), intDtFormat) & ", " & _
                    " RcptAmount = " & Val(dtHdr.Rows(0).Item("RcptAmount")) & ", " & _
                    " UnadjustedAmount = " & Val(dtHdr.Rows(0).Item("UnadjustedAmount")) & ", " & _
                    " RcptRemarks = '" & Replace(Trim(dtHdr.Rows(0).Item("RcptRemarks")), "'", "''") & "', " & _
                    " AutoCompute = " & Val(dtHdr.Rows(0).Item("AutoCompute")) & ", " & _
                    " PaymentModeID = '" & Trim(dtHdr.Rows(0).Item("PaymentModeID")) & "', " & _
                    " PMRefNo = '" & Trim(dtHdr.Rows(0).Item("PMRefNo")) & "', " & _
                    " PMBankNo = '" & Trim(dtHdr.Rows(0).Item("PMBankNo")) & "', " & _
                    " PMTranxDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PMTranxDate"), intDtFormat), intDtFormat) & ", " & _
                    " recUser='" & Trim(CommonFxn.User.ID) & "', recdt=getDate(),TaxAmount=" & IIf(Val(Request("txtVPOTotalTax")) = 0, "NULL", Val(Request("txtVPOTotalTax"))) & ",NetAmount='" & (Val(Request("txtValueTotalAmount"))) & "'" & _
                    " Where pRowID = '" & Trim(strpRowID) & "' "
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "DNRcptHdr") < 0 Then
                    ErrorCode2Msg("Could not Update Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If

            End If
            ' -------------------------------------------------------------------------

            ' -- Save Invoice Details -------------------------------------------------
            If Not SaveCommissionReceiptDetails(strpRowID) Then
                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            'Tax Calculation Insert Update----------------------------------------------------------
            If TaxStatus = True Then
                If Get_TaxCalculation(strpRowID) Then
                    If Not Save_TaxCalculation(strpRowID) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Save Tax Details !!")
                    End If
                End If
            End If
            'Tax Calculation Insert Update----------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            '==============================================================================================

            ErrorCode2Msg("")
            LoadDataTables()
            blnRefresh = True
        End Sub
        Private Function Get_TaxCalculation(ByVal strpRowIDHdr As String) As Boolean
            Dim A As Integer
            Dim sTaxStr, sMainArr(), sSubArr() As String
            Dim dr(), Ndr As DataRow : Dim blnDirty As Boolean
            sTaxStr = ""
            sTaxStr = Trim(Request("hdSave_" & strTaxesCalculation & ""))
            If sTaxStr = "" Then Return False
            sMainArr = Split(sTaxStr, "|")
            For A = 0 To sMainArr.Length - 1
                If sMainArr(A) = "" Then Continue For
                sSubArr = sMainArr(A).Split("~")
                If sSubArr.Length < 6 Then Continue For
                dr = dt_TaxCalculation.Select("Row_ID = '" & sSubArr(1) & "'")
                If dr.Length < 1 Then
                    Ndr = dt_TaxCalculation.NewRow()
                    Ndr("Row_ID") = "N_W" & A

                    Ndr("InvoiceHdrID") = strpRowIDHdr
                    Ndr("TaxHeadID") = Trim(sSubArr(2))
                    Ndr("SeqNo") = A + 1
                    Ndr("TaxFormulaType") = Val(sSubArr(3))
                    Ndr("TaxFormulaValue") = Val(sSubArr(4))
                    Ndr("TaxCalculateValue") = Val(sSubArr(5))
                    Ndr("recEnable") = Val(sSubArr(0))
                    Ndr("recDirty") = 1
                    dt_TaxCalculation.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SeqNo") = A + 1
                    dr(0).Item("TaxFormulaType") = Val(sSubArr(3))
                    dr(0).Item("TaxFormulaValue") = Val(sSubArr(4))
                    dr(0).Item("TaxCalculateValue") = Val(sSubArr(5))
                    dr(0).Item("recEnable") = Val(sSubArr(0))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If


            Next

            Return blnDirty
        End Function
        Private Function Save_TaxCalculation(ByVal sInvoiceHdrID As String) As Boolean
            Dim i, IsSelected As Integer
            Dim strQry, str_RowID, str_RowType, str_TaxRowID As String

            For i = 0 To dt_TaxCalculation.Rows.Count - 1
                str_RowID = Trim(dt_TaxCalculation.Rows(i).Item("Row_ID"))
                IsSelected = Val(dt_TaxCalculation.Rows(i).Item("recEnable"))
                If str_RowID.Length > 3 Then
                    str_RowType = str_RowID.Substring(0, 3)
                Else
                    str_RowType = "N_W"
                End If

                If str_RowType = "N_W" Then
                    If IsSelected < 1 Then Continue For
                    str_TaxRowID = CommonFxn.GenerateNewID("CommisionRecieptTaxCalculation")
                    strQry = "Insert into CommisionRecieptTaxCalculation (pRowID, LocID, InvoiceHdrID,TaxHeadID, SeqNo,TaxFormulaType,TaxFormulaValue,TaxCalculateValue, " & _
                       " recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                       " Values( '" & str_TaxRowID & "', " & _
                       " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                       " '" & sInvoiceHdrID & "'," & _
                       " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadID")) & "'," & _
                       " " & Val(dt_TaxCalculation.Rows(i).Item("SeqNo")) & ", " & _
                       " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaType")) & "', " & _
                       " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaValue")) & "', " & _
                        " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxCalculateValue")) & "', " & _
                       " 1, 1, getDate()," & _
                       " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Tax Calculation Head!")
                        Return False
                    End If
                Else
                    str_TaxRowID = Trim(dt_TaxCalculation.Rows(i).Item("Row_ID"))
                    If IsSelected = 1 Then

                        If dt_TaxCalculation.Rows(i).Item("recDirty") < 1 Then Continue For

                        strQry = "Update CommisionRecieptTaxCalculation Set " & _
                            " SeqNo = " & dt_TaxCalculation.Rows(i).Item("SeqNo") & ", " & _
                            " TaxFormulaType = " & dt_TaxCalculation.Rows(i).Item("TaxFormulaType") & ", " & _
                            " TaxFormulaValue = " & dt_TaxCalculation.Rows(i).Item("TaxFormulaValue") & ", " & _
                            " TaxCalculateValue = " & dt_TaxCalculation.Rows(i).Item("TaxCalculateValue") & ", " & _
                            " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(InvoiceHdrID,'') = '" & sInvoiceHdrID & "'" & _
                            " And pRowID ='" & Trim(str_TaxRowID) & "' "


                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Tax Calculation Head!")
                            Return False
                        End If

                    Else
                        strQry = "Delete From CommisionNoteTaxCalculation  Where Isnull(InvoiceHdrID,'') = '" & sInvoiceHdrID & "' And pRowID ='" & Trim(str_TaxRowID) & "'  "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete Tax Calculation Head!")
                            Return False
                        End If

                    End If


                End If

            Next
            Return True
        End Function
        Private Function GetCommissionReceiptHeader() As Boolean
            Dim blnDirty As Boolean

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RcptDt", Trim(Request("txtRcptDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RcptAmount", Val(Request("txtRcptAmount")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "UnadjustedAmount", Val(Request("txtDtlTotalUnadjustedAmount")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RcptRemarks", Trim(Request("txtRcptRemarks")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AutoCompute", Val(Request("chkAutoCompute")), blnDirty)

            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CurrencyID", Trim(cboCurrency.SelectedValue), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CurrencyID", Trim(Request("hdCurrencyID")), blnDirty)

            'Payment Mode
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaymentModeID", Trim(Request("hdPaymentModeID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PMRefNo", Trim(Request("txtRefNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PMBankNo", Trim(Request("txtBankName")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PMTranxDate", Trim(Request("txtTransDate")), blnDirty, "D")

            GetCommissionReceiptHeader = blnDirty
        End Function
        Private Sub ErrorCode2Msg(ByVal str0ErrCode As String)
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Get & Save Debit Note & Invoice Details "
        Private Function SaveCommissionReceiptDetails(ByVal strRcptHdrID As String) As Boolean
            Dim i As Integer
            Dim strNewRowID As String
            ' -- Save Invoice Details -------------------------------------------------
            strNewRowID = ""
            For i = 0 To dtInvDtl.Rows.Count - 1
                If Trim(dtInvDtl.Rows(i).Item("DNRcptDtlID")) = "" Then
                    If Val(dtInvDtl.Rows(i).Item("RcptAmount")) + Val(dtInvDtl.Rows(i).Item("WaivedAmount")) > 0 Then    ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("DNRcptDtl")
                        strQry = " Insert into DNRcptDtl (pRowID, LocID, RcptHdrID, DNDtlID, " & _
                            " CurrConv, RcptAmount, WaivedAmount, WaiveReasonID, Remarks, recAddUser, recUser) " & _
                            " Values('" & Trim(strNewRowID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strRcptHdrID) & "', '" & Trim(dtInvDtl.Rows(i).Item("DNDtlID")) & "', " & _
                            " " & Val(dtInvDtl.Rows(i).Item("CurrConv")) & ", " & _
                            " " & Val(dtInvDtl.Rows(i).Item("RcptAmount")) & ", " & _
                            " " & Val(dtInvDtl.Rows(i).Item("WaivedAmount")) & ", " & _
                            " " & IIf(Trim(dtInvDtl.Rows(i).Item("WaiveReasonID")) = "", "null", "'" & Trim(dtInvDtl.Rows(i).Item("WaiveReasonID")) & "'") & ", " & _
                            " '" & Replace(Trim(dtInvDtl.Rows(i).Item("Remarks")), "'", "''") & "', " & _
                            " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' ) "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert Invoice " & Trim(dtInvDtl.Rows(i).Item("InvNo")) & " in Receipt Details.")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtInvDtl.Rows(i).Item("RcptAmount")) + Val(dtInvDtl.Rows(i).Item("WaivedAmount")) > 0 Then    ' Update
                        If Val(dtInvDtl.Rows(i).Item("recDirty")) > 0 Then
                            strQry = " Update DNRcptDtl set " & _
                                " CurrConv = " & Val(dtInvDtl.Rows(i).Item("CurrConv")) & ", " & _
                                " RcptAmount = " & Val(dtInvDtl.Rows(i).Item("RcptAmount")) & ", " & _
                                " WaivedAmount = " & Val(dtInvDtl.Rows(i).Item("WaivedAmount")) & ", " & _
                                " WaiveReasonID = " & IIf(Trim(dtInvDtl.Rows(i).Item("WaiveReasonID")) = "", "null", "'" & Trim(dtInvDtl.Rows(i).Item("WaiveReasonID")) & "'") & ", " & _
                                " Remarks = '" & Replace(Trim(dtInvDtl.Rows(i).Item("Remarks")), "'", "''") & "', " & _
                                " recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                                " Where pRowID = '" & Trim(dtInvDtl.Rows(i).Item("DNRcptDtlID")) & "' " & _
                                "          And DNDtlID = '" & Trim(dtInvDtl.Rows(i).Item("DNDtlID")) & "' " & _
                                "          And RcptHdrID = '" & Trim(strRcptHdrID) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not update Invoice " & Trim(dtInvDtl.Rows(i).Item("InvNo")) & " in Receipt Details.")
                                Return False
                            End If
                        End If
                    Else                                                    ' Remove
                        strQry = " Delete DNRcptDtl " & _
                            " Where pRowID = '" & Trim(dtInvDtl.Rows(i).Item("DNRcptDtlID")) & "' " & _
                            "          And DNDtlID = '" & Trim(dtInvDtl.Rows(i).Item("DNDtlID")) & "' " & _
                            "          And RcptHdrID = '" & Trim(strRcptHdrID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not remove Invoice " & Trim(dtInvDtl.Rows(i).Item("InvNo")) & " from Receipt Details.")
                            Return False
                        End If
                    End If
                End If
            Next
            ' -------------------------------------------------------------------------

            ' --- Close Commission Note if fully received, for Divine, 09 June'16, By Mohit -----
            If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~83~02") > 0 Then
                Dim dr(), dr1(), dr2() As DataRow
                Dim DNHdrID, strErrMsg As String
                DNHdrID = ""

                ' Get all selected rows
                dr = dtInvDtl.Select("RcptAmount + WaivedAmount > 0 And DNStatus <> '65'")

                For i = 0 To dr.Length - 1
                    If DNHdrID <> Trim(dr(i).Item("DNHdrID")) Then
                        DNHdrID = Trim(dr(i).Item("DNHdrID"))
                        dr1 = dtInvDtl.Select("DNHdrID = '" & DNHdrID & "'")
                        dr2 = dtInvDtl.Select("DNHdrID = '" & DNHdrID & "' And DNAmount <= RcptAmount + WaivedAmount + RecdTDinDNCurrency")
                        If dr1.Length = dr2.Length Then ' All Invoice Commission are fully received

                            ' ----- Close Commission Note ---------------------------------
                            strErrMsg = POFxn.SaveDebitNoteStatus(DNHdrID, "65")
                            If Trim(strErrMsg) <> "" Then
                                ErrorCode2Msg(strErrMsg)
                                Return False
                            End If
                            ' -------------------------------------------------------------
                        End If
                    End If
                Next
            End If
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Private Function GetCommissionReceiptDetails() As Boolean
            Dim arr(), arrRow() As String
            Dim intCounter As Integer
            Dim drDtl() As DataRow

            If Trim(Request("hdSaveInvDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdSaveInvDtl")), "~")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "|")
                If arr.Length < 8 Then ReDim Preserve arr(7)
                drDtl = dtInvDtl.Select("DNDtlID='" & Trim(arr(1)) & "' ")

                If drDtl.Length > 0 Then
                    If drDtl(0).Item("CurrConv") <> Val(arr(2)) _
                            Or drDtl(0).Item("RcptAmount") <> Val(arr(3)) _
                            Or drDtl(0).Item("WaivedAmount") <> Val(arr(5)) _
                            Or drDtl(0).Item("WaiveReasonID") <> Trim(arr(6)) _
                            Or drDtl(0).Item("Remarks") <> Trim(arr(7)) Then

                        drDtl(0).Item("CurrConv") = Val(arr(2))
                        drDtl(0).Item("RcptAmount") = Val(arr(3))
                        drDtl(0).Item("WaivedAmount") = Val(arr(5))
                        drDtl(0).Item("WaiveReasonID") = Trim(arr(6))
                        drDtl(0).Item("Remarks") = Trim(arr(7))

                        drDtl(0).Item("recDirty") = 1
                        GetCommissionReceiptDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#End Region

#Region " Update Status "
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancel.ServerClick, btnHold.ServerClick, btnRework.ServerClick
            Dim strErrMsg As String
            strErrMsg = POFxn.SaveCommissionReceiptStatus(strpRowID, IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", IIf(UCase(sender.id) = "BTNHOLD", "20", "00"))))
            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If

            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables()
            blnRefresh = True
        End Sub
#End Region

#Region " Delete Commission Receipt "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strTemp As String
            strTemp = POFxn.RemoveCommissionReceipt(strpRowID)
            ErrorCode2Msg(strTemp)
            intCloseMe = IIf(Trim(strTemp) <> "", 0, 1)
            blnRefresh = intCloseMe = 1
        End Sub
#End Region

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.CommissionReceiptEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("CreditNoteTaxCalculation", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/DebitNote/Scripts/CreditNoteTaxCalculation.js")
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            sbScript.Append(" InitJS('COMMISSIONRECEIPTENTRY', CommissionReceiptEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            'Payment Mode By DK(24June15)
            sbScript.Append(BuildClientSideScript_PaymentMode() & vbNewLine)


            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------
            Dim scrpt1 As String = BuildClientSideScript_TaxCalcultion()
            sbScript.Append(scrpt1 & " " & vbNewLine)
            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
        Protected Function BuildClientSideScript_TaxCalcultion() As String
            Dim i As Integer
            Dim strSomeScript, sPaymentModeArray, sPaymentModeValidation As String

            strSomeScript = "" : sPaymentModeValidation = "" : sPaymentModeArray = ""

            ' --- Put Data --------------------------------------------------------------------------------- 

            strSomeScript = "SetVPOCalculationVar('" & strVPOTypeID & "','" & strTaxesCalculation & "','" & sPaymentModeArray & "','" & sPaymentModeValidation & "');" & vbNewLine

            If IsNothing(dt_TaxCalculation) Then Return ""
            If dt_TaxCalculation.Rows.Count > 0 Then
                For i = 0 To dt_TaxCalculation.Rows.Count - 1
                    strSomeScript &= "Section_Add('" & strTaxesCalculation & "',5,1,0, " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("recEnable")) & ", " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("Row_ID")) & "', " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadID")) & "', " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadName")) & "', " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaType")) & ", " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaValue")) & ", " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxCalculateValue")) & " " _
               & " );" & vbNewLine
                Next
            End If
            'For Grand Total
            strSomeScript &= "function CalculateAmount() { " & vbNewLine
            strSomeScript &= "var amt = 0; " & vbNewLine
            strSomeScript &= "var i, str = 0, Amount= 0; " & vbNewLine
            ' strSomeScript &= "for (i = 0; i < " & dtInvDtl.Rows.Count & " ; i++) { " & vbNewLine
            strSomeScript &= "   amt = getNumeric(GetValueByID('txtDtlTotalRcvdAmount')); " & vbNewLine
            ' strSomeScript &= "   alert(amt); " & vbNewLine
            strSomeScript &= "   Amount = Amount + getNumeric(amt); " & vbNewLine
            'strSomeScript &= "   alert(Amount); " & vbNewLine
            ' strSomeScript &= "} " & vbNewLine
            strSomeScript &= "SetValueByID('txtTotalCost', '', getNumeric(Amount.toFixed(2))); " & vbNewLine
            If TaxStatus = False Then
                strSomeScript &= "SetValueByID('txtValueTotalAmount', '', getNumeric(Amount.toFixed(2))); " & vbNewLine
            End If
            strSomeScript &= "return true; " & vbNewLine
            strSomeScript &= "} " & vbNewLine
            strSomeScript &= "CalculateAmount();" & vbNewLine
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            'strSomeScript &= "Material_01_SetIndex(Material_01_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_PaymentMode() As String
            ' Payment Mode Divine Customization By DK(24June15)
            Dim sPaymentModeArray, sPaymentModeValidation, JSScript As String
            sPaymentModeArray = "" : sPaymentModeValidation = "" : JSScript = ""
            If Not IsNothing(dt_PaymentMode) Then
                For i = 0 To dt_PaymentMode.Rows.Count - 1
                    If sPaymentModeArray <> "" Then sPaymentModeArray &= "|"
                    If sPaymentModeValidation <> "" Then sPaymentModeValidation &= "|"
                    sPaymentModeArray &= FrontObject.FixJSText(Trim(dt_PaymentMode.Rows(i).Item("Descr"))) & "~"
                    sPaymentModeArray &= Trim(dt_PaymentMode.Rows(i).Item("ID"))
                    sPaymentModeValidation &= FrontObject.FixJSText(Trim(dt_PaymentMode.Rows(i).Item("Descr"))) & "~"
                    sPaymentModeValidation &= Trim(dt_PaymentMode.Rows(i).Item("ID")) & "~"
                    sPaymentModeValidation &= Val(dt_PaymentMode.Rows(i).Item("Numval1")) & "~"
                    sPaymentModeValidation &= Val(dt_PaymentMode.Rows(i).Item("Numval2")) & "~"
                    sPaymentModeValidation &= Val(dt_PaymentMode.Rows(i).Item("Numval3")) & "~"
                Next
            End If
            JSScript &= " var PaymentModeList,PaymentModeValidation;  " & vbNewLine
            JSScript &= " PaymentModeList='" & sPaymentModeArray & "'; " & vbNewLine
            JSScript &= " PaymentModeValidation='" & sPaymentModeValidation & "'; " & vbNewLine
            JSScript &= "  FillComboStringByID('cboPaymentMode', PaymentModeList, 'hdPaymentModeID', '-Select Payment Mode-'); " & vbNewLine
            JSScript &= " function PMValidationMethod() { " & vbNewLine

            JSScript &= " var GetPaymentMode=GetValueByID('hdPaymentModeID'); " & vbNewLine

            JSScript &= " var PMMainArray=PaymentModeValidation.split('|'); " & vbNewLine

            JSScript &= " for(var i=0;i<PMMainArray.length;i++) { " & vbNewLine


            JSScript &= " var PMSubArray=PMMainArray[i].split('~'); " & vbNewLine

            JSScript &= " if(GetPaymentMode==PMSubArray[1]) { " & vbNewLine

            JSScript &= " var IsRef=getInteger(PMSubArray[2]); " & vbNewLine
            JSScript &= " var IsBank=getInteger(PMSubArray[3]); " & vbNewLine
            JSScript &= " var IsTranxDate=getInteger(PMSubArray[4]); " & vbNewLine

            JSScript &= " if(IsRef>0) { " & vbNewLine
            JSScript &= " SetAttributeByID('spnRefNO', '', 'visibility', 'visible'); " & vbNewLine
            JSScript &= " SetAttributeByID('txtRefNo', '', 'visibility', 'visible'); " & vbNewLine
            JSScript &= " } else { " & vbNewLine
            JSScript &= " SetAttributeByID('spnRefNO', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetAttributeByID('txtRefNo', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetValueByID('txtRefNo', '', ''); " & vbNewLine
            JSScript &= " } " & vbNewLine

            JSScript &= " if(IsBank>0) { " & vbNewLine
            JSScript &= " SetAttributeByID('spnBankName', '', 'visibility', 'visible'); " & vbNewLine
            JSScript &= " SetAttributeByID('txtBankName', '', 'visibility', 'visible'); " & vbNewLine
            JSScript &= " } else { " & vbNewLine
            JSScript &= " SetAttributeByID('spnBankName', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetAttributeByID('txtBankName', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetValueByID('txtBankName', '', ''); " & vbNewLine
            JSScript &= " } " & vbNewLine

            JSScript &= " if(IsTranxDate>0) { " & vbNewLine
            JSScript &= " SetAttributeByID('spnTranxDate', '', 'visibility', 'visible'); " & vbNewLine
            JSScript &= " SetAttributeByID('spnTxtTranDate', '', 'visibility', 'visible'); " & vbNewLine
            JSScript &= " } else { " & vbNewLine
            JSScript &= " SetAttributeByID('spnTranxDate', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetAttributeByID('spnTxtTranDate', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetValueByID('txtTransDate', '', ''); " & vbNewLine
            JSScript &= " } " & vbNewLine

            JSScript &= " } else {" & vbNewLine
            JSScript &= " SetAttributeByID('spnRefNO', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetAttributeByID('txtRefNo', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetAttributeByID('spnBankName', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetAttributeByID('txtBankName', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetAttributeByID('spnTranxDate', '', 'visibility', 'hidden'); " & vbNewLine
            JSScript &= " SetAttributeByID('spnTxtTranDate', '', 'visibility', 'hidden'); " & vbNewLine
            'JSScript &= " SetValueByID('txtRefNo', '', ''); " & vbNewLine
            'JSScript &= " SetValueByID('txtBankName', '', ''); " & vbNewLine
            'JSScript &= " SetValueByID('txtTransDate', '', ''); " & vbNewLine
            JSScript &= " } " & vbNewLine


            JSScript &= " } " & vbNewLine
            JSScript &= "" & vbNewLine
            JSScript &= "" & vbNewLine
            JSScript &= " } " & vbNewLine

            JSScript &= " function PM_ModeChange(cPaymentMode,hdPaymentMode) " & vbNewLine
            JSScript &= " { " & vbNewLine
            JSScript &= " SetComboBoxByID(cPaymentMode,hdPaymentMode); " & vbNewLine

            JSScript &= " PMValidationMethod(); " & vbNewLine
            JSScript &= " } " & vbNewLine

            JSScript &= "PMValidationMethod();" & vbNewLine
            Return JSScript
        End Function
#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region
#Region " Tab View Config "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Sub SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Int16)
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveTabConfig(strFormID, intNewSetting)
        End Sub
#End Region
    End Class
End Namespace