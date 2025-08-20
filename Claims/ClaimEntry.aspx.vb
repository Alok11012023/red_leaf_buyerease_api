Namespace BuyerEaseBH

    Partial Class ClaimEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtItemDtl, dtPODtl, dtInvDtl, dtAdjustDtl, dtPOCommitDtl, dtChequeDtl, dtBHAdjustDtl, dtBHChequeDtl, dtFormConfig As DataTable
        Public dr(), Ndr As DataRow
        Public strOptionID, strpRowID, strRemoveStatus, strQry, strAuditLog, strItemString As String
        Public intDtFormat, intMode, intCloseMe As Integer
        Public blnCanGenerate, blnRefresh, IsPOClaimEnabled As Boolean
        Dim intExShowNoShow As FrontCommon.FormContentShow

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(ClaimEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '------------------------------------------------------------------

            strOptionID = Trim(Request("OptionID"))

            strpRowID = IIf(Trim(Request("hdHdrRowID")) = "", Trim(Request("pRowID")), Trim(Request("hdHdrRowID")))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg("")
            Me.Title = "Claim"

            '' btnSubmit.Attributes.Add("onclick", "return callSubmit();")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("CLAIMENTRY")
            BuildClientSideScript()
        End Sub

#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean

            strQry = " Select Hdr.pRowID, " & _
            " ISNULL(Hdr.CustomerID,'') as CustomerID, ISNULL(Asso.DisplayName, '') as Customer, ISNULL(Asso.AssociateTypeID,'') as CustomerTypeID, " & _
              " ISNULL(Hdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName, '') as Vendor, ISNULL(Ven.AssociateTypeID,'') as VendorTypeID, " & _
              " ISNULL(Hdr.BuyerID, '') as BuyerID, " & _
              " Hdr.ClaimNo, Hdr.ClaimDt, ISNULL(Hdr.OwnNo, '') as OwnNo, ChqNo, ChqBank, ChqDt, " & _
              " ISNULL(Hdr.DepartmentID, '') as DepartmentID, " & _
              " ISNULL(Hdr.ClaimTypeID, '') as ClaimTypeID, ISNULL(Hdr.Currency, '') as Currency, " & _
              " ISNULL(Hdr.CustRefNoPO,'') as CustRefNoPO, " & _
              " ISNULL(Hdr.CustRefNoSamp, '') as CustRefNoSamp, " & _
              " CustRefNo = ISNULL((Case ISNULL(CustRefNoSamp, '') When '' Then (Select CustomerItemRef From POItemHdr Where pRowID = Hdr.CustRefNoPO) " & _
              "         Else (Select CustRefNo From SampleRqstHdr Where SampleRqstHdr.pRowID = Hdr.CustRefNoSamp) " & _
              "         End),''), " & _
              " Hdr.ClaimAmt, Hdr.ChqAmt, Hdr.OtherAmt, Hdr.Balance, " & _
              " Hdr.BHClaimAmt, Hdr.BHChqAmt, Hdr.BHOtherAmt, Hdr.BHBalance, " & _
              " Hdr.Remarks, DateAdd(ss," & CommonFxn.User.TimeDiff & ", Hdr.recAddDt) recAddDt, " & _
              " DateAdd(ss," & CommonFxn.User.TimeDiff & ", Hdr.recDt) recDt, " & _
              " ISNULL(um.UserName,'') As recUserName ," & _
              " (Select Count(*) from Enclosures e1 Where e1.ContextType = '69' And e1.ContextID = Hdr.pRowID) As EnclCount " & _
              " From ClaimHdr Hdr " & _
              " Left Join AssoHeader Asso On Asso.pRowID = Hdr.CustomerID " & _
              " Left Join AssoHeader Ven On Ven.pRowID = Hdr.VendorID " & _
              " Left Join UserMaster um On um.pUserID = Hdr.recUser " & _
              " Where Hdr.pRowID = '" & strpRowID & "' "
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " And Hdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
                'If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And Hdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " And Hdr.VendorID = '" & CommonFxn.User.ContactID & "' "
            End If

            '--------- Load Item details ------------------------------
            strQry &= " " & Chr(253) & " " & _
                " Select Itm.pRowID, Itm.ClaimHdrID, ISNULL(Itm.CustRefNoPO,'') as CustRefNoPO, ISNULL(Itm.CustRefNoSamp, '') as CustRefNoSamp, " & _
                " CustRefNo = ISNULL((Case ISNULL(CustRefNoSamp, '') When '' Then (Select CustomerItemRef From POItemHdr Where pRowID = Itm.CustRefNoPO) " & _
                "         Else (Select CustRefNo From SampleRqstHdr Where SampleRqstHdr.pRowID = Itm.CustRefNoSamp) " & _
                "         End),''), ISNULL(DefaultImageRowID, '') As DefaultImageRowID, " & _
                " 0 as recDirty, 1 as IsSelected " & _
                " From ClaimItemDtl Itm " & _
                " Where ClaimHdrID = '" & strpRowID & "' "

            '--------- Load PO details ------------------------------
            strQry &= " " & Chr(253) & " " & _
                " Select PO.pRowID, PO.ClaimHdrID, PO.POID, " & _
                " BuyerPONo = (Case ISNULL(POHdr.BuyerPONo, '') When '' Then ISNULL(POHdr.IIPONo, '') Else ISNULL(POHdr.BuyerPONo, '') End) " & _
                                            " + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END), " & _
                " PODt = (case ISNULL(POHdr.BuyerPONo, '') when '' then POHdr.ReciptDate else POHdr.BuyerPODt end ), " & _
                " ISNULL(TeamHdr.TeamDescr,'') as TeamDescr, " & _
                " 0 as recDirty, 1 as IsSelected " & _
                " From ClaimPODtl PO " & _
                " Left Join POHdr On POHdr.pRowID = PO.POID " & _
                " Left Join TeamHdr On TeamHdr.pRowID = POHdr.TeamID " & _
                " Where ClaimHdrID = '" & strpRowID & "' "

            '--------- Load Invoice Details ------------------------------
            strQry &= " " & Chr(253) & " " & _
                " Select Inv.pRowID, Inv.ClaimHdrID, Inv.InvID, " & _
                " InvNo, InvDt, ISNULL(Hdr.vPaid, 0) as vPaid, " & _
                " Hdr.PayDt as PayDt, " & _
                " 0 as recDirty, 1 as IsSelected " & _
                " From ClaimInv Inv " & _
                " Left Join InvoiceHdr Hdr On Hdr.pRowID = Inv.InvID " & _
                " Where ClaimHdrID = '" & strpRowID & "' "

            '--------- Load Adjustment Details ------------------------------
            strQry &= " " & Chr(253) & " " & _
                " Select CDtl.pRowID, CDtl.ClaimHdrID, CDtl.InvID, " & _
                " ISNULL(Hdr.InvNo,'') as InvNo, Hdr.InvDt, " & _
                " ISNULL(Hdr.vInvoiceValue, 0) as vInvoiceValue, ISNULL(Hdr.vPaid, 0) as vPaid, " & _
                " Hdr.PayDt as PayDt, " & _
                " VHdr.ActETD as SailedDt, " & _
                " PreviousClaim = ISNULL((Select Sum(AdjustNow) From ClaimadjustDtl Where ClaimHdrID <> '" & strpRowID & "' and InvID = CDtl.InvID), 0), " & _
                " AdjustNow, 0 as recDirty, 1 as IsSelected " & _
                " From ClaimadjustDtl CDtl " & _
                " Left Join InvoiceHdr Hdr On Hdr.pRowID = CDtl.InvID " & _
                " Left Join VesselAWBDtl Awb On Hdr.AwbNo = Awb.pRowID " & _
                " Left Join VesselHeader VHdr On VhDr.pRowID = Awb.VesselHdrID " & _
                " Where ClaimHdrID = '" & strpRowID & "' "

            '--------- Load Cheque Details ------------------------------
            strQry &= " " & Chr(253) & " " & _
                " Select Chq.pRowID, Chq.ClaimHdrID, Chq.ChqNo, Chq.ChqAmt, Chq.ChqBank,  Chq.ChqDt, " & _
                " 0 as recDirty, 1 as IsSelected " & _
                " From ClaimChequeDtl Chq " & _
                " Where ClaimHdrID = '" & strpRowID & "' And recType = 0 "

            '--------- Load SELF Adjustment Details ------------------------
            strQry &= " " & Chr(253) & " " & _
                " Select CDtl.pRowID, CDtl.ClaimHdrID, CDtl.DNDtlID, " & _
                " DNDtl.DNHdrID, ISNULL(DNHdr.DNNo,'') as DNNo, ISNULL(DNHdr.DNRefNo,'') as DNRefNo, DNHdr.DNDt, " & _
                " DNDtl.InvHdrID, ISNULL(iHdr.InvNo,'') as InvNo, iHdr.InvDt, " & _
                " " & _
                " ISNULL(DNDtl.DNAmount, 0) as DNAmount, " & _
                " PreviousClaim = ISNULL((Select Sum(AdjustNow) From ClaimBHAdjustDtl Where ClaimHdrID <> '" & strpRowID & "' and DNDtlID = CDtl.DNDtlID), 0), " & _
                " RecdTD = ISNULL((Select SUM( (DNRcptDtl.RcptAmount+DNRcptDtl.WaivedAmount) / (Case When DNRcptDtl.CurrConv > 0 Then DNRcptDtl.CurrConv Else 1 End) ) " & _
                "            From DNRcptDtl " & _
                "            Inner Join DNRcptHdr on DNRcptHdr.pRowID = DNRcptDtl.RcptHdrID And DNRcptHdr.Status <> 50 " & _
                "            Where DNRcptDtl.DNDtlID = DNDtl.pRowID),0), " & _
                " " & _
                " CDtl.AdjustNow, 0 as recDirty, 1 as IsSelected " & _
                " From ClaimBHAdjustDtl CDtl " & _
                " Left Join DNDtl On DNDtl.pRowID = CDtl.DNDtlID " & _
                " Left Join DNHdr On DNHdr.pRowID = DNDtl.DNHdrID " & _
                " Left Join InvoiceHdr iHdr On iHdr.pRowID = DNDtl.InvHdrID " & _
                " Left Join VesselAWBDtl Awb On Awb.pRowID = iHdr.AWBNo " & _
                " Left Join VesselHeader VHdr On VhDr.pRowID = Awb.VesselHdrID " & _
                " Where ClaimHdrID = '" & strpRowID & "' "

            '--------- Load SELF Cheque Details --------------------------
            strQry &= " " & Chr(253) & " " & _
                " Select Chq.pRowID, Chq.ClaimHdrID, Chq.ChqNo, Chq.ChqAmt, Chq.ChqBank,  Chq.ChqDt, " & _
                " 0 as recDirty, 1 as IsSelected " & _
                " From ClaimChequeDtl Chq " & _
                " Where ClaimHdrID = '" & strpRowID & "' And recType = 1 "

            '--------- Load PO Adjustment Details -------------------------
            strQry &= " " & Chr(253) & " " & _
                " SELECT DISTINCT CDtl.pRowID, CDtl.ClaimHdrID, CDtl.POID, " & _
                " BuyerPONo = (Case ISNULL(Hdr.BuyerPONo, '') When '' Then ISNULL(Hdr.IIPONo, '') Else ISNULL(Hdr.BuyerPONo, '') End) " & _
                "   + (CASE ISNULL(Hdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(Hdr.RevisionNumber,'') END), " & _
                " BuyerPODt = (CASE ISNULL(Hdr.BuyerPONo, '') WHEN '' THEN Hdr.ReciptDate ELSE Hdr.BuyerPODt END ), " & _
                " ConfirmDelDt = (Select Max(POSet1.ConfirmDelDt) From POItemHdr POSet1 where POSet1.POID = POSet.POID ), Hdr.vPOValue, " & _
                " PreviousClaim = ISNULL((Select Sum(CommitNow) From ClaimPOCommitmentDtl Where ClaimHdrID <> '" & strpRowID & "' and POID = CDtl.POID), 0),  " & _
                " CDtl.CommitNow, 0 as recDirty, 1 as IsSelected  " & _
                " " & _
                " FROM ClaimPOCommitmentDtl CDtl  " & _
                " INNER JOIN POHdr Hdr On Hdr.pRowID = CDtl.POID  " & _
                " INNER JOIN POItemHdr POSet On POSet.POID = Hdr.pRowID " & _
                " WHERE ClaimHdrID = '" & strpRowID & "' "

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            dtItemDtl = DataSet.Tables(1)
            dtPODtl = DataSet.Tables(2)
            dtInvDtl = DataSet.Tables(3)
            dtAdjustDtl = DataSet.Tables(4)
            dtChequeDtl = DataSet.Tables(5)
            dtBHAdjustDtl = DataSet.Tables(6)
            dtBHChequeDtl = DataSet.Tables(7)
            dtPOCommitDtl = DataSet.Tables(8)

            If dtHdr.Rows.Count = 0 Then
                intMode = 1
                Ndr = dtHdr.NewRow()
                Ndr.Item("pRowID") = ""
                Ndr.Item("CustomerID") = ""
                Ndr.Item("Customer") = ""
                Ndr.Item("CustomerTypeID") = ""
                Ndr.Item("VendorID") = ""
                Ndr.Item("Vendor") = ""
                Ndr.Item("VendorTypeID") = ""
                Ndr.Item("BuyerID") = ""
                Ndr.Item("DepartmentID") = ""
                Ndr.Item("ClaimTypeID") = ""
                Ndr.Item("Currency") = ""
                Ndr.Item("CustRefNoPO") = ""
                Ndr.Item("CustRefNoSamp") = ""
                Ndr.Item("ClaimNo") = ""
                Ndr.Item("ChqNo") = ""
                Ndr.Item("ChqBank") = ""

                Ndr.Item("ClaimAmt") = 0
                Ndr.Item("ChqAmt") = 0
                Ndr.Item("OtherAmt") = 0
                Ndr.Item("Balance") = 0

                Ndr.Item("BHClaimAmt") = 0
                Ndr.Item("BHChqAmt") = 0
                Ndr.Item("BHOtherAmt") = 0
                Ndr.Item("BHBalance") = 0

                Ndr.Item("Remarks") = ""
                Ndr.Item("OwnNo") = ""
                dtHdr.Rows.Add(Ndr)
                If CommonFxn.User.ContactType = 1 Then      ' Customer
                    dtHdr.Rows(0).Item("CustomerID") = Trim(CommonFxn.User.ContactID)
                    dtHdr.Rows(0).Item("Customer") = Trim(CommonFxn.User.ContactName)
                    dtHdr.Rows(0).Item("CustomerTypeID") = "01"
                ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
                    dtHdr.Rows(0).Item("VendorID") = Trim(CommonFxn.User.ContactID)
                    dtHdr.Rows(0).Item("Vendor") = Trim(CommonFxn.User.ContactName)
                    dtHdr.Rows(0).Item("VendorTypeID") = "02"
                End If
            Else
                If Trim(dtHdr.Rows(0).Item("Currency")) = "" Then
                    strQry = " Select ISNULL(CurrencyID, '') CurrencyID From AssoHeader Where pRowID = '" & dtHdr.Rows(0).Item("CustomerID") & "'"
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count > 0 Then dtHdr.Rows(0).Item("Currency") = DataSet.Tables(0).Rows(0).Item(0)
                End If
                '----- Audit Log --------------------------------------------------
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                '------------------------------------------------------------------
            End If

            ''----- Check Mode -------------------------------------------------
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            If intMode = 0 Then If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") Then Return False
            'IsPOClaimEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~61")) > 0
            'IsPOClaimEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~61")) > 0
            ''------------------------------------------------------------------

            ''------------------------------------------------------------------
            ''------------------------------------------------------------------

            btnSubmit.Visible = intMode > 0
            Return True

        End Function
#End Region

#Region " Client side Functions - called via AJAX "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetPreviousClaimAmount(ByVal strThisClaimID As String, ByVal strInvoiceID As String) As String
            Dim strQry As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ' -- Get Previous Claims -------------------------------------
            strQry = "Select ISNULL(Sum(AdjustNow), 0) as PreviousClaimAmt From ClaimAdjustDtl " & _
               " Where pRowID <> '" & strThisClaimID & "' " & _
               "        And InvID = '" & strInvoiceID & "' "
            DataSet = CommonFxn.GetData(strQry)

            If DataSet.Tables(0).Rows.Count = 0 Then
                Return "0"
            Else
                Return Format(DataSet.Tables(0).Rows(0).Item("PreviousClaimAmt"), "##0.##")
            End If

        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetInvoiceClaim(ByVal strInvoiceID As String) As String
            Dim strQry As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ' -- Get Invoice Claims -------------------------------------

            strQry = " Select ISNULL(Hdr.InvNo,'') as InvNo, Hdr.InvDt, " & _
               " VHdr.ActETD as SailedDt, " & _
               " ISNULL(Hdr.vInvoiceValue, 0) as vInvoiceValue, ISNULL(Hdr.vPaid, 0) as vPaid, " & _
               " Hdr.PayDt as PayDt, " & _
               " PreviousClaim = ISNULL((Select Sum(AdjustNow) From ClaimadjustDtl Where InvID = Hdr.pRowID), 0) " & _
               " " & _
               " From  InvoiceHdr Hdr " & _
               " Left Join VesselAWBDtl Awb On Hdr.AwbNo = Awb.pRowID " & _
               " Left Join VesselHeader VHdr On VhDr.pRowID = Awb.VesselHdrID " & _
               " Where Hdr.pRowID = '" & Trim(strInvoiceID) & "' "

            DataSet = CommonFxn.GetData(strQry)

            strQry = Replace(Trim(DataSet.Tables(0).Rows(0).Item("InvNo")), "'", "&#39;") & _
                "|" & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(0).Item("InvDt")) & _
                "|" & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(0).Item("SailedDt")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("vInvoiceValue")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("vPaid")) & _
                "|" & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(0).Item("PayDt")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("PreviousClaim")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("vInvoiceValue") - DataSet.Tables(0).Rows(0).Item("vPaid") - DataSet.Tables(0).Rows(0).Item("PreviousClaim"))


            Return strQry
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetPreviousBHClaimAmount(ByVal strThisClaimID As String, ByVal strDNDtlID As String) As String
            Dim strQry As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ' -- Get Previous Claims -------------------------------------
            strQry = " Select DNDtl.pRowID As DNDtlID, " & _
                " DNDtl.DNHdrID, ISNULL(DNHdr.DNNo,'') as DNNo, ISNULL(DNHdr.DNRefNo,'') as DNRefNo, DNHdr.DNDt, " & _
                " DNDtl.InvHdrID, ISNULL(iHdr.InvNo,'') as InvNo, iHdr.InvDt, " & _
                " " & _
                " ISNULL(DNDtl.DNAmount, 0) as DNAmount, " & _
                " PreviousClaim = ISNULL((Select Sum(AdjustNow) From ClaimBHAdjustDtl Where DNDtlID = DNDtl.pRowID), 0), " & _
                " RecdTD = ISNULL((Select SUM( (DNRcptDtl.RcptAmount+DNRcptDtl.WaivedAmount) / (Case When DNRcptDtl.CurrConv > 0 Then DNRcptDtl.CurrConv Else 1 End) ) " & _
                "            From DNRcptDtl " & _
                "            Inner Join DNRcptHdr on DNRcptHdr.pRowID = DNRcptDtl.RcptHdrID And DNRcptHdr.Status <> 50 " & _
                "            Where DNRcptDtl.DNDtlID = DNDtl.pRowID),0) " & _
                " From DNDtl " & _
                " Inner Join DNHdr On DNHdr.pRowID = DNDtl.DNHdrID " & _
                " Inner Join InvoiceHdr iHdr On iHdr.pRowID = DNDtl.InvHdrID " & _
                " Where DNDtl.pRowID = '" & strDNDtlID & "' "

            DataSet = CommonFxn.GetData(strQry)

            If DataSet.Tables(0).Rows.Count = 0 Then Return ""

            strQry = Trim(DataSet.Tables(0).Rows(0).Item("DNHdrID")) & _
                "|" & Replace(Trim(DataSet.Tables(0).Rows(0).Item("DNNo")), "'", "&#39;") & _
                "|" & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(0).Item("DNDt")) & _
                "|" & Trim(DataSet.Tables(0).Rows(0).Item("InvHdrID")) & _
                "|" & Replace(Trim(DataSet.Tables(0).Rows(0).Item("InvNo")), "'", "&#39;") & _
                "|" & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(0).Item("InvDt")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("DNAmount")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("RecdTD")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("PreviousClaim")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("DNAmount") - DataSet.Tables(0).Rows(0).Item("RecdTD") - DataSet.Tables(0).Rows(0).Item("PreviousClaim"))

            Return strQry
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetPOCommit(ByVal strPOID As String) As String
            Dim strQry As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ' -- Get PO Commit -------------------------------------
            strQry = " Select BuyerPONo = (Case ISNULL(Hdr.BuyerPONo, '') When '' Then ISNULL(Hdr.IIPONo, '') Else ISNULL(Hdr.BuyerPONo, '') End) " & _
                " + (CASE ISNULL(Hdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(Hdr.RevisionNumber,'') END), " & _
                " BuyerPODt = (case ISNULL(Hdr.BuyerPONo, '') when '' then Hdr.ReciptDate else Hdr.BuyerPODt end ), " & _
                " ConfirmDelDt = (Select Max(POSet1.ConfirmDelDt) From POItemHdr POSet1 where POSet1.POID = POSet.POID ), Hdr.vPOValue, " & _
                " PreviousClaim = ISNULL((Select Sum(CommitNow) From ClaimPOCommitmentDtl Where POID = Hdr.pRowID), 0) " & _
                " " & _
                " From POHdr Hdr" & _
                " INNER JOIN POItemHdr POSet On POSet.POID = Hdr.pRowID " & _
                " Where Hdr.pRowID = '" & Trim(strPOID) & "'"

            DataSet = CommonFxn.GetData(strQry)

            If DataSet.Tables(0).Rows.Count = 0 Then Return ""

            strQry = Replace(Trim(DataSet.Tables(0).Rows(0).Item("BuyerPONo")), "'", "&#39;") & _
                "|" & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(0).Item("BuyerPODt")) & _
                "|" & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(0).Item("ConfirmDelDt")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("vPOValue")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("PreviousClaim")) & _
                "|" & Val(DataSet.Tables(0).Rows(0).Item("vPOValue") - DataSet.Tables(0).Rows(0).Item("PreviousClaim"))


            Return strQry

        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetPreviousPOClaimAmount(ByVal strThisClaimID As String, ByVal strPOID As String) As String
            Dim strQry As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ' -- Get Previous Claims -------------------------------------
            strQry = "Select ISNULL(Sum(CommitNow), 0) as PreviousClaimAmt From ClaimPOCommitmentDtl " & _
               " Where pRowID <> '" & strThisClaimID & "' " & _
               "        And POID = '" & strPOID & "' "
            DataSet = CommonFxn.GetData(strQry)

            If DataSet.Tables(0).Rows.Count = 0 Then
                Return "0"
            Else
                Return Format(DataSet.Tables(0).Rows(0).Item("PreviousClaimAmt"), "##0.##")
            End If

        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayHeader()

            Response.Write("<table cellpadding='1' cellspacing='0' width='100%' border='0'>")

            ' ----- Customer & Vendor --------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("CustomerTypeID")) = 91, "Company", "Customer") & "&nbsp;<sup class='ErrorMessage'>*</sup>&nbsp;</td>")
            Response.Write("<td width='57%' colspan='3' class='BorderBottom questext2'>")
            If Trim(strpRowID) <> "" Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("CustomerTypeID")) = 91, "COENTRY", "CUS") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Customer") & "&nbsp;</a>")
            Else
                Response.Write("<input type='text' readonly name='txtCustomer' id='txtCustomer' value='" & Replace(Trim(dtHdr.Rows(0).Item("Customer")), "'", "&#39;") & "' class='InputNoBorder questext2 Bold' style='width:85%' />")
            End If
            Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & dtHdr.Rows(0).Item("CustomerID") & "' >")
            Response.Write("</td>")
            Response.Write("<td width='1%' class='BorderRight BorderBottom questext2'>")
            If Trim(strpRowID) = "" And intMode > 0 And Trim(strpRowID) = "" And CommonFxn.User.ContactType <> 1 Then
                Response.Write("<img style='CURSOR: pointer' onclick='jsOpenHelp(""792"", ""txtCustomer"", ""hdCustomerID"")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderBottom  questext2'>")
            Response.Write("&nbsp;" & IIf(Val(dtHdr.Rows(0).Item("VendorTypeID")) = 91, "Company", "Vendor") & "&nbsp;<sup class='ErrorMessage'>*</sup>&nbsp;</td>")
            Response.Write("<td width='37%' class='BorderBottom  questext2'>")
            If Trim(strpRowID) <> "" Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & IIf(Val(dtHdr.Rows(0).Item("VendorTypeID")) = 91, "COENTRY", "VEN") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>" & dtHdr.Rows(0).Item("Vendor") & "&nbsp;</a>")
            Else
                Response.Write("<input type='text' readonly name='txtVendor' id='txtVendor' value='" & Replace(Trim(dtHdr.Rows(0).Item("Vendor")), "'", "&#39;") & "' class='InputNoBorder questext2 Bold' style='width:100%' />")
            End If
            Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' >")
            Response.Write("</td>")
            Response.Write("<td width='1%' class='BorderRight BorderBottom  questext2'>")
            If Trim(strpRowID) = "" And intMode > 0 And Trim(strpRowID) = "" And CommonFxn.User.ContactType <> 2 Then
                Response.Write("<IMG style='cursor: pointer' onclick='jsOpenHelp(""790"", ""txtVendor"", ""hdVendorID"")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='25' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Buyer, Department, & Claim Type ------------------------------------------
            If Trim(strpRowID) <> "" And Val(dtHdr.Rows(0).Item("CustomerTypeID")) = 1 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderLeft BorderRight BorderBottom  questext2'>&nbsp;Buyer&nbsp;</td>")
                Response.Write("<td width='38%' colspan='2' class='BorderRight BorderBottom questext2'>")
                Response.Write(FrontObject.FillHTMLComboAssociateContact("cboBuyer", "01", Trim(dtHdr.Rows(0).Item("CustomerID")), Trim(dtHdr.Rows(0).Item("BuyerID")), intMode > 0, "", "[Not Selected]", Trim(dtHdr.Rows(0).Item("BuyerID"))))
                Response.Write("</td>")

                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderBottom  questext2'>&nbsp;Department&nbsp;</td>")
                Response.Write("<td width='18%' class='BorderRight BorderBottom questext2'>")
                Response.Write(FrontObject.FillHTMLComboCustomerDepartment("cboDepartment", Trim(dtHdr.Rows(0).Item("CustomerID")), Trim(dtHdr.Rows(0).Item("DepartmentID")), intMode > 0, "", "[Not Selected]"))
                Response.Write("</td>")

                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderBottom  questext2'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "352" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questext'>Type</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td width='38%' colspan='2' class='BorderRight BorderBottom  questext2'>")
                Response.Write(FrontObject.FillHTMLComboGenDef("cboClaimType", "352", Trim(dtHdr.Rows(0).Item("ClaimTypeID")), intMode > 0, "", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "[Not Defined]", "", "100%"))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' --------------------------------------------------------------------------------

            ' ----- Claim No. & Date ---------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Claim No.&nbsp;<sup class='ErrorMessage'>*</sup></td>")
            Response.Write("<td width='38%' colspan='2' class='BorderRight BorderBottom  questext2'>")
            Response.Write("<input type='text' name='txtOwnNo' id='txtOwnNo' maxlength=50 value='" & Trim(dtHdr.Rows(0).Item("OwnNo")) & "' class='InputNoBorder  questext2' style='width:100%' />")
            Response.Write("</td>")

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Temp No.&nbsp;</td>")
            Response.Write("<td width='18%' class='BorderRight BorderBottom questext2'>")
            Response.Write("<input type='text' readonly name='txtClaimNo' id='txtClaimNo' value='" & dtHdr.Rows(0).Item("ClaimNo") & "' class='InputNoBorder  questext2' style='width:100%' />")
            Response.Write("</td>")

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Date&nbsp;</td>")
            Response.Write("<td width='38%' colspan='2' class='BorderRight BorderBottom  questext2'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtClaimDt", "hdClaimDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ClaimDt")), , intMode > 0, True, , , , , , , ))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Claim Amount -------------------------------------------------------------
            If Trim(strpRowID) <> "" Then
                Response.Write("<tr>")

                Response.Write("<td nowrap width='2%' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;Amount&nbsp;</td>")
                Response.Write("<td width='38%' colspan='2' class='BorderBottom BorderRight questext2'>")
                Response.Write(FrontObject.FillHTMLComboGenDef("cboCurrency", "180", Trim(dtHdr.Rows(0).Item("Currency")), intMode > 0, "", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "", "", "90px"))
                Response.Write("<input type='text' name='txtTotalClaimAmt' id='txtTotalClaimAmt' value='" & Format(dtHdr.Rows(0).Item("ClaimAmt") + dtHdr.Rows(0).Item("BHClaimAmt"), "##0.##") & "' " _
                    & " readonly class='InputNoBorder ErrorMessage Bold' style='width:100px;text-align:right; " & IIf(Val(CommonFxn.GetValidationValue(51)) > 0, "", "visibility:hidden") & "' />")
                Response.Write("</td>")

                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & IIf(Val(CommonFxn.GetValidationValue(51)) > 0, "Self", "") & "&nbsp;</td>")
                Response.Write("<td width='18%' class='BorderRight BorderBottom questext2'>")
                Response.Write("<input type='text' name='txtBHClaimAmt' id='txtBHClaimAmt' value='" & Format(dtHdr.Rows(0).Item("BHClaimAmt"), "##0.##") & "' " _
                    & " " & IIf(intMode > 0 And Trim(strpRowID) <> "", " onblur='Claims_BHAdjustment_CalcClaimBalance()' ", "readonly ") & " " _
                    & " class='InputNoBorder ErrorMessage Bold' style='width:100px;text-align:right; " & IIf(Val(CommonFxn.GetValidationValue(51)) > 0, "", "visibility:hidden") & "' />")
                Response.Write("</td>")

                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderBottom  questext2'>&nbsp;" & IIf(Val(CommonFxn.GetValidationValue(51)) > 0, "Vendor", "Claim") & "&nbsp;</td>")
                Response.Write("<td width='38%' colspan='2' class='BorderRight BorderBottom  questext2'>")
                Response.Write("<input type='text' name='txtClaimAmt' id='txtClaimAmt' value='" & Format(dtHdr.Rows(0).Item("ClaimAmt"), "##0.##") & "' " _
                    & " " & IIf(intMode > 0 And Trim(strpRowID) <> "", " onblur='Claims_Adjustment_CalcClaimBalance()'  ", "readonly ") & " " _
                    & " class='InputNoBorder ErrorMessage Bold' style='width:100px;text-align:right' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' --------------------------------------------------------------------------------

            Response.Write("<tr><td colspan='8' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")

            ' ----- Yellow Band --------------------------------------------------------------
            If Trim(strpRowID) <> "" Then
                Response.Write("<tr bgcolor='lightyellow'><td align='center' valign='middle' colspan='8'>")
                Dim strCommText, strCommStyle As String
                strCommText = "" : strCommStyle = ""
                strCommText = POFxn.GetCommentText("69", strpRowID, strCommStyle, CommonFxn.User.ID, False)
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & strpRowID & Chr(34) & "," & Chr(34) & "69" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")' class='" & strCommStyle & "'>" & strCommText & "</a>")
                Response.Write("<span class='questext2 XXSmall'>&nbsp;|&nbsp;</span>")
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & strpRowID & Chr(34) & "," & Chr(34) & "69" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")' class='questext" & IIf(dtHdr.Rows(0).Item("EnclCount") > 0, " Bold", "") & "'>")
                Response.Write("" & Format(dtHdr.Rows(0).Item("EnclCount"), "0") & " Enclosure(s)</a>")

                Response.Write("<span id='ancRestoreFormContent' name='ancRestoreFormContent' " _
                    & " style='visibility: " & IIf(dtFormConfig.Select("ShowNoShow=0 And IsApplicable>0").Length > 0, "", "hidden") & "' " _
                    & " class='questext2 XXSmall'>&nbsp;|&nbsp;")
                Response.Write("<a href='javascript:RestoreFormContent()' class='questext XXSmall'>Restore Hidden Components</a></span>")
                Response.Write("<input type='hidden' id='hdRestoreFormContentPostAction' name='hdRestoreFormContentPostAction' value='' />")
                Response.Write("<input type='button' id='btnRestoreFormContentPostAction' name='btnRestoreFormContentPostAction' value='' onclick='javascript:RestoreFormContentPostAction()' style='display:none' />")
                Response.Write("</td></tr>")
                Response.Write("<tr><td colspan='8' class='FourPX'>&nbsp;</td></tr>")

            End If
            ' --------------------------------------------------------------------------------


            Response.Write("</table>")

        End Sub

        Public Sub DisplayItemRefDetails()
            If Trim(strpRowID) = "" Then Exit Sub
            Dim strValue As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ItemDetails")
            '================= Item Ref Details ==========================================================
            Response.Write("<table name='exItemRefDetails' id='exItemRefDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='250px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ItemDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgItemRefDetails' id='exImgItemRefDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ItemDetails' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ItemDetails" & Chr(34) & ")'>Item Ref. Details")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderLeftWhite BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ItemDetails" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exItemDetails' id='exItemDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
              & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_Claims_ItemRef_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td width='100%'>")
            Response.Write("<table id='Claims_ItemRef_Table' name='Claims_ItemRef_Table' cellspacing='0' cellpadding='2' width='100%' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Item Ref Details ====================================================
        End Sub

        Public Sub DisplayPODetails()
            If Trim(strpRowID) = "" Then Exit Sub
            Dim strValue As String
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "PODetails")
            '================= PO Details ==========================================================
            Response.Write("<table name='exHdrPODetails' id='exHdrPODetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='350px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "PODetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPODetails' id='exImgPODetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='PODetails' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "PODetails" & Chr(34) & ")'>PO Details")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderLeftWhite BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "PODetails" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exPODetails' id='exPODetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
             & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_Claims_PO_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td width='100%'>")
            Response.Write("<table id='Claims_PO_Table' name='Claims_PO_Table' cellspacing='0' cellpadding='2' width='100%' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - PO Details ====================================================
        End Sub

        Public Sub DisplayInvoiceDetails()
            If Trim(strpRowID) = "" Then Exit Sub
            Dim strValue As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "InvoiceDetails")
            '================= PO Details ==========================================================
            Response.Write("<table name='exHdrInvoiceDetails' id='exHdrInvoiceDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='450px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "InvoiceDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgInvoiceDetails' id='exImgInvoiceDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='InvoiceDetails' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "InvoiceDetails" & Chr(34) & ")'>Invoice Details")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderLeftWhite BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "InvoiceDetails" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exInvoiceDetails' id='exInvoiceDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
             & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_Claims_Invoice_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td width='100%'>")
            Response.Write("<table id='Claims_Invoice_Table' name='Claims_Invoice_Table' cellspacing='0' cellpadding='2' width='100%' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - PO Details ====================================================
        End Sub

        Public Sub DisplayAdjustmentDetails()
            If Trim(strpRowID) = "" Then Exit Sub
            Dim strValue As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "AdjustmentDetails")
            '================= PO Details ==========================================================
            Response.Write("<table name='exHdrAdjustmentDetails' id='exHdrAdjustmentDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='800px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "AdjustmentDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgAdjustmentDetails' id='exImgAdjustmentDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='8' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='AdjustmentDetails' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "AdjustmentDetails" & Chr(34) & ")'>Adjustment - Vendor - Details")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exAdjustmentDetails' id='exAdjustmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
             & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_Claims_Adjustment_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td width='100%'>")
            Response.Write("<table id='Claims_Adjustment_Table' name='Claims_Adjustment_Table' width='100%' cellspacing='0' cellpadding='2' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")

            ' ----- Cheque Details -----------------------------------------------------------
            Response.Write("<tr name='exAdjustmentDetails' id='exAdjustmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_Claims_Cheque_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td width='100%'>")
            Response.Write("<table id='Claims_Cheque_Table' name='Claims_Cheque_Table' width='100%' cellspacing='0' cellpadding='2' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Other Means --------------------------------------------------------------
            Response.Write("<tr name='exAdjustmentDetails' id='exAdjustmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='80%' colspan='7' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop uestions'>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Other&nbsp;</td>")
            Response.Write("<td nowrap width='19%' colspan='2' align='left' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            Response.Write("<input type='text' name='txtOthersAmt' id='txtOthersAmt' value='" & Format(dtHdr.Rows(0).Item("OtherAmt"), "##0.00") & "' class='InputNoBorder questext2' style='width:90px;text-align:right' onchange='Claims_Adjustment_CalcClaimBalance()' onblur='checkMoney(this, 0)' " & IIf(intMode > 0 And Trim(strpRowID) <> "", "", "readonly ") & ">")
            Response.Write("<input type='hidden' name='txtChqAmt' id='txtChqAmt' value='" & Format(dtHdr.Rows(0).Item("ChqAmt"), "##0.00") & "' class='InputNoBorder questext2' style='width:90px;text-align:right' onchange='Claims_Adjustment_CalcClaimBalance()' onblur='checkMoney(this, 0)' " & IIf(intMode > 0 And Trim(strpRowID) <> "", "", "readonly ") & ">")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Balance Amount to Adjust -------------------------------------------------
            Response.Write("<tr name='exAdjustmentDetails' id='exAdjustmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='80%' colspan='7' align='left' valign='middle' class='BorderLeftSilver BorderRight questext2'>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2'>&nbsp;Balance&nbsp;</td>")
            Response.Write("<td nowrap width='19%' colspan='2' align='left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' name='txtBalanceAmt' id='txtBalanceAmt' value='" & Format(dtHdr.Rows(0).Item("Balance"), "##0.00") & "' class='InputNoBorder ErrorMessage Bold' style='width:90px;text-align:right' readonly>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            Response.Write("<tr><td colspan='10' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - PO Details ====================================================
        End Sub

        Public Sub DisplaySelfAdjustmentDetails()
            If Trim(strpRowID) = "" Then Exit Sub
            Dim strValue As String
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "BHAdjustmentDetails")
            '================= PO Details ==========================================================
            Response.Write("<table name='exHdrBHAdjustmentDetails' id='exHdrBHAdjustmentDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow Or Val(CommonFxn.GetValidationValue(51)) < 1, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='600px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "BHAdjustmentDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgBHAdjustmentDetails' id='exImgBHAdjustmentDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='8' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='BHAdjustmentDetails' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "BHAdjustmentDetails" & Chr(34) & ")'>Adjustment - SELF - Details")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exBHAdjustmentDetails' id='exBHAdjustmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
             & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_Claims_BHAdjustment_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td width='100%'>")
            Response.Write("<table id='Claims_BHAdjustment_Table' name='Claims_BHAdjustment_Table' width='100%' cellspacing='0' cellpadding='2' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")

            ' ----- Cheque Details -----------------------------------------------------------
            Response.Write("<tr name='exBHAdjustmentDetails' id='exBHAdjustmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                   & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_Claims_BHCheque_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td width='100%'>")
            Response.Write("<table id='Claims_BHCheque_Table' name='Claims_BHCheque_Table' width='100%' cellspacing='0' cellpadding='2' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Other Means --------------------------------------------------------------
            Response.Write("<tr name='exBHAdjustmentDetails' id='exBHAdjustmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='80%' colspan='7' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop uestions'>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Other&nbsp;</td>")
            Response.Write("<td nowrap width='19%' colspan='2' align='left' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            Response.Write("<input type='text' name='txtBHOthersAmt' id='txtBHOthersAmt' value='" & Format(dtHdr.Rows(0).Item("BHOtherAmt"), "##0.00") & "' class='InputNoBorder questext2' style='width:90px;text-align:right' onchange='Claims_BHAdjustment_CalcClaimBalance()' onblur='checkMoney(this, 0)' " & IIf(intMode > 0 And Trim(strpRowID) <> "", "", "readonly ") & ">")
            Response.Write("<input type='hidden' name='txtBHChqAmt' id='txtBHChqAmt' value='" & Format(dtHdr.Rows(0).Item("BHChqAmt"), "##0.00") & "' class='InputNoBorder questext2' style='width:90px;text-align:right' onchange='Claims_BHAdjustment_CalcClaimBalance()' onblur='checkMoney(this, 0)' " & IIf(intMode > 0 And Trim(strpRowID) <> "", "", "readonly ") & ">")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            ' ----- Balance Amount to Adjust -------------------------------------------------
            Response.Write("<tr name='exBHAdjustmentDetails' id='exBHAdjustmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='80%' colspan='7' align='left' valign='middle' class='BorderLeftSilver BorderRight questext2'>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2'>&nbsp;Balance&nbsp;</td>")
            Response.Write("<td nowrap width='19%' colspan='2' align='left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' name='txtBHBalanceAmt' id='txtBHBalanceAmt' value='" & Format(dtHdr.Rows(0).Item("BHBalance"), "##0.00") & "' class='InputNoBorder ErrorMessage Bold' style='width:90px;text-align:right' readonly>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------------

            Response.Write("<tr><td colspan='10' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - PO Details ====================================================
        End Sub

        Public Sub DisplayPOCommitmentDetails()
            'If Not IsPOClaimEnabled OrElse Trim(strpRowID) = "" Then Exit Sub
            If Trim(strpRowID) = "" Then Exit Sub
            Dim strValue As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POCommitmentDetails")
            '================= PO Details ==========================================================
            Response.Write("<table name='exHdrPOCommitmentDetails' id='exHdrPOCommitmentDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='800px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "POCommitmentDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPOCommitmentDetails' id='exImgPOCommitmentDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='8' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='POCommitmentDetails' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POCommitmentDetails" & Chr(34) & ")'>Commitment - PO - Details")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exPOCommitmentDetails' id='exPOCommitmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
             & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_Claims_POCommitment_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td width='100%'>")
            Response.Write("<table id='Claims_POCommitment_Table' name='Claims_POCommitment_Table' width='100%' cellspacing='0' cellpadding='2' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")

            '' ----- Cheque Details -----------------------------------------------------------
            'Response.Write("<tr name='exPOCommitmentDetails' id='exPOCommitmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("<td colspan='10' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")

            'strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
            '        & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_Claims_Cheque_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            'Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            'Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            'Response.Write("<td width='100%'>")
            'Response.Write("<table id='Claims_Cheque_Table' name='Claims_Cheque_Table' width='100%' cellspacing='0' cellpadding='2' border='0'></table>")
            'Response.Write("</td>")
            'Response.Write("</tr>")
            'Response.Write("</table>")

            'Response.Write("</td>")
            'Response.Write("</tr>")
            '' --------------------------------------------------------------------------------

            '' ----- Other Means --------------------------------------------------------------
            'Response.Write("<tr name='exPOCommitmentDetails' id='exPOCommitmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("<td nowrap width='80%' colspan='7' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop uestions'>&nbsp;</td>")
            'Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Other&nbsp;</td>")
            'Response.Write("<td nowrap width='19%' colspan='2' align='left' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            'Response.Write("<input type='text' name='txtOthersAmt' id='txtOthersAmt' value='" & Format(dtHdr.Rows(0).Item("OtherAmt"), "##0.00") & "' class='InputNoBorder questext2' style='width:90px;text-align:right' onchange='Claims_POCommitment_CalcClaimBalance()' onblur='checkMoney(this, 0)' " & IIf(intMode > 0 And Trim(strpRowID) <> "", "", "readonly ") & ">")
            'Response.Write("<input type='hidden' name='txtChqAmt' id='txtChqAmt' value='" & Format(dtHdr.Rows(0).Item("ChqAmt"), "##0.00") & "' class='InputNoBorder questext2' style='width:90px;text-align:right' onchange='Claims_POCommitment_CalcClaimBalance()' onblur='checkMoney(this, 0)' " & IIf(intMode > 0 And Trim(strpRowID) <> "", "", "readonly ") & ">")
            'Response.Write("</td>")
            'Response.Write("</tr>")
            '' --------------------------------------------------------------------------------

            '' ----- Balance Amount to Adjust -------------------------------------------------
            'Response.Write("<tr name='exPOCommitmentDetails' id='exPOCommitmentDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("<td nowrap width='80%' colspan='7' align='left' valign='middle' class='BorderLeftSilver BorderRight questext2'>&nbsp;</td>")
            'Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2'>&nbsp;Balance&nbsp;</td>")
            'Response.Write("<td nowrap width='19%' colspan='2' align='left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
            'Response.Write("<input type='text' name='txtBalanceAmt' id='txtBalanceAmt' value='" & Format(dtHdr.Rows(0).Item("Balance"), "##0.00") & "' class='InputNoBorder ErrorMessage Bold' style='width:90px;text-align:right' readonly>")
            'Response.Write("</td>")
            'Response.Write("</tr>")
            '' --------------------------------------------------------------------------------

            Response.Write("<tr><td colspan='10' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - PO Details ====================================================
        End Sub

        Public Sub DisplayRemarks()
            If Trim(strpRowID) = "" Then Exit Sub

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Remarks")
            '================= Remarks =============================================================
            Response.Write("<table name='exHdrRemarks' id='exHdrRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Remarks" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgRemarks' id='exImgRemarks' />")
            Response.Write("</td>")
            Response.Write("<td nowrap  colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Remarks' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Remarks" & Chr(34) & ")'>Remarks")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Remarks" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exRemarks' id='exRemarks' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' nowrap align='Left' valign='middle' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<textarea id='txtRemark' " & IIf(intMode > 0 And Trim(strpRowID) <> "", "", " readonly ") & " " _
                & " onblur='javascript:CheckTextAreaLength(this,500)' name='txtRemark' rows='4' cols='88' style='width:100%'>" & dtHdr.Rows(0).Item("Remarks") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Remarks =======================================================
        End Sub
#End Region

#Region " Save Data "
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnHdrDirty, blnItemDirty, blnPODirty, blnInvDirty, blnAdjustDirty, blnChqDirty, blnBHAdjustDirty, blnBHChqDirty, blnCommitDirty As Boolean

            ' -- Get Data from Forms to DataTables -----------------------------------------
            blnHdrDirty = GetFormValuesToDataTable()
            blnItemDirty = GetItemDetails()
            blnPODirty = GetPODetails()
            blnInvDirty = GetInvoiceDetails()
            blnAdjustDirty = GetAdjustmentAgainstInvoice()
            blnChqDirty = GetAdjustmentsAgainstCheques()
            blnCommitDirty = GetCommitmentAgainstPO()

            blnBHAdjustDirty = GetBHAdjustmentAgainstInvoice()
            blnBHChqDirty = GetBHAdjustmentsAgainstCheques()
            ' ------------------------------------------------------------------------------

            ' -- Server Side Validation ----------------------------------------------------
            If Trim(dtHdr.Rows(0).Item("ClaimNo")) <> "" Then
                strQry = " Select pRowID From ClaimHdr " & _
                    " Where ClaimNo = '" & Replace(dtHdr.Rows(0).Item("ClaimNo"), "'", "''") & "' " & _
                    "       And pRowID <> '" & strpRowID & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Claim No. already exists !!!")
                    Exit Sub

                End If
            End If

            ' -- Server Side Validation for Own Claim No. ----------------------------------
            If Trim(dtHdr.Rows(0).Item("OwnNo")) <> "" Then
                strQry = " Select pRowID From ClaimHdr " & _
                    " Where OwnNo = '" & Replace(dtHdr.Rows(0).Item("OwnNo"), "'", "''") & "' " & _
                    "       And pRowID <> '" & Trim(strpRowID) & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Claim No. already exists !!!")
                    Exit Sub

                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Header -------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            If blnHdrDirty Then
                If Trim(strpRowID) = "" Then
                    strpRowID = CommonFxn.GenerateNewID("ClaimHdr")
                    strQry = "Insert into ClaimHdr (pRowID, LocID, CustomerID, VendorID, BuyerID, DepartmentID, " & _
                        " ClaimDt, ClaimNo, OwnNo, ClaimTypeID, Currency, " & _
                        " CustRefNoPO, CustRefNoSamp, ChqNo, ChqDt, ChqBank, " & _
                        " ClaimAmt, ChqAmt, OtherAmt, Balance, " & _
                        " BHClaimAmt, BHChqAmt, BHOtherAmt, BHBalance, " & _
                        " Remarks, recEnable, recDirty, recUser) " & _
                        " values ('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & dtHdr.Rows(0).Item("CustomerID") & "', " & _
                        " '" & dtHdr.Rows(0).Item("VendorID") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("DepartmentID")) = "", "Null", "'" & dtHdr.Rows(0).Item("DepartmentID") & "'") & ", " & _
                        " " & _
                        " " & IIf(IsDBNull(dtHdr.Rows(0).Item("ClaimDt")), "getDate()", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ClaimDt"), intDtFormat), intDtFormat)) & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ClaimNo")) = "", "'" & FrontObject.removeZeros(strpRowID, 3) & "'", "'" & dtHdr.Rows(0).Item("ClaimNo") & "'") & ", " & _
                        " '" & Replace(dtHdr.Rows(0).Item("OwnNo"), "'", "''") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ClaimTypeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("ClaimTypeID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("Currency")) = "", "Null", "'" & dtHdr.Rows(0).Item("Currency") & "'") & ", " & _
                        " " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CustRefNoPO")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustRefNoPO") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CustRefNoSamp")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustRefNoSamp") & "'") & ", " & _
                        " '" & dtHdr.Rows(0).Item("ChqNo") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChqDt"), intDtFormat), intDtFormat) & ", " & _
                        " '" & dtHdr.Rows(0).Item("ChqBank") & "', " & _
                        " " & _
                        " " & dtHdr.Rows(0).Item("ClaimAmt") & ", " & _
                        " " & dtHdr.Rows(0).Item("ChqAmt") & ", " & _
                        " " & dtHdr.Rows(0).Item("OtherAmt") & ", " & _
                        " " & dtHdr.Rows(0).Item("Balance") & ", " & _
                        " " & _
                        " " & dtHdr.Rows(0).Item("BHClaimAmt") & ", " & _
                        " " & dtHdr.Rows(0).Item("BHChqAmt") & ", " & _
                        " " & dtHdr.Rows(0).Item("BHOtherAmt") & ", " & _
                        " " & dtHdr.Rows(0).Item("BHBalance") & ", " & _
                        " " & _
                        " '" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " 1, 1, '" & CommonFxn.User.ID & "' " & _
                        " )"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "ClaimHdr") < 0 Then
                        ErrorCode2Msg("Could not Insert the  Header Information !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        strpRowID = ""
                        Exit Sub
                    End If
                Else
                    strQry = " Update ClaimHdr set " & _
                        " BuyerID = " & IIf(Trim(dtHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                        " DepartmentID = " & IIf(Trim(dtHdr.Rows(0).Item("DepartmentID")) = "", "Null", "'" & dtHdr.Rows(0).Item("DepartmentID") & "'") & ", " & _
                        " ClaimTypeID = " & IIf(Trim(dtHdr.Rows(0).Item("ClaimTypeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("ClaimTypeID") & "'") & ", " & _
                        " Currency = " & IIf(Trim(dtHdr.Rows(0).Item("Currency")) = "", "Null", "'" & dtHdr.Rows(0).Item("Currency") & "'") & ", " & _
                        " ClaimDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ClaimDt"), intDtFormat), intDtFormat) & ", " & _
                        " ClaimNo = " & IIf(Trim(dtHdr.Rows(0).Item("ClaimNo")) = "", "'" & FrontObject.removeZeros(strpRowID, 3) & "'", "'" & Replace(dtHdr.Rows(0).Item("ClaimNo"), "'", "''") & "'") & ", " & _
                        " OwnNo= '" & Replace(dtHdr.Rows(0).Item("OwnNo"), "'", "''") & "', " & _
                        " CustRefNoPO = " & IIf(Trim(dtHdr.Rows(0).Item("CustRefNoPO")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustRefNoPO") & "'") & ", " & _
                        " CustRefNoSamp = " & IIf(Trim(dtHdr.Rows(0).Item("CustRefNoSamp")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustRefNoSamp") & "'") & ", " & _
                        " ChqNo = '" & dtHdr.Rows(0).Item("ChqNo") & "', " & _
                        " ChqBank = '" & dtHdr.Rows(0).Item("ChqBank") & "', " & _
                        " ChqDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChqDt"), intDtFormat), intDtFormat) & ", " & _
                        " " & _
                        " ClaimAmt = " & dtHdr.Rows(0).Item("ClaimAmt") & ", " & _
                        " ChqAmt = " & dtHdr.Rows(0).Item("ChqAmt") & ", " & _
                        " OtherAmt = " & dtHdr.Rows(0).Item("OtherAmt") & ", " & _
                        " Balance = " & dtHdr.Rows(0).Item("Balance") & ", " & _
                        " " & _
                        " BHClaimAmt = " & dtHdr.Rows(0).Item("BHClaimAmt") & ", " & _
                        " BHChqAmt = " & dtHdr.Rows(0).Item("BHChqAmt") & ", " & _
                        " BHOtherAmt = " & dtHdr.Rows(0).Item("BHOtherAmt") & ", " & _
                        " BHBalance = " & dtHdr.Rows(0).Item("BHBalance") & ", " & _
                        " " & _
                        " Remarks = '" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " recEnable = 1, recDirty = 1, recUser = '" & CommonFxn.User.ID & "', recDt= getDate() " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "ClaimHdr") < 0 Then
                        ErrorCode2Msg("Could not Update Header Information !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Claims Against Items -----------------------------------------------
            If blnItemDirty Then
                If Not SaveItemDetails() Then
                    ErrorCode2Msg("Could not Update Item Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Claims Against POs -------------------------------------------------
            If blnPODirty Then
                If Not SavePODetails() Then
                    ErrorCode2Msg("Could not Update PO Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Claims Against Invoices --------------------------------------------
            If blnInvDirty Then
                If Not SaveInvoiceDetails() Then
                    ErrorCode2Msg("Could not Update Invoice Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Adjustments Against Invoices Details -------------------------------
            If blnAdjustDirty Then
                If Not SaveAdjustmentAgainstInvoice() Then
                    ErrorCode2Msg("Could not Update Adjusted Invoice Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Adjustments Against Cheques Details --------------------------------
            If blnChqDirty Then
                If Not SaveAdjustmentsAgainstCheques() Then
                    ErrorCode2Msg("Could not Update Adjusted Cheques Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Self Adjustments Against Commission Invoices Details ---------------
            If blnBHAdjustDirty Then
                If Not SaveBHAdjustmentAgainstInvoice() Then
                    ErrorCode2Msg("Could not Update Adjusted Commission Invoice Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Self Adjustments Against Cheques Details ---------------------------
            If blnBHChqDirty Then
                If Not SaveBHAdjustmentsAgainstCheques() Then
                    ErrorCode2Msg("Could not Update Adjusted Self Cheques Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------

            ' ---- Save Commitments Against PO Details -------------------------------------
            If blnCommitDirty Then
                If Not SaveCommitmentAgainstPO() Then
                    ErrorCode2Msg("Could not Update Commitment PO Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------


            CommonFxn.ExecuteQuery("Commit Tran")

            ErrorCode2Msg("")
            LoadDataTables()
            blnRefresh = True
        End Sub
        Private Function GetFormValuesToDataTable() As Boolean
            Dim blnDirty As Boolean


            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustomerID", Trim(Request("hdCustomerID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Customer", Trim(Request("txtCustomer")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Trim(Request("hdVendorID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Vendor", Trim(Request("txtVendor")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BuyerID", Trim(Request("cboBuyer")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DepartmentID", Trim(Request("cboDepartment")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ClaimTypeID", Trim(Request("cboClaimType")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Currency", Trim(Request("cboCurrency")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ClaimDt", Trim(Request("txtClaimDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ClaimNo", Trim(Request("txtClaimNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OwnNo", Trim(Request("txtOwnNo")), blnDirty)


            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustRefNoPO", Trim(Request("hdCustRefNoPO")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustRefNoSamp", Trim(Request("hdCustRefNoSamp")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Trim(Request("txtRemark")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChqNo", Trim(Request("txtchqNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChqBank", Trim(Request("txtChqBank")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChqDt", Trim(Request("txtChqDt")), blnDirty, "D", intDtFormat)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ClaimAmt", Val(Request("txtClaimAmt")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChqAmt", Val(Request("txtChqAmt")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OtherAmt", Val(Request("txtOthersAmt")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Balance", Val(Request("txtBalanceAmt")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BHClaimAmt", Val(Request("txtBHClaimAmt")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BHChqAmt", Val(Request("txtBHChqAmt")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BHOtherAmt", Val(Request("txtBHOthersAmt")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BHBalance", Val(Request("txtBHBalanceAmt")), blnDirty)

            Return blnDirty
        End Function
        Private Sub ErrorCode2Msg(ByVal str0ErrCode As String)
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Save & Get - Claims against Items "
        Private Function SaveItemDetails() As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtItemDtl.Rows.Count - 1
                If dtItemDtl.Rows(i).Item("recDirty") = 1 Then
                    If Trim(dtItemDtl.Rows(i).Item("pRowID")) = "" And dtItemDtl.Rows(i).Item("IsSelected") > 0 Then    ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("ClaimItemDtl")
                        strQry = " Insert into ClaimItemDtl(pRowID, LocID, " & _
                            " ClaimHdrID, CustRefNoPO, CustRefNoSamp, recEnable, recDirty, recUser) Values( " & _
                            " '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " " & IIf(Trim(dtItemDtl.Rows(i).Item("CustRefNoPO")) = "", "Null", "'" & dtItemDtl.Rows(i).Item("CustRefNoPO") & "'") & ", " & _
                            " " & IIf(Trim(dtItemDtl.Rows(i).Item("CustRefNoSamp")) = "", "Null", "'" & dtItemDtl.Rows(i).Item("CustRefNoSamp") & "'") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    ElseIf dtItemDtl.Rows(i).Item("IsSelected") < 1 Then        ' Delete

                        strQry = " Delete ClaimItemDefectList Where ClaimItemDtlID = '" & dtItemDtl.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                        strQry = " Delete ClaimItemQualityDtl Where ClaimItemDtlID = '" & dtItemDtl.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                        strQry = " Delete ClaimItemDtl_Image Where ClaimItemDtlID = '" & dtItemDtl.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                        strQry = " Delete From ClaimItemDtl Where pRowID = '" & dtItemDtl.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next

            Return True
        End Function
        Private Function GetItemDetails() As Boolean
            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drItemDtl(), drItemNewDtl As DataRow

            If Trim(Request("hdClaims_ItemRef_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdClaims_ItemRef_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False

            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 3 Then ReDim Preserve arrTemp(2)
                drItemDtl = dtItemDtl.Select("pRowID='" & Trim(arrTemp(0)) & "'")

                If drItemDtl.Length = 0 Then
                    drItemNewDtl = dtItemDtl.NewRow()
                    drItemNewDtl.Item("pRowID") = ""
                    drItemNewDtl.Item("CustRefNo") = Trim(arrTemp(1))
                    drItemNewDtl.Item("CustRefNoPO") = Trim(arrTemp(2))
                    drItemNewDtl.Item("CustRefNoSamp") = Trim(arrTemp(3))
                    drItemNewDtl.Item("IsSelected") = Val(arrTemp(4))
                    drItemNewDtl.Item("recDirty") = 1
                    dtItemDtl.Rows.Add(drItemNewDtl)
                    GetItemDetails = True
                Else
                    If drItemDtl(0).Item("IsSelected") <> Val(arrTemp(4)) Then
                        drItemDtl(0).Item("IsSelected") = Val(arrTemp(4))
                        drItemDtl(0).Item("recDirty") = 1
                        GetItemDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Save & Get - Claims against POs "
        Private Function SavePODetails() As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtPODtl.Rows.Count - 1
                If dtPODtl.Rows(i).Item("recDirty") = 1 Then
                    strQry = " Select pRowID From ClaimPODtl Where ClaimHdrID = '" & strpRowID & "' And POID = '" & dtPODtl.Rows(i).Item("POID") & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count = 0 Then
                        If dtPODtl.Rows(i).Item("IsSelected") > 0 Then
                            strNewRowID = CommonFxn.GenerateNewID("ClaimPODtl")
                            strQry = " Insert into ClaimPODtl(pRowID, LocID, " & _
                                " ClaimHdrID, POID, recEnable, recDirty, recUser) Values( " & _
                                " '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strpRowID & "', '" & dtPODtl.Rows(i).Item("POID") & "', " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    Else
                        If dtPODtl.Rows(i).Item("IsSelected") < 1 Then
                            strQry = " Delete From ClaimPODtl Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                End If
            Next

            Return True
        End Function
        Private Function GetPODetails() As Boolean
            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drPoDtl(), drPoNewDtl As DataRow

            If Trim(Request("hdClaims_PO_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdClaims_PO_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False

            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 3 Then ReDim Preserve arrTemp(2)
                drPoDtl = dtPODtl.Select("pRowID='" & Trim(arrTemp(0)) & "'")

                If drPoDtl.Length = 0 Then
                    drPoNewDtl = dtPODtl.NewRow()
                    drPoNewDtl.Item("pRowID") = ""
                    drPoNewDtl.Item("POID") = Trim(arrTemp(1))
                    drPoNewDtl.Item("BuyerPONo") = Trim(arrTemp(2))
                    drPoNewDtl.Item("PODt") = CommonFxn.DateCheck.GetStringToDate(Trim(arrTemp(3)), 0)
                    drPoNewDtl.Item("TeamDescr") = Trim(arrTemp(4))
                    drPoNewDtl.Item("recDirty") = 1
                    drPoNewDtl.Item("IsSelected") = Val(arrTemp(5))
                    dtPODtl.Rows.Add(drPoNewDtl)
                    GetPODetails = True
                Else
                    If drPoDtl(0).Item("POID") <> Trim(arrTemp(1)) _
                        Or drPoDtl(0).Item("IsSelected") <> Val(arrTemp(5)) Then

                        drPoDtl(0).Item("POID") = Trim(arrTemp(1))
                        drPoDtl(0).Item("recDirty") = 1
                        drPoDtl(0).Item("IsSelected") = Val(arrTemp(5))
                        GetPODetails = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Save & Get - Claims against Invoice "
        Private Function SaveInvoiceDetails() As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtInvDtl.Rows.Count - 1
                If dtInvDtl.Rows(i).Item("recDirty") = 1 Then
                    strQry = " Select pRowID From ClaimInv Where ClaimHdrID = '" & strpRowID & "' And InvID = '" & dtInvDtl.Rows(i).Item("InvID") & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count = 0 Then
                        If dtInvDtl.Rows(i).Item("IsSelected") > 0 Then
                            strNewRowID = CommonFxn.GenerateNewID("ClaimInv")
                            strQry = "Insert into ClaimInv(pRowID, LocID, " & _
                                " ClaimHdrID, InvID, recEnable, recDirty, recUser) Values( " & _
                                " '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strpRowID & "', '" & dtInvDtl.Rows(i).Item("InvID") & "', " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    Else
                        If dtInvDtl.Rows(i).Item("IsSelected") < 1 Then
                            strQry = " Delete From ClaimInv Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetInvoiceDetails() As Boolean
            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drInvDtl(), drInvNewDtl As DataRow

            If Trim(Request("hdClaims_Invoice_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdClaims_Invoice_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False

            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 7 Then ReDim Preserve arrTemp(6)
                drInvDtl = dtInvDtl.Select("pRowID='" & Trim(arrTemp(0)) & "'")

                If drInvDtl.Length = 0 Then
                    drInvNewDtl = dtInvDtl.NewRow()
                    drInvNewDtl.Item("pRowID") = ""
                    drInvNewDtl.Item("ClaimHdrID") = strpRowID
                    drInvNewDtl.Item("InvID") = Trim(arrTemp(1))

                    drInvNewDtl.Item("InvNo") = Trim(arrTemp(2))
                    drInvNewDtl.Item("InvDt") = CommonFxn.DateCheck.GetStringToDate(Trim(arrTemp(3)), 0)
                    drInvNewDtl.Item("vPaid") = Val(arrTemp(4))
                    drInvNewDtl.Item("PayDt") = CommonFxn.DateCheck.GetStringToDate(Trim(arrTemp(5)), 0)

                    drInvNewDtl.Item("recDirty") = 1
                    drInvNewDtl.Item("IsSelected") = Val(arrTemp(6))
                    dtInvDtl.Rows.Add(drInvNewDtl)
                    GetInvoiceDetails = True
                Else
                    If drInvDtl(0).Item("InvID") <> Trim(arrTemp(1)) _
                        Or drInvDtl(0).Item("IsSelected") <> Val(arrTemp(6)) Then

                        drInvDtl(0).Item("InvID") = Trim(arrTemp(1))
                        drInvDtl(0).Item("recDirty") = 1
                        drInvDtl(0).Item("IsSelected") = Val(arrTemp(6))
                        GetInvoiceDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Save & Get - Adjustments - Vendor - against Invoice "
        Private Function SaveAdjustmentAgainstInvoice() As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtAdjustDtl.Rows.Count - 1
                If dtAdjustDtl.Rows(i).Item("recDirty") = 1 Then
                    strQry = " Select pRowID From ClaimAdjustDtl Where ClaimHdrID = '" & strpRowID & "' And InvID = '" & dtAdjustDtl.Rows(i).Item("InvID") & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count = 0 Then
                        If Val(dtAdjustDtl.Rows(i).Item("IsSelected")) > 0 Then '' And Val(dtAdjustDtl.Rows(i).Item("AdjustNow")) <> 0 Then
                            strNewRowID = CommonFxn.GenerateNewID("ClaimAdjustDtl")
                            strQry = "Insert into ClaimAdjustDtl(pRowID, LocID, " & _
                                " ClaimHdrID, InvID, AdjustNow, recEnable, recDirty, recUser) Values( " & _
                                " '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strpRowID & "', '" & dtAdjustDtl.Rows(i).Item("InvID") & "', " & _
                                " " & dtAdjustDtl.Rows(i).Item("AdjustNow") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    Else
                        If Val(dtAdjustDtl.Rows(i).Item("IsSelected")) > 0 Then '' And Val(dtAdjustDtl.Rows(i).Item("AdjustNow")) <> 0 Then
                            strQry = " Update ClaimAdjustDtl set " & _
                                " InvID = '" & dtAdjustDtl.Rows(i).Item("InvID") & "', " & _
                                " AdjustNow = " & dtAdjustDtl.Rows(i).Item("AdjustNow") & ", " & _
                                " recDirty = 1, recEnable = 1, recUser= '" & CommonFxn.User.ID & "', recDt= getDate() " & _
                                " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        Else
                            strQry = " Delete From ClaimAdjustDtl Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetAdjustmentAgainstInvoice() As Boolean
            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drAdjustDtl(), drAdjustNewDtl As DataRow

            If Trim(Request("hdClaims_Adjustment_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdClaims_Adjustment_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False


            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 11 Then ReDim Preserve arrTemp(10)
                drAdjustDtl = dtAdjustDtl.Select("pRowID='" & Trim(arrTemp(0)) & "'")

                If drAdjustDtl.Length = 0 Then
                    drAdjustNewDtl = dtAdjustDtl.NewRow()
                    drAdjustNewDtl.Item("pRowID") = ""
                    drAdjustNewDtl.Item("ClaimHdrID") = strpRowID
                    drAdjustNewDtl.Item("InvID") = Trim(arrTemp(1))

                    drAdjustNewDtl.Item("InvNo") = Trim(arrTemp(2))
                    drAdjustNewDtl.Item("InvDt") = CommonFxn.DateCheck.GetStringToDate(Trim(arrTemp(3)), 0)
                    drAdjustNewDtl.Item("vInvoiceValue") = Val(arrTemp(4))
                    drAdjustNewDtl.Item("vPaid") = Val(arrTemp(5))
                    drAdjustNewDtl.Item("PayDt") = CommonFxn.DateCheck.GetStringToDate(Trim(arrTemp(6)), 0)
                    drAdjustNewDtl.Item("SailedDt") = CommonFxn.DateCheck.GetStringToDate(Trim(arrTemp(7)), 0)
                    drAdjustNewDtl.Item("PreviousClaim") = Val(arrTemp(8))
                    drAdjustNewDtl.Item("AdjustNow") = Val(arrTemp(9))
                    drAdjustNewDtl.Item("IsSelected") = Val(arrTemp(10))

                    drAdjustNewDtl.Item("recDirty") = 1
                    dtAdjustDtl.Rows.Add(drAdjustNewDtl)
                    GetAdjustmentAgainstInvoice = True
                Else
                    If drAdjustDtl(0).Item("InvID") <> Trim(arrTemp(1)) _
                        Or drAdjustDtl(0).Item("AdjustNow") <> Val(arrTemp(9)) _
                        Or drAdjustDtl(0).Item("IsSelected") <> Val(arrTemp(10)) Then

                        drAdjustDtl(0).Item("InvID") = Trim(arrTemp(1))
                        drAdjustDtl(0).Item("AdjustNow") = Val(arrTemp(9))
                        drAdjustDtl(0).Item("IsSelected") = Val(arrTemp(10))
                        drAdjustDtl(0).Item("recDirty") = 1
                        GetAdjustmentAgainstInvoice = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Save & Get - Commitment - against PO "
        Private Function SaveCommitmentAgainstPO() As Boolean
            'If Not IsPOClaimEnabled Then Return True

            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtPOCommitDtl.Rows.Count - 1
                If dtPOCommitDtl.Rows(i).Item("recDirty") = 1 Then
                    strQry = " Select pRowID From ClaimPOCommitmentDtl Where ClaimHdrID = '" & strpRowID & "' And POID = '" & dtPOCommitDtl.Rows(i).Item("POID") & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count = 0 Then
                        If Val(dtPOCommitDtl.Rows(i).Item("IsSelected")) > 0 Then
                            strNewRowID = CommonFxn.GenerateNewID("ClaimPOCommitmentDtl")
                            strQry = "Insert into ClaimPOCommitmentDtl(pRowID, LocID, " & _
                                " ClaimHdrID, POID, CommitNow, recEnable, recDirty, recUser) Values( " & _
                                " '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strpRowID & "', '" & dtPOCommitDtl.Rows(i).Item("POID") & "', " & _
                                " " & dtPOCommitDtl.Rows(i).Item("CommitNow") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    Else
                        If Val(dtPOCommitDtl.Rows(i).Item("IsSelected")) > 0 Then
                            strQry = " Update ClaimPOCommitmentDtl set " & _
                                " POID = '" & dtPOCommitDtl.Rows(i).Item("POID") & "', " & _
                                " CommitNow = " & dtPOCommitDtl.Rows(i).Item("CommitNow") & ", " & _
                                " recDirty = 1, recEnable = 1, recUser= '" & CommonFxn.User.ID & "', recDt= getDate() " & _
                                " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        Else
                            strQry = " Delete From ClaimPOCommitmentDtl Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function

        Private Function GetCommitmentAgainstPO() As Boolean
            'If Not IsPOClaimEnabled Then Return True

            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drPOCommitDtl(), drPOCommitNewDtl As DataRow

            If Trim(Request("hdClaims_POCommitment_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdClaims_POCommitment_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False


            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 11 Then ReDim Preserve arrTemp(10)
                drPOCommitDtl = dtPOCommitDtl.Select("pRowID='" & Trim(arrTemp(0)) & "'")

                If drPOCommitDtl.Length = 0 Then
                    drPOCommitNewDtl = dtPOCommitDtl.NewRow()
                    drPOCommitNewDtl.Item("pRowID") = ""
                    drPOCommitNewDtl.Item("ClaimHdrID") = strpRowID
                    drPOCommitNewDtl.Item("POID") = Trim(arrTemp(1))

                    drPOCommitNewDtl.Item("BuyerPONo") = Trim(arrTemp(2))
                    drPOCommitNewDtl.Item("BuyerPODt") = CommonFxn.DateCheck.GetStringToDate(Trim(arrTemp(3)), 0)
                    drPOCommitNewDtl.Item("vPOValue") = Val(arrTemp(4))
                    drPOCommitNewDtl.Item("ConfirmDelDt") = CommonFxn.DateCheck.GetStringToDate(Trim(arrTemp(5)), 0)
                    drPOCommitNewDtl.Item("PreviousClaim") = Val(arrTemp(6))
                    drPOCommitNewDtl.Item("CommitNow") = Val(arrTemp(7))
                    drPOCommitNewDtl.Item("IsSelected") = Val(arrTemp(8))

                    drPOCommitNewDtl.Item("recDirty") = 1
                    dtPOCommitDtl.Rows.Add(drPOCommitNewDtl)
                    GetCommitmentAgainstPO = True
                Else
                    If drPOCommitDtl(0).Item("POID") <> Trim(arrTemp(1)) _
                        Or drPOCommitDtl(0).Item("CommitNow") <> Val(arrTemp(7)) _
                        Or drPOCommitDtl(0).Item("IsSelected") <> Val(arrTemp(8)) Then

                        drPOCommitDtl(0).Item("POID") = Trim(arrTemp(1))
                        drPOCommitDtl(0).Item("CommitNow") = Val(arrTemp(7))
                        drPOCommitDtl(0).Item("IsSelected") = Val(arrTemp(8))
                        drPOCommitDtl(0).Item("recDirty") = 1
                        GetCommitmentAgainstPO = True
                    End If
                End If
            Next
        End Function
#End Region


#Region " Save & Get - Adjustments - Vendor - against Cheques "
        Private Function SaveAdjustmentsAgainstCheques() As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtChequeDtl.Rows.Count - 1
                If Trim(dtChequeDtl.Rows(i).Item("pRowID")) = "" Then
                    If dtChequeDtl.Rows(i).Item("IsSelected") > 0 And Trim(dtChequeDtl.Rows(i).Item("ChqNo")) <> "" And Val(dtChequeDtl.Rows(i).Item("ChqAmt")) <> 0 Then
                        strNewRowID = CommonFxn.GenerateNewID("ClaimChequeDtl")
                        strQry = "Insert into ClaimChequeDtl(pRowID, LocID, " & _
                            "   ClaimHdrID, ChqNo, ChqDt, ChqBank, ChqAmt, recType, recEnable, recDirty, recUser) " & _
                            " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', '" & Replace(Trim(dtChequeDtl.Rows(i).Item("ChqNo")), "'", "''") & "', " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtChequeDtl.Rows(i).Item("ChqDt"), intDtFormat), intDtFormat) & ", " & _
                            " '" & Replace(Trim(dtChequeDtl.Rows(i).Item("ChqBank")), "'", "''") & "', " & _
                            " '" & Val(dtChequeDtl.Rows(i).Item("ChqAmt")) & "', " & _
                            " 0, 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If dtChequeDtl.Rows(i).Item("IsSelected") > 0 And Trim(dtChequeDtl.Rows(i).Item("ChqNo")) <> "" And Val(dtChequeDtl.Rows(i).Item("ChqAmt")) <> 0 Then
                        strQry = " Update ClaimChequeDtl set " & _
                            " ChqNo = '" & Replace(Trim(dtChequeDtl.Rows(i).Item("ChqNo")), "'", "''") & "', " & _
                            " ChqBank = '" & Replace(Trim(dtChequeDtl.Rows(i).Item("ChqBank")), "'", "''") & "', " & _
                            " ChqAmt = " & Val(dtChequeDtl.Rows(i).Item("ChqAmt")) & ", " & _
                            " ChqDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtChequeDtl.Rows(i).Item("ChqDt"), intDtFormat), intDtFormat) & ", " & _
                            " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where ClaimHdrID = '" & Trim(strpRowID) & "'  And pRowID = '" & Trim(dtChequeDtl.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else
                        strQry = " Delete ClaimChequeDtl " & _
                            " Where ClaimHdrID = '" & Trim(strpRowID) & "'  And pRowID = '" & Trim(dtChequeDtl.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetAdjustmentsAgainstCheques() As Boolean
            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drChqDtl(), drInvNewDtl As DataRow

            If Trim(Request("hdClaims_Cheque_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdClaims_Cheque_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False

            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 3 Then ReDim Preserve arrTemp(2)
                drChqDtl = dtChequeDtl.Select("pRowID='" & Trim(arrTemp(0)) & "'")

                If drChqDtl.Length = 0 Then
                    drInvNewDtl = dtChequeDtl.NewRow()
                    drInvNewDtl.Item("pRowID") = ""
                    drInvNewDtl.Item("ChqNo") = Trim(arrTemp(1))
                    drInvNewDtl.Item("ChqDt") = CommonFxn.DateCheck.GetStringToDate(arrTemp(2), 0)
                    drInvNewDtl.Item("ChqBank") = Trim(arrTemp(3))
                    drInvNewDtl.Item("ChqAmt") = Val(arrTemp(4))
                    drInvNewDtl.Item("recDirty") = 1
                    drInvNewDtl.Item("IsSelected") = Val(arrTemp(5))
                    dtChequeDtl.Rows.Add(drInvNewDtl)
                    GetAdjustmentsAgainstCheques = True
                Else
                    drChqDtl(0).Item("ChqNo") = Trim(arrTemp(1))
                    drChqDtl(0).Item("ChqDt") = CommonFxn.DateCheck.GetStringToDate(arrTemp(2), 0)
                    drChqDtl(0).Item("ChqBank") = Trim(arrTemp(3))
                    drChqDtl(0).Item("ChqAmt") = Val(arrTemp(4))
                    drChqDtl(0).Item("recDirty") = 1
                    drChqDtl(0).Item("IsSelected") = Val(arrTemp(5))
                    GetAdjustmentsAgainstCheques = True
                End If
            Next
        End Function
#End Region

#Region " Save & Get - Adjustments - Self - against Invoice "
        Private Function SaveBHAdjustmentAgainstInvoice() As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtBHAdjustDtl.Rows.Count - 1
                If dtBHAdjustDtl.Rows(i).Item("recDirty") = 1 Then
                    strQry = " Select pRowID From ClaimBHAdjustDtl Where ClaimHdrID = '" & strpRowID & "' And DNDtlID = '" & dtBHAdjustDtl.Rows(i).Item("DNDtlID") & "' "
                    DataSet = CommonFxn.GetData(strQry)

                    If DataSet.Tables(0).Rows.Count = 0 Then
                        If Val(dtBHAdjustDtl.Rows(i).Item("IsSelected")) > 0 Then '' And Val(dtBHAdjustDtl.Rows(i).Item("AdjustNow")) <> 0 Then
                            strNewRowID = CommonFxn.GenerateNewID("ClaimBHAdjustDtl")
                            strQry = "Insert into ClaimBHAdjustDtl(pRowID, LocID, " & _
                                " ClaimHdrID, DNDtlID, AdjustNow, recEnable, recDirty, recUser) Values( " & _
                                " '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strpRowID & "', '" & dtBHAdjustDtl.Rows(i).Item("DNDtlID") & "', " & _
                                " " & dtBHAdjustDtl.Rows(i).Item("AdjustNow") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    Else
                        If Val(dtBHAdjustDtl.Rows(i).Item("IsSelected")) > 0 Then '' And Val(dtBHAdjustDtl.Rows(i).Item("AdjustNow")) <> 0 Then
                            strQry = " Update ClaimBHAdjustDtl set " & _
                                " DNDtlID = '" & dtBHAdjustDtl.Rows(i).Item("DNDtlID") & "', " & _
                                " AdjustNow = " & dtBHAdjustDtl.Rows(i).Item("AdjustNow") & ", " & _
                                " recDirty = 1, recEnable = 1, recUser= '" & CommonFxn.User.ID & "', recDt= getDate() " & _
                                " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        Else
                            strQry = " Delete From ClaimBHAdjustDtl Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetBHAdjustmentAgainstInvoice() As Boolean
            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drAdjustDtl(), drAdjustNewDtl As DataRow

            If Trim(Request("hdClaims_BHAdjustment_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdClaims_BHAdjustment_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False

            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 13 Then ReDim Preserve arrTemp(12)
                drAdjustDtl = dtBHAdjustDtl.Select("DNDtlID='" & Trim(arrTemp(0)) & "'")

                If drAdjustDtl.Length = 0 Then
                    drAdjustNewDtl = dtBHAdjustDtl.NewRow()
                    drAdjustNewDtl.Item("pRowID") = ""
                    drAdjustNewDtl.Item("DNDtlID") = Trim(arrTemp(0))
                    drAdjustNewDtl.Item("DNHdrID") = Trim(arrTemp(1))
                    drAdjustNewDtl.Item("DNNo") = Trim(arrTemp(2))
                    drAdjustNewDtl.Item("DNDt") = Trim(arrTemp(3))
                    drAdjustNewDtl.Item("InvHdrID") = Trim(arrTemp(4))
                    drAdjustNewDtl.Item("InvNo") = Trim(arrTemp(5))
                    drAdjustNewDtl.Item("InvDt") = Trim(arrTemp(6))
                    drAdjustNewDtl.Item("DNAmount") = Val(arrTemp(7))
                    drAdjustNewDtl.Item("RecdTD") = Val(arrTemp(8))
                    drAdjustNewDtl.Item("PreviousClaim") = Val(arrTemp(9))
                    drAdjustNewDtl.Item("AdjustNow") = Val(arrTemp(11))
                    drAdjustNewDtl.Item("IsSelected") = Val(arrTemp(12))
                    drAdjustNewDtl.Item("recDirty") = 1
                    dtBHAdjustDtl.Rows.Add(drAdjustNewDtl)
                    GetBHAdjustmentAgainstInvoice = True
                Else
                    If drAdjustDtl(0).Item("AdjustNow") <> Val(arrTemp(11)) _
                        Or drAdjustDtl(0).Item("IsSelected") <> Val(arrTemp(12)) Then

                        drAdjustDtl(0).Item("AdjustNow") = Val(arrTemp(11))
                        drAdjustDtl(0).Item("IsSelected") = Val(arrTemp(12))
                        drAdjustDtl(0).Item("recDirty") = 1
                        GetBHAdjustmentAgainstInvoice = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Save & Get - Adjustments - Self - against Cheques "
        Private Function SaveBHAdjustmentsAgainstCheques() As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtBHChequeDtl.Rows.Count - 1
                If Trim(dtBHChequeDtl.Rows(i).Item("pRowID")) = "" Then
                    If dtBHChequeDtl.Rows(i).Item("IsSelected") > 0 And Trim(dtBHChequeDtl.Rows(i).Item("ChqNo")) <> "" And Val(dtBHChequeDtl.Rows(i).Item("ChqAmt")) <> 0 Then
                        strNewRowID = CommonFxn.GenerateNewID("ClaimChequeDtl")
                        strQry = "Insert into ClaimChequeDtl(pRowID, LocID, " & _
                            " ClaimHdrID, ChqNo, ChqDt, ChqBank, ChqAmt, recType, recEnable, recDirty, recUser) " & _
                            " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', '" & Replace(Trim(dtBHChequeDtl.Rows(i).Item("ChqNo")), "'", "''") & "', " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtBHChequeDtl.Rows(i).Item("ChqDt"), intDtFormat), intDtFormat) & ", " & _
                            " '" & Replace(Trim(dtBHChequeDtl.Rows(i).Item("ChqBank")), "'", "''") & "', " & _
                            " '" & Val(dtBHChequeDtl.Rows(i).Item("ChqAmt")) & "', " & _
                            " 1, 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If dtBHChequeDtl.Rows(i).Item("IsSelected") > 0 And Trim(dtBHChequeDtl.Rows(i).Item("ChqNo")) <> "" And Val(dtBHChequeDtl.Rows(i).Item("ChqAmt")) <> 0 Then
                        strQry = " Update ClaimChequeDtl set " & _
                            " ChqNo = '" & Replace(Trim(dtBHChequeDtl.Rows(i).Item("ChqNo")), "'", "''") & "', " & _
                            " ChqBank = '" & Replace(Trim(dtBHChequeDtl.Rows(i).Item("ChqBank")), "'", "''") & "', " & _
                            " ChqAmt = " & Val(dtBHChequeDtl.Rows(i).Item("ChqAmt")) & ", " & _
                            " ChqDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtBHChequeDtl.Rows(i).Item("ChqDt"), intDtFormat), intDtFormat) & ", " & _
                            " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where ClaimHdrID = '" & Trim(strpRowID) & "'  And pRowID = '" & Trim(dtBHChequeDtl.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else
                        strQry = " Delete ClaimChequeDtl " & _
                            " Where ClaimHdrID = '" & Trim(strpRowID) & "'  And pRowID = '" & Trim(dtBHChequeDtl.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetBHAdjustmentsAgainstCheques() As Boolean
            Dim arrRow(), arrTemp() As String
            Dim intCount As Integer
            Dim drChqDtl(), drInvNewDtl As DataRow

            If Trim(Request("hdClaims_BHCheque_SaveDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdClaims_BHCheque_SaveDtl")), "~")
            If IsNothing(arrRow) Then Return False

            For intCount = 0 To arrRow.Length - 1
                arrTemp = Split(arrRow(intCount), "|")
                If arrTemp.Length < 3 Then ReDim Preserve arrTemp(2)
                drChqDtl = dtBHChequeDtl.Select("pRowID='" & Trim(arrTemp(0)) & "'")

                If drChqDtl.Length = 0 Then
                    drInvNewDtl = dtBHChequeDtl.NewRow()
                    drInvNewDtl.Item("pRowID") = ""
                    drInvNewDtl.Item("ChqNo") = Trim(arrTemp(1))
                    drInvNewDtl.Item("ChqDt") = CommonFxn.DateCheck.GetStringToDate(arrTemp(2), 0)
                    drInvNewDtl.Item("ChqBank") = Trim(arrTemp(3))
                    drInvNewDtl.Item("ChqAmt") = Val(arrTemp(4))
                    drInvNewDtl.Item("recDirty") = 1
                    drInvNewDtl.Item("IsSelected") = Val(arrTemp(5))
                    dtBHChequeDtl.Rows.Add(drInvNewDtl)
                    GetBHAdjustmentsAgainstCheques = True
                Else
                    drChqDtl(0).Item("ChqNo") = Trim(arrTemp(1))
                    drChqDtl(0).Item("ChqDt") = CommonFxn.DateCheck.GetStringToDate(arrTemp(2), 0)
                    drChqDtl(0).Item("ChqBank") = Trim(arrTemp(3))
                    drChqDtl(0).Item("ChqAmt") = Val(arrTemp(4))
                    drChqDtl(0).Item("recDirty") = 1
                    drChqDtl(0).Item("IsSelected") = Val(arrTemp(5))
                    GetBHAdjustmentsAgainstCheques = True
                End If
            Next
        End Function
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_Claims_ItemRef() As String
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("Claims_ItemRefJS", "Scripts/Claims_ItemRef.js")
            strSomeScript &= "Claims_ItemRef_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ",  " _
                & " '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "',  " _
                & " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "', " _
                & " " & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~76~11")) & ", " _
                & " '" & strOptionID & "' );" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtItemDtl.Rows.Count - 1
                ' -- Put Row Data -----------------------------------------------
                strSomeScript &= "Claims_ItemRef_addItem( '" & Trim(dtItemDtl.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtItemDtl.Rows(iLoop).Item("CustRefNo")), "\", "\\") & "', " _
                    & " '" & Trim(Replace(dtItemDtl.Rows(iLoop).Item("CustRefNoPO"), "'", "&#39;")) & "', " _
                    & " '" & Trim(dtItemDtl.Rows(iLoop).Item("CustRefNoSamp")) & "', " _
                    & " " & Val(dtItemDtl.Rows(iLoop).Item("IsSelected")) & ", '" & Trim(dtItemDtl.Rows(iLoop).Item("DefaultImageRowID")) & "');" & vbNewLine
                ' ---------------------------------------------------------------
            Next
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Claims_ItemRef_SetIndex(Claims_ItemRef_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_Claims_PO() As String
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("Claims_POJS", "Scripts/Claims_PO.js")
            strSomeScript &= "Claims_PO_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " _
                & " '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "',  " _
                & " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "',  " _
                & " '" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")), "'", "&#39;") & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtPODtl.Rows.Count - 1
                ' -- Put Row Data -----------------------------------------------
                strSomeScript &= "Claims_PO_addItem( '" & Trim(dtPODtl.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtPODtl.Rows(iLoop).Item("BuyerPONo")), "'", "&#39;") & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtPODtl.Rows(iLoop).Item("PODt")) & "', " _
                    & " '" & Replace(Trim(dtPODtl.Rows(iLoop).Item("TeamDescr")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtPODtl.Rows(iLoop).Item("POID")), "'", "&#39;") & "', " _
                    & " " & Val(dtPODtl.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
                ' ---------------------------------------------------------------
            Next
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Claims_PO_SetIndex(Claims_PO_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_Claims_Invoice() As String
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("Claims_InvoiceJS", "Scripts/Claims_Invoice.js")
            strSomeScript &= "Claims_Invoice_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ",  " _
                & " '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "',  " _
                & " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtInvDtl.Rows.Count - 1
                ' -- Put Row Data -----------------------------------------------
                strSomeScript &= "Claims_Invoice_addItem( '" & Trim(dtInvDtl.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtInvDtl.Rows(iLoop).Item("InvNo")), "'", "&#39;") & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(iLoop).Item("InvDt")) & "', " _
                    & " " & Val(dtInvDtl.Rows(iLoop).Item("vPaid")) & ", " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtInvDtl.Rows(iLoop).Item("PayDt")) & "', " _
                    & " '" & Replace(Trim(dtInvDtl.Rows(iLoop).Item("InvID")), "'", "&#39;") & "', " _
                    & " " & Val(dtInvDtl.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
                ' ---------------------------------------------------------------
            Next
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Claims_Invoice_SetIndex(Claims_Invoice_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_Claims_Adjustment() As String
            Dim strSomeScript, strInvID, strVal, arr() As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("Claims_AdjustmentJS", "Scripts/Claims_Adjustment.js")
            strSomeScript &= "Claims_Adjustment_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ",  " _
                & " '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "',  " _
                & " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "',  " _
                & " '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtAdjustDtl.Rows.Count - 1
                ' -- Put Row Data -----------------------------------------------
                strSomeScript &= "Claims_Adjustment_addItem( '" & Trim(dtAdjustDtl.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtAdjustDtl.Rows(iLoop).Item("InvNo")), "'", "&#39;") & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtAdjustDtl.Rows(iLoop).Item("InvDt")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtAdjustDtl.Rows(iLoop).Item("SailedDt")) & "', " _
                    & " " & Val(dtAdjustDtl.Rows(iLoop).Item("vInvoiceValue")) & ", " _
                    & " " & Val(dtAdjustDtl.Rows(iLoop).Item("vPaid")) & ", " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtAdjustDtl.Rows(iLoop).Item("PayDt")) & "', " _
                    & " " & Val(dtAdjustDtl.Rows(iLoop).Item("PreviousClaim")) & ", " _
                    & " " & Val(dtAdjustDtl.Rows(iLoop).Item("vInvoiceValue") - dtAdjustDtl.Rows(iLoop).Item("vPaid") - dtAdjustDtl.Rows(iLoop).Item("PreviousClaim")) & ", " _
                    & " " & Val(dtAdjustDtl.Rows(iLoop).Item("AdjustNow")) & ", " _
                    & " '" & Replace(Trim(dtAdjustDtl.Rows(iLoop).Item("InvID")), "'", "&#39;") & "', " _
                    & " " & Val(dtAdjustDtl.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
                ' ---------------------------------------------------------------
            Next
            ' ----------------------------------------------------------------------------------------------

            If Not Page.IsPostBack And Trim(Request("AddInvID")) <> "" Then
                strInvID = Trim(Request("AddInvID"))
                If dtAdjustDtl.Select("InvID = '" & strInvID & "'").Length < 1 Then
                    strVal = GetInvoiceClaim(strInvID)
                    If (Trim(strVal) <> "") Then
                        arr = strVal.Split("|")
                        If (arr.Length < 6) Then ReDim Preserve arr(5)
                        strSomeScript &= " Claims_Adjustment_addItem('New' + Claims_Adjustment_Records, " _
                            & " '" & arr(0) & "', '" & arr(1) & "', '" & arr(2) & "', " & Val(arr(3)) & ", " _
                            & " " & Val(arr(4)) & ", '" & arr(5) & "', " & Val(arr(6)) & ", " & Val(arr(7)) & ", 0, '" & strInvID & "', 1);" & vbNewLine
                    End If
                End If
            End If

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Claims_Adjustment_SetIndex(Claims_Adjustment_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_Claims_Cheque() As String
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("Claims_ChequeJS", "Scripts/Claims_Cheque.js")
            strSomeScript &= "Claims_Cheque_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtChequeDtl.Rows.Count - 1
                ' -- Put Row Data -----------------------------------------------
                strSomeScript &= "Claims_Cheque_addItem( '" & Trim(dtChequeDtl.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtChequeDtl.Rows(iLoop).Item("ChqNo")), "'", "&#39;") & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtChequeDtl.Rows(iLoop).Item("ChqDt")) & "', " _
                    & " '" & Replace(Trim(dtChequeDtl.Rows(iLoop).Item("ChqBank")), "'", "&#39;") & "', " _
                    & " " & Val(dtChequeDtl.Rows(iLoop).Item("ChqAmt")) & ", " _
                    & " " & Val(dtChequeDtl.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
                ' ---------------------------------------------------------------
            Next
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Claims_Cheque_SetIndex(Claims_Cheque_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_Claims_BHAdjustment() As String
            Dim strSomeScript, strDNDtlID, strVal, arr() As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("Claims_BHAdjustmentJS", "Scripts/Claims_BHAdjustment.js")
            strSomeScript &= "Claims_BHAdjustment_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " & _
                " '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "', " & _
                " '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtBHAdjustDtl.Rows.Count - 1
                ' -- Put Row Data -----------------------------------------------
                strSomeScript &= "Claims_BHAdjustment_addItem( '" & Trim(dtBHAdjustDtl.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Trim(dtBHAdjustDtl.Rows(iLoop).Item("DNHdrID")) & "', " _
                    & " '" & Replace(Trim(dtBHAdjustDtl.Rows(iLoop).Item("DNNo")), "'", "&#39;") & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtBHAdjustDtl.Rows(iLoop).Item("DNDt")) & "', " _
                    & " '" & Trim(dtBHAdjustDtl.Rows(iLoop).Item("InvHdrID")) & "', " _
                    & " '" & Replace(Trim(dtBHAdjustDtl.Rows(iLoop).Item("InvNo")), "'", "&#39;") & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtBHAdjustDtl.Rows(iLoop).Item("InvDt")) & "', " _
                    & " " & Val(dtBHAdjustDtl.Rows(iLoop).Item("DNAmount")) & ", " _
                    & " " & Val(dtBHAdjustDtl.Rows(iLoop).Item("RecdTD")) & ", " _
                    & " " & Val(dtBHAdjustDtl.Rows(iLoop).Item("PreviousClaim")) & ", " _
                    & " " & Val(dtBHAdjustDtl.Rows(iLoop).Item("DNAmount") - dtBHAdjustDtl.Rows(iLoop).Item("RecdTD") - dtBHAdjustDtl.Rows(iLoop).Item("PreviousClaim")) & ", " _
                    & " " & Val(dtBHAdjustDtl.Rows(iLoop).Item("AdjustNow")) & ", " _
                    & " '" & Trim(dtBHAdjustDtl.Rows(iLoop).Item("DNDtlID")) & "', " _
                    & " " & Val(dtBHAdjustDtl.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
                ' ---------------------------------------------------------------
            Next

            If Not Page.IsPostBack And Trim(Request("AddDNDtlID")) <> "" Then
                strDNDtlID = Trim(Request("AddDNDtlID"))
                If dtBHAdjustDtl.Select("DNDtlID = '" & strDNDtlID & "'").Length < 1 Then
                    strVal = GetPreviousBHClaimAmount(strpRowID, strDNDtlID)
                    If (Trim(strVal) <> "") Then
                        arr = strVal.Split("|")
                        If (arr.Length < 10) Then ReDim Preserve arr(9)
                        strSomeScript &= " Claims_BHAdjustment_addItem('New' + Claims_BHAdjustment_Records, " _
                            & " '" & arr(0) & "', '" & arr(1) & "', '" & arr(2) & "', '" & arr(3) & "', " _
                            & " '" & arr(4) & "', '" & arr(5) & "', " & arr(6) & ", " & arr(7) & ", " _
                            & " " & arr(8) & ", " & arr(9) & ", 0, '" & strDNDtlID & "', 1);" & vbNewLine
                    End If
                End If
            End If

            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Claims_BHAdjustment_SetIndex(Claims_BHAdjustment_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_Claims_BHCheque() As String
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("Claims_BHChequeJS", "Scripts/Claims_BHCheque.js")
            strSomeScript &= "Claims_BHCheque_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtBHChequeDtl.Rows.Count - 1
                ' -- Put Row Data -----------------------------------------------
                strSomeScript &= "Claims_BHCheque_addItem( '" & Trim(dtBHChequeDtl.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtBHChequeDtl.Rows(iLoop).Item("ChqNo")), "'", "&#39;") & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtBHChequeDtl.Rows(iLoop).Item("ChqDt")) & "', " _
                    & " '" & Replace(Trim(dtBHChequeDtl.Rows(iLoop).Item("ChqBank")), "'", "&#39;") & "', " _
                    & " " & Val(dtBHChequeDtl.Rows(iLoop).Item("ChqAmt")) & ", " _
                    & " " & Val(dtBHChequeDtl.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
                ' ---------------------------------------------------------------
            Next
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Claims_BHCheque_SetIndex(Claims_BHCheque_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_Claims_POCommitment() As String
            Dim strSomeScript, strPOID, strVal, arr() As String
            Dim iLoop As Integer
            strSomeScript = "" : strPOID = "" : strVal = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("Claims_POCommitmentJS", "Scripts/Claims_POCommitment.js")
            strSomeScript &= "Claims_POCommitment_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ",  " _
                & " '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "',  " _
                & " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "',  " _
                & " '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtPOCommitDtl.Rows.Count - 1
                ' -- Put Row Data -----------------------------------------------
                strSomeScript &= "Claims_POCommitment_addItem( '" & Trim(dtPOCommitDtl.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtPOCommitDtl.Rows(iLoop).Item("BuyerPONo")), "'", "&#39;") & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtPOCommitDtl.Rows(iLoop).Item("BuyerPODt")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtPOCommitDtl.Rows(iLoop).Item("ConfirmDelDt")) & "', " _
                    & " " & Val(dtPOCommitDtl.Rows(iLoop).Item("vPOValue")) & ", " _
                    & " " & Val(dtPOCommitDtl.Rows(iLoop).Item("PreviousClaim")) & ", " _
                    & " " & Val(dtPOCommitDtl.Rows(iLoop).Item("vPOValue") - dtPOCommitDtl.Rows(iLoop).Item("PreviousClaim")) & ", " _
                    & " " & Val(dtPOCommitDtl.Rows(iLoop).Item("CommitNow")) & ", " _
                    & " '" & Replace(Trim(dtPOCommitDtl.Rows(iLoop).Item("POID")), "'", "&#39;") & "', " _
                    & " " & Val(dtPOCommitDtl.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
                ' ---------------------------------------------------------------
            Next
            ' ----------------------------------------------------------------------------------------------

            If Not Page.IsPostBack And Trim(Request("AddPOID")) <> "" Then
                strPOID = Trim(Request("AddPOID"))
                If dtPOCommitDtl.Select("POID = '" & strPOID & "'").Length < 1 Then
                    strVal = GetPOCommit(strPOID)
                    If (Trim(strVal) <> "") Then
                        arr = strVal.Split("|")
                        If (arr.Length < 6) Then ReDim Preserve arr(5)
                        strSomeScript &= " Claims_POCommitment_addItem('New' + Claims_POCommitment_Records, " _
                            & " '" & arr(0) & "', '" & arr(1) & "', '" & arr(2) & "', " & Val(arr(3)) & ", " _
                            & " " & Val(arr(4)) & ", " & Val(arr(5)) & ", 0, '" & strPOID & "', 1);" & vbNewLine
                    End If
                End If
            End If


            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Claims_POCommitment_SetIndex(Claims_POCommitment_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ClaimEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('CLAIMENTRY', ClaimEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Item Ref --------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Claims_ItemRef())
            ' ----------------------------------------------------------------------

            ' ---- PO --------------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Claims_PO())
            ' ----------------------------------------------------------------------

            ' ---- Invoice ---------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Claims_Invoice())
            ' ----------------------------------------------------------------------

            ' ---- Adjustment - Vendor ---------------------------------------------
            sbScript.Append(BuildClientSideScript_Claims_Adjustment())
            ' ----------------------------------------------------------------------

            ' ---- Cheque - Vendor -------------------------------------------------
            sbScript.Append(BuildClientSideScript_Claims_Cheque())
            ' ----------------------------------------------------------------------

            ' ---- Adjustments - Self ----------------------------------------------
            sbScript.Append(BuildClientSideScript_Claims_BHAdjustment())
            ' ----------------------------------------------------------------------

            ' ---- Cheque - Self ---------------------------------------------------
            sbScript.Append(BuildClientSideScript_Claims_BHCheque())
            ' ----------------------------------------------------------------------

            ' ---- Adjustment - PO --------------------------------------------------
            sbScript.Append(BuildClientSideScript_Claims_POCommitment())
            ' ----------------------------------------------------------------------

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------

            ' ---- Call Submit -----------------------------------------------------
            sbScript.Append("function callSubmit(){ " & vbNewLine)

            If dtHdr.Rows(0).Item("pRowID") = "" Then
                sbScript.Append(" if(IsBlank(GetValueByID('txtVendor'))) {" & vbNewLine)
                sbScript.Append(" alert('Vendor Can not be Blank!');" & vbNewLine)
                sbScript.Append(" SetAttributeByID('txtVendor', '', 'focus', '');" & vbNewLine)
                sbScript.Append(" return false;" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
            Else
                sbScript.Append(" if(IsBlank(GetValueByID('txtOwnNo'))) {" & vbNewLine)
                sbScript.Append(" alert('Please specify Claim No');" & vbNewLine)
                sbScript.Append(" SetAttributeByID('txtOwnNo', '', 'focus', '');" & vbNewLine)
                sbScript.Append(" return false;" & vbNewLine)
                sbScript.Append("}" & vbNewLine)

                sbScript.Append(" if(getNumeric(GetValueByID('txtBalanceAmt')) < 0) {" & vbNewLine)
                sbScript.Append("  alert('Settled Amount is more than the Claim itself');" & vbNewLine)
                sbScript.Append("  return false;" & vbNewLine)
                sbScript.Append("}" & vbNewLine)

                sbScript.Append("if(!Claims_ItemRef_Save()) return false;" & vbNewLine)
                sbScript.Append("if(!Claims_PO_Save()) return false;" & vbNewLine)
                sbScript.Append("if(!Claims_Invoice_Save()) return false;" & vbNewLine)
                sbScript.Append("if(!Claims_Adjustment_Save()) return false;" & vbNewLine)
                sbScript.Append("if(!Claims_Cheque_Save()) return false;" & vbNewLine)
                sbScript.Append("if(!Claims_BHAdjustment_Save()) return false;" & vbNewLine)
                sbScript.Append("if(!Claims_BHCheque_Save()) return false;" & vbNewLine)
                sbScript.Append("if(!Claims_POCommitment_Save()) return false;" & vbNewLine)
            End If
            sbScript.Append(" SetAttributeByID('" & btnSubmit.ClientID & "','','click','');" & vbNewLine)
            sbScript.Append(" return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If blnRefresh Then
                sbScript.Append(" window.opener.document.Form1.btnSearchGo.click(); ")
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(760, 550, true); " & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace