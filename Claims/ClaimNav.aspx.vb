Namespace BuyerEaseBH

    Partial Class ClaimNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable

        Public strOptionID, strStyleID, strSelectDNDtlID, strSelectPayDtlID, strSelectPOID, strParamString, strParamText, arrParamString(), strValue, strVal As String
        Public strRemoveStatus, sbAddScript As String
        Public intDtFormat, intMode As Integer
        Private intActivityColumns As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strParamString = Trim(Request("ParamInfo"))
            strSelectDNDtlID = Trim(Request("SelectDNDtlID"))
            strSelectPayDtlID = Trim(Request("SelectPayDtlID"))
            strSelectPOID = Trim(Request("SelectPOID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            '' -- Advance Search String -------------------------------------
            strStyleID = Trim(Request("hdStyleID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            ' --------------------------------------------------------------
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            '---------------------------------------------------------------

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))
            Me.Title = "Claim List"

            '' btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected PO No. ')")

        End Sub
#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String
            ' ---------------------------------------------------------------------------
            strSql = " Select Hdr.pRowID, " & _
                 " " & _
                 " ISNULL(Hdr.BuyerID, '') as BuyerID, ISNULL(Hdr.DepartmentID, '') as DepartmentID, " & _
                 " ISNULL(Hdr.CustRefNoPO,'') as CustRefNoPO, ISNULL(Hdr.CustRefNoSamp, '') as CustRefNoSamp, " & _
                 " ISNULL(Hdr.ClaimTypeID, '') as ClaimTypeID, ISNULL(gdClaimType.MainDescr,'') As ClaimTypeDescr, " & _
                 " ISNULL(Hdr.Currency, '') as Currency, " & _
                 " Hdr.ClaimNo, Hdr.ClaimDt, Hdr.ClaimAmt, Hdr.Balance, Hdr.BHClaimAmt, Hdr.BHBalance, Hdr.Remarks,  " & _
                 " ISNULL(Hdr.OwnNo,'') as OwnNo," & _
                 " ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                 " ISNULL(Hdr.CustomerID,'') as CustomerID, ISNULL(Asso.DisplayName, '') as Customer, " & _
                 " ISNULL(Hdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName, '') as Vendor, Convert(int, ISNULL(Ven.AssociateTypeID,'')) as VendorTypeID, " & _
                 " ISNULL( (case ISNULL(GenC.Abbrv, '') When '' then ISNULL(GenC.MainDescr,'') else ISNULL(GenC.Abbrv, '') end ), '') as CurrencyDescr, " & _
                 " ISNULL(POItemHdr.CustomerItemRef, ISNULL(SampleRqstHdr.CustRefNo,'')) As CustRefNo, " & _
                 " " & _
                 " ItemRef = dbo.GetClaimItemRefString(Hdr.pRowID), " & _
                 " PORef = dbo.GetClaimPORefString(Hdr.pRowID), " & _
                 " POTeam = dbo.GetClaimPOTeamString(Hdr.pRowID), " & _
                 " InvRef = dbo.GetClaimInvoiceRefString(Hdr.pRowID), " & _
                 " " & _
                 " (Select Count(*) from Enclosures e1 Where e1.ContextType = '69' And e1.ContextID = Hdr.pRowID) As EnclCount " & _
                 " From ClaimHdr Hdr " & _
                 " Left Join AssoHeader Asso On Asso.pRowID = Hdr.CustomerID " & _
                 " Left Join AssoHeader Ven On Ven.pRowID = Hdr.VendorID " & _
                 " Left Join GenMst GenC On GenC.pGenRowID = Hdr.Currency " & _
                 " Left Join AssoContact AssoBuy On AssoBuy.pRowID = Hdr.BuyerID " & _
                 " Left Join GenMst Dept On Dept.pGenRowID = Hdr.DepartmentID " & _
                 " Left Join GenMst gdClaimType On gdClaimType.pGenRowID = Hdr.ClaimTypeID " & _
                 " Left Join POItemHdr On POItemHdr.pRowID = Hdr.CustRefNoPO " & _
                 " Left Join SampleRqstHdr On SampleRqstHdr.pRowID = Hdr.CustRefNoSamp " & _
                 " Where 1=1 "
            If strList <> "" Then strSql &= " And " & strList
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And Hdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
                ' If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And Hdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " And Hdr.VendorID = '" & CommonFxn.User.ContactID & "' "
            End If

            '' -- Quick Search ----------------------------------------
            ''Search to be Check fOr User PO Wise NT
            If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                strSql = strSql & " And ( HDR.OwnNo like '%" & Replace(Trim(strValue), "'", "''") & "%' or Hdr.ClaimNo Like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    " Or ISNULL(POItemHdr.CustomerItemRef,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(SampleRqstHdr.CustRefNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.Abbrv,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Asso.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(AssoBuy.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or Hdr.pRowID in (Select ClaimPO.ClaimHdrID From ClaimPODtl ClaimPO " & _
                    "               Inner Join POHdr on POHdr.pRowID = ClaimPO.POID " & _
                    "               Where ClaimPO.ClaimHdrID = Hdr.pRowID " & _
                    "                   And ( POHdr.BuyerPONo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or POHdr.IIPONo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or POHdr.pRowID Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or POHdr.pRowID Like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    "                           ) " & _
                    "           ) " & _
                    " Or Hdr.pRowID in (Select ClaimInv.ClaimHdrID From ClaimInv " & _
                    "               Inner Join InvoiceHdr Inv on Inv.pRowID = ClaimInv.InvID " & _
                    "               Left Join VesselAWBDtl Awb On Awb.pRowID = Inv.AwbNo " & _
                    "               Where ClaimInv.ClaimHdrID = Hdr.pRowID " & _
                    "                   And ( Inv.InvNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or Awb.AwbNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           ) " & _
                    "           ) " & _
                    " Or Hdr.pRowID in (Select ClaimAdjust.ClaimHdrID From ClaimAdjustDtl ClaimAdjust " & _
                    "               Inner Join InvoiceHdr Inv on Inv.pRowID = ClaimAdjust.InvID " & _
                    "               Inner Join VesselAWBDtl Awb On Awb.pRowID = Inv.AwbNo " & _
                    "               Inner Join VesselHeader VHdr On VhDr.pRowID = Awb.VesselHdrID " & _
                    "               Where ClaimAdjust.ClaimHdrID = Hdr.pRowID " & _
                    "                   And ( Inv.InvNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or Awb.AwbNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           ) " & _
                    "           ) " & _
                    " Or Hdr.pRowID in (Select ClaimAdjust.ClaimHdrID From ClaimBHAdjustDtl ClaimAdjust " & _
                    "               Inner Join DNDtl On DNDtl.pRowID = ClaimAdjust.DNDtlID " & _
                    "               Inner Join DNHdr On DNHdr.pRowID = DNDtl.DNHdrID " & _
                    "               Inner Join InvoiceHdr iHdr On iHdr.pRowID = DNDtl.InvHdrID " & _
                    "               Where ClaimAdjust.ClaimHdrID = Hdr.pRowID " & _
                    "                   And ( iHdr.InvNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           Or DNHdr.DNNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                           ) " & _
                    "           ) " & _
                    " ) "
            End If
            '' --------------------------------------------------------

            '' -- Select DN Dtl ID ------------------------------------
            If Trim(strSelectDNDtlID) <> "" Then
                strSql &= " And Hdr.pRowID in (Select ClaimAdjust.ClaimHdrID From ClaimBHAdjustDtl ClaimAdjust " & _
                    "               Where ClaimAdjust.ClaimHdrID = Hdr.pRowID " & _
                    "                   And ClaimAdjust.DNDtlID = '" & Trim(strSelectDNDtlID) & "' ) "
            End If
            '' --------------------------------------------------------

            '' -- Select Payment (Shipment) Dtl ID --------------------
            If Trim(strSelectPayDtlID) <> "" Then
                strSql &= " And Hdr.pRowID in (Select ClaimAdjust.ClaimHdrID From ClaimAdjustDtl ClaimAdjust " & _
                    "               Where ClaimAdjust.ClaimHdrID = Hdr.pRowID " & _
                    "                   And ClaimAdjust.InvID = '" & Trim(strSelectPayDtlID) & "' ) "
            End If
            '' --------------------------------------------------------

            '' -- Select PO Commitment ID --------------------
            If Trim(strSelectPOID) <> "" Then
                strSql &= " And Hdr.pRowID in (Select ClaimAdjust.ClaimHdrID From ClaimPOCommitmentDtl ClaimAdjust " & _
                    "               Where ClaimAdjust.ClaimHdrID = Hdr.pRowID " & _
                    "                   And ClaimAdjust.POID = '" & Trim(strSelectPOID) & "' ) "
            End If
            '' --------------------------------------------------------

            '' -- Advance Search --------------------------------------
            ' Period
            strValue = ""
            Select Case Val(arrParamString(24))
                Case 1        ' Date of Claim
                    strValue = "Hdr.ClaimDt"
                Case 98        ' Date of Creation
                    strValue = "Hdr.recAddDt"
                Case 99          ' Date of Modification
                    strValue = "Hdr.recDt"
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            If Trim(strValue) <> "" Then
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""
            End If

            ' Status
            Select Case Val(arrParamString(25))
                Case 1      ' Pending
                    strSql &= " And Convert(int,Hdr.Balance+Hdr.BHBalance) > 0 "
                Case 2      ' Settled
                    strSql &= " And Convert(int,Hdr.Balance+Hdr.BHBalance) <= 0 "
                Case 11     ' Pending (Self)
                    strSql &= " And Convert(int,Hdr.BHBalance) > 0 "
                Case 12     ' Settled (Self)
                    strSql &= " And Convert(int,Hdr.BHBalance) <= 0 "
                Case 21     ' Pending (Vendor)
                    strSql &= " And Convert(int,Hdr.Balance) > 0 "
                Case 22     ' Settled (Vendor)
                    strSql &= " And Convert(int,Hdr.Balance) <= 0 "
            End Select

            ' Comments
            Select Case Val(arrParamString(26))
                Case 1        ' Have comments unread
                    strSql &= " And (Select Count(*) from Comment c1 " & _
                        "               Where c1.ContextType = '69' And c1.ContextID = Hdr.pRowID " & _
                        "                       /* Comment Not Read by User */ " & _
                        "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                                Where cl1.CommentHdrID = c1.pRowID " & _
                        "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                        "           ) > 0 "
                Case 2        ' Have comments
                    strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                        " Where c1.ContextType = '69' And c1.ContextID = Hdr.pRowID) > 0 "
                Case Else        'All
                    ' - DO Nothing
            End Select

            Select Case Val(arrParamString(26))
                Case 1        ' Have comments unread
                    strSql &= " And (Select Count(*) from Comment c1 " & _
                        "               Where c1.ContextType = '69' And c1.ContextID = Hdr.pRowID " & _
                        "                       /* Comment Not Read by User */ " & _
                        "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                                Where cl1.CommentHdrID = c1.pRowID " & _
                        "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                        "           ) > 0 "
                Case 2        ' Have comments
                    strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                        " Where c1.ContextType = '69' And c1.ContextID = Hdr.pRowID) > 0 "
                Case Else        'All
                    ' - DO Nothing
            End Select
            '--------------------------------------------------------------------------------------

            ''Search
            strSql &= FrontObject.GetMultiSelectionHelp(" Hdr.CustomerID  ", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp(" Hdr.VendorID  ", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp(" Hdr.BuyerID  ", Trim(arrParamString(83)))
            strSql &= FrontObject.GetMultiSelectionHelp(" Hdr.DepartmentID  ", Trim(arrParamString(84)))
            strSql &= FrontObject.GetMultiSelectionHelp(" Hdr.Currency  ", Trim(arrParamString(85)))

            '' Division
            strSql &= FrontObject.GetMultiSelectionHelp(" POHdr.TeamID  ", Trim(arrParamString(86)), "Hdr.pRowID in (Select ClaimPO.ClaimHdrID From ClaimPODtl ClaimPO " & _
                                                         "               Inner Join POHdr on POHdr.pRowID = ClaimPO.POID " & _
                                                         "               Where ClaimPO.ClaimHdrID = Hdr.pRowID ##WHERE## " & _
                                                         "           ) ")

            '' Claim Type
            strSql &= FrontObject.GetMultiSelectionHelp(" Hdr.ClaimTypeID  ", Trim(arrParamString(87)))

            strSql &= "Order By Hdr.pRowID Desc"
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------

        End Function
        Public Sub FillGrid()

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim j, intAllCommentCount, intUnreadCommentCount As Integer
            Dim strValue, strValue1, strValue2, strAnchorPOEntry, strPORowID, strSetRowID As String
            Dim blnDelete, blnVendor, blnCompany As Boolean
            Dim dVal As Double
            '--------------------------------

            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnVendor = dtDtl.Select("VendorTypeID < 10").Length > 0
            blnCompany = dtDtl.Select("VendorTypeID > 90").Length > 0
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td align='center' colspan='3' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderLeftSilver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Temporary <br> Claim No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Claim No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Claim<br />Type</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Customer</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>" & IIf(blnCompany And blnVendor, "Exporter", IIf(blnCompany, "Company", "Vendor")) & "</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Buyer</td>")
            'Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Department</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Item<br />Reference</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>PO<br />Reference</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Invoice<br />Reference</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Claim Amount</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Settled Amount</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Select")
            If blnDelete And dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' id='chkSelectAll' name='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            strPORowID = ""
            Dim intStartRow, iCheckbox As Integer
            intStartRow = (intSelectedPage * intPageSize)
            iCheckbox = 0
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                strSetRowID = ""
                'strAnchorPOEntry = "javascript:CallForm(" & Chr(34) & "CLM" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                strAnchorPOEntry = "javascript:jsCallMasterForm(" & Chr(34) & "CLAIM" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ")"
                Response.Write("<tr>")

                ' Comments
                'strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "Claim " & Trim(dtDtl.Rows(j).Item("ClaimNo")) & Chr(34) & ")"
                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "69" & Chr(34) & "," & Chr(34) & "Claim " & Trim(dtDtl.Rows(j).Item("ClaimNo")) & Chr(34) & ")"
                intAllCommentCount = 0 : intUnreadCommentCount = 0
                strValue1 = POFxn.GetCommentIcon("69", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                Response.Write("<td nowrap align='center' valign='top' class='BorderLeftSilver BorderRight BorderBottom'>")
                Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                Response.Write("</td>")

                ' Enclosures
                'strValue = "javascript:CallForm(" & Chr(34) & "ENCL" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "Claim " & Trim(dtDtl.Rows(j).Item("ClaimNo")) & Chr(34) & ")"
                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "69" & Chr(34) & "," & Chr(34) & "Claim " & Trim(dtDtl.Rows(j).Item("ClaimNo")) & Chr(34) & ")"
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"
                If dtDtl.Rows(j).Item("EnclCount") > 0 Then
                    strValue1 &= "icon_saveall.gif"
                Else
                    strValue1 &= "icon_saveallempty.gif"
                End If
                Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<img style='CURSOR: pointer' alt='" & Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)' src='" & strValue1 & "' onclick='" & strValue & "'>")
                Response.Write("</td>")

                ' Icon
                Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("&nbsp;<img style='CURSOR: pointer' src='" & IIf(System.Math.Round(dtDtl.Rows(j).Item("Balance") + dtDtl.Rows(j).Item("BHBalance"), 0) = 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass)) & "' />")
                Response.Write("&nbsp;</td>")

                ' Temporary Claim No.
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("ClaimNo")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Claim No.
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("OWNNo")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Claim dt
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ClaimDt"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Claim Type
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("ClaimTypeDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Customer
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vendor
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Vendor")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Buyer
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("BuyerDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Department
                'Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                'Response.Write("<a class='AncHomePage'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Department")) & "</a>")
                'Response.Write("&nbsp;</td>")

                ' PO Team / Division
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("POTeam")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Item Ref
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("ItemRef")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' PO Ref
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("PORef")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Invoice Ref
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("InvRef")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Claim Amount
                dVal = dtDtl.Rows(j).Item("ClaimAmt") + dtDtl.Rows(j).Item("BHClaimAmt")
                Response.Write("<td align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("CurrencyDescr")) & " " & Format(dVal, "##,##0.00") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Settled
                dVal = dtDtl.Rows(j).Item("ClaimAmt") + dtDtl.Rows(j).Item("BHClaimAmt") - dtDtl.Rows(j).Item("Balance") - dtDtl.Rows(j).Item("BHBalance")
                Response.Write("<td align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("CurrencyDescr")) & " " & Format(dVal, "##,##0.00") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Remove   
                Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                If blnDelete Then
                    Response.Write("<br/><input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & dtDtl.Rows(j).Item("pRowID") & "' />")
                    iCheckbox += 1
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")
            Next

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='17'>&nbsp;</td></tr>")
            Response.Write("</table>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            'btnRemove.Visible = blnDelete
        End Sub

#End Region
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

        'Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
        '    Dim strQry, arr(), arrTemp(), strTemp As String
        '    Dim i, intCanDelete As Integer
        '    strTemp = Request("chkRemove")
        '    If Trim(strTemp) = "" Then Exit Sub
        '    arrTemp = Split(strTemp, ",")

        '    intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        '    For i = 0 To arrTemp.Length - 1
        '        ' -- Comments -------------------------------------------------
        '        If intCanDelete >= 0 Then
        '            intCanDelete = IIf(Not POFxn.DeleteComment("69", arrTemp(i)), -1, 0)
        '        End If
        '        ' ---------------------------------------------------------------

        '        ' -- Enclosures -------------------------------------------------
        '        If intCanDelete >= 0 Then
        '            intCanDelete = IIf(Not POFxn.DeleteEnclosures("69", arrTemp(i)), -1, 0)
        '        End If

        '        If intCanDelete < 0 Then
        '            CommonFxn.ExecuteQuery("RollBack TRAN")
        '            Exit Sub
        '        Else
        '            strQry = "Delete ClaimAdjustDtl Where ClaimHdrID = '" & arrTemp(i) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete < 0 Then
        '            CommonFxn.ExecuteQuery("RollBack TRAN")
        '            Exit Sub
        '        Else
        '            strQry = "Delete ClaimInv Where ClaimHdrID = '" & arrTemp(i) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete < 0 Then
        '            CommonFxn.ExecuteQuery("RollBack TRAN")
        '            Exit Sub
        '        Else
        '            strQry = "Delete ClaimPODtl Where ClaimHdrID = '" & arrTemp(i) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete < 0 Then
        '            CommonFxn.ExecuteQuery("RollBack TRAN")
        '            Exit Sub
        '        Else
        '            strQry = "Delete ClaimItemDtl Where ClaimHdrID = '" & arrTemp(i) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete < 0 Then
        '            CommonFxn.ExecuteQuery("RollBack TRAN")
        '            Exit Sub
        '        Else
        '            strQry = "Delete ClaimChequeDtl Where ClaimHdrID = '" & arrTemp(i) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete < 0 Then
        '            CommonFxn.ExecuteQuery("RollBack TRAN")
        '            Exit Sub
        '        Else
        '            strQry = "Delete ClaimHdr Where pRowID = '" & arrTemp(i) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If
        '        If intCanDelete < 0 Then
        '            CommonFxn.ExecuteQuery("RollBack TRAN")
        '            Exit Sub
        '        End If
        '        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '            & IIf(intCanDelete, 1, 0) & "`" & FrontObject.removeZeros(arrTemp(i), 3)
        '    Next
        '    CommonFxn.ExecuteQuery("Commit TRAN")
        '    dtDtl = FillData()

        'End Sub

        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String
            iAction = 0

            iAction = (Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 1 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then

                    ' -- Comments -------------------------------------------------
                    If intJobDone >= 0 Then
                        intJobDone = IIf(Not POFxn.DeleteComment("69", arrChk(0)), -1, 0)
                    End If

                    ' -- Enclosures -------------------------------------------------
                    If intJobDone >= 0 Then
                        intJobDone = IIf(Not POFxn.DeleteEnclosures("69", arrChk(0)), -1, 0)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete ClaimAdjustDtl Where ClaimHdrID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete ClaimInv Where ClaimHdrID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete ClaimPODtl Where ClaimHdrID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete ClaimItemQualityDtl Where ClaimItemDtlID IN (Select pRowID From ClaimItemDtl Where ClaimHdrID = '" & arrChk(0) & "')"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete ClaimItemDefectList Where ClaimItemDtlID IN (Select pRowID From ClaimItemDtl Where ClaimHdrID = '" & arrChk(0) & "')"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete ClaimItemDtl_Image Where ClaimItemDtlID IN (Select pRowID From ClaimItemDtl Where ClaimHdrID = '" & arrChk(0) & "')"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete ClaimItemDtl Where ClaimHdrID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete ClaimChequeDtl Where ClaimHdrID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete ClaimHdr Where pRowID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    'ElseIf iAction = 1 Or iAction = 2 Then

                End If

                'strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                '    & IIf(intJobDone, 0, 1) & "`" & FrontObject.removeZeros(arrChk(0), 3)

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intJobDone, 0, 1) & "`" & FrontObject.removeZeros(arrChk(0), 3)

            Next
            dtDtl = FillData()
        End Sub

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('ClaimNav', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Name.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
            'If (Not String.IsNullOrEmpty(sbAddScript)) Then
            '    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSAddScript" & Convert.ToString(Me.ClientID), "<script type='text/javascript' language='javascript'>" & sbAddScript & "</script>", False)
            'End If

        End Sub
    End Class

End Namespace