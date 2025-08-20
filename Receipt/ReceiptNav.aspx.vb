Namespace BuyerEaseBH

    Partial Class ReceiptNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable

        Public strOptionID, strStyleID, strParamString, strParamText, arrParamString() As String
        Public strRemoveStatus As String
        Public intDtFormat, intMode As Integer
        Private intActivityColumns As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strParamString = Trim(Request("ParamInfo"))

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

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
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next

            intSelectedPage = Val(Request("hdSelectedPage"))
            '--------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))

            'btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected PO No. ')")

        End Sub

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String
            ' ---------------------------------------------------------------------------
            strSql = "Select Hdr.pRowID,RcptDt,Hdr.AssociateTypeID,Hdr.AssoID," & _
                    "RcptAmount,RcptRemarks,ISNUll(Asso.Name,'') as Name, " & _
                   " DateAdd(ss," & CommonFxn.User.TimeDiff & ", Hdr.recAddDt) recAddDt, " & _
                   " DateAdd(ss," & CommonFxn.User.TimeDiff & ", Hdr.recDt) recDt, " & _
                   " ISNULL(um.UserName,'') As recUserName " & _
                   " from DNRcptHdr Hdr " & _
                    "Left Join AssoHeader Asso on Asso.pRowID=Hdr.AssoID " & _
                    " Left Join UserMaster um on um.pUserID=Hdr.recUser" & _
                    " Where 1=1 "
            If strList <> "" Then strSql &= " And " & strList
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And Hdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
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
                    " ) "
            End If
            '' --------------------------------------------------------

            '' -- Advance Search --------------------------------------
            ' Period
            strValue = ""
            Select Case Val(arrParamString(24))
                Case 1        ' Date of Reciept 
                    strValue = "DNRcptHdr.RcptDt"
                Case 98        ' Date of Creation
                    strValue = "DNRcptHdr.recAddDt"
                Case 99          ' Date of Modification
                    strValue = "DNRcptHdr.recDt"
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            If Trim(strValue) <> "" Then
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""
            End If

            ' Status
            If Val(arrParamString(25)) > 0 Then
                strSql &= " And Convert(int,Hdr.Balance) " & IIf(Val(arrParamString(25)) = 2, "=0", ">0") & " "
            End If

            '--------------------------------------------------------------------------------------

            ''Search
            If Trim(arrParamString(81)) <> "" Then strSql &= " and Hdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            If Trim(arrParamString(82)) <> "" Then strSql &= " and Hdr.VenDorID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(83)) <> "" Then strSql &= " and Hdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            If Trim(arrParamString(84)) <> "" Then strSql &= " and HDr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            If Trim(arrParamString(85)) <> "" Then strSql &= " and HDr.Currency " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")

            strSql &= "Order By Hdr.pRowID Desc"
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)

            ' ---Ashish [4-Jan=2007] To Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------

        End Function


#End Region
#Region "Page Combo Functionality"
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            btnPageBack.Visible = intSelectedPage > 0
            btnPageNext.Visible = intSelectedPage < intTotalPages - 1
            If intTotalPages > 0 Then
                PageNo.Text = (intSelectedPage + 1) & " Of " & intTotalPages
            Else
                PageNo.Text = ""
            End If
            BuildClientSideScript()
        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
        Protected Sub btnPageNext_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageNext.ServerClick
            If intSelectedPage < intTotalPages - 1 Then intSelectedPage += 1
        End Sub
        Protected Sub btnPageBack_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageBack.ServerClick
            If intSelectedPage > 0 Then intSelectedPage -= 1
        End Sub
#End Region

#Region "Delete"
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strQry, arr(), arrTemp(), strTemp As String
            Dim i, intCanDelete As Integer
            strTemp = Request("chkRemAdd")
            If Trim(strTemp) = "" Then Exit Sub
            arrTemp = Split(strTemp, ",")

            intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

            For i = 0 To arrTemp.Length - 1

                If intCanDelete < 0 Then
                    Exit Sub
                End If

                If intCanDelete >= 0 Then
                    '-Remove Dtl
                    strQry = " Delete From DNRcptDtl Where RcptHdrID = '" & Trim(arrTemp(i)) & "' "
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, Trim(arrTemp(i)), "Deletion", "DNRcptDTl")
                End If


                'Remove from Hdr
                If intCanDelete >= 0 Then
                    strQry = " Delete From DNRcptHdr Where pRowID = '" & Trim(arrTemp(i)) & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, Trim(arrTemp(i)), "Deletion", "DNRcptHdr")
                End If

                If intCanDelete >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                    SetRemoveStatus(1, FrontObject.removeZeros(Trim(arrTemp(i)), 3))
                Else
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    SetRemoveStatus(0, FrontObject.removeZeros(Trim(arrTemp(i)), 3))
                End If
            Next

            CommonFxn.ExecuteQuery("Commit TRAN")
            dtDtl = FillData()

        End Sub
        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('RECEIPTNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace