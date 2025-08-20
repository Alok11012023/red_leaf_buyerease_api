Namespace BuyerEaseBH

    Partial Class FeedbackList
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable

        Public strOptionID, strRemoveStatus, strItemID, arrParamString(), strParamstring As String
        Public strParamText, strpRowID As String
        Public intDtFormat, intPageSize, intMode As Integer

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            'POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("RowID"))
            strpRowID = "DEL0000001"

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))
            
            Me.Title = "Feedback List"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub FillPageCombo()
            Dim intLoop, intCount, intPage, intPageNo As Int16
            Dim strCboText, strCboValue, strKey, strText As String
            Dim dtTemp As DataTable
            Dim litem As ListItem

            strCboValue = "" : strCboText = "" : strText = ""

            dtTemp = FillData()
            cboPage.Items.Clear()
            intPage = 0 : intCount = 0 : intPageNo = 0
            If dtTemp Is Nothing Then Exit Sub

            For intLoop = 0 To dtTemp.Rows.Count - 1
                strKey = dtTemp.Rows(intLoop).Item("pRowID")
                strText = dtTemp.Rows(intLoop).Item("pRowID")
                'strText = FrontObject.removeZeros(dtTemp.Rows(intLoop).Item("IIPONo"), 3)

                strCboValue &= IIf(Trim(strCboValue) = "", "", ", ") & "'" & strKey & "'"
                intCount += 1

                'If strKey = strStyleID Then
                '    intPageNo = intPage
                'End If

                If intCount = 1 Then
                    strCboText = (intPage + 1) & " [" & strText & " - "
                End If

                If intCount = intPageSize Then
                    litem = New ListItem()
                    litem.Text = strCboText & strText & " ]"
                    litem.Value = " QRHdr.pRowID  in (" & strCboValue & ")"
                    cboPage.Items.Add(litem)
                    intPage = intPage + 1
                    intCount = 0 : strCboValue = ""
                End If
            Next

            If intCount >= 1 Then
                litem = New ListItem()
                litem.Text = strCboText & strText & " ]"
                litem.Value = " QRHdr.pRowID  in (" & strCboValue & ")"
                cboPage.Items.Add(litem)
            End If

            If cboPage.Items.Count > 0 Then
                cboPage.SelectedIndex = intPageNo
            End If

            cboPage.Visible = cboPage.Items.Count > 1
            btnPageGo.Visible = cboPage.Items.Count > 1
            btnPageBack.Visible = cboPage.Items.Count > 1 And cboPage.SelectedIndex > 0
            btnPageNext.Visible = cboPage.Items.Count > 1 And cboPage.SelectedIndex < cboPage.Items.Count - 1
        End Sub

        Public Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strQry As String
            strQry = " Select QRHdr.pRowID,  ISNULL(QRHdr.Activityid, '')  as Activityid, QRHdr.ResponsibilityID, QRHdr.CustomerId, QRHdr.VendorId, QRHdr.InspectorId,QRHdr.QRID,  " & _
                " QRHdr.InspectionDt, ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(QRHdr.InspectionLevel, '') as InspectionLevelId, " & _
                " ISNULL(QRHdr.QLMajor,'') as QLMajorId, ISNULL(QRHdr.QLMinor, '') as QLMinorId, " & _
                " QRHdr.AvailableQty, QRHdr.CartonsPacked,QRHdr.CartonsInspected,  " & _
                " QRHdr.Allowedinspectionqty, QRHdr.InspectedQty, QRHdr.Noofdefectivepiece , " & _
                " QRHdr.Criticaldefect, QRHdr.MajorDefect,  QRHdr.MinorDefect," & _
                " ISNULL(QRHdr.Status, '') as StatusID, ISNULL(QRHdr.StatusComments,'') as StatusComments, " & _
                " QRHdr.AcceptedQty, QRHdr.Reinspectiondt, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(umIns.UserName,'') as Inspector, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QRHdr.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QRHdr.recDt) recDt, " & _
                " ISNULL(umQR.UserName,'') As QR, " & _
                " ISNULL(um.UserName,'') As recUserName, " & _
                " ISNULL(Addum.UserName,'') As recAddUserName, " & _
                " IsNull(QLMa.QualityLevel, '') as   QLMajorDescr, " & _
                " IsNull(QLMi.QualityLevel, '') as   QLMinorDescr, " & _
                " Isnull(Act.MainDescr, '') as Activity, " & _
                " IsNull(IL.InspDescr, '') as InspectionLvl, " & _
                " Isnull(Addr.DisplayName, '') as VendorAddr " & _
                " From QRFeedbackhdr QRHdr " & _
                " Left Join UserMaster umIns on umIns.pUserID = QRHdr.InspectorId " & _
                " Left Join UserMaster umQR on umQR.pUserID = QRHdr.QRID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " Left Join UserMaster um On um.pUserID = QRHdr.recUser " & _
                " Left Join UserMaster Addum On Addum.pUserID = QRHdr.recAddUser " & _
                " Left Join QualityLevel QLMa On QLMa.pRowID = QRHDr.QLMajor " & _
                " Left Join QualityLevel QLMi On QLMi.pRowID = QRHDr.QLMinor " & _
                " Left Join GenMst Act On Act.pGenRowID = QRHdr.ActivityID " & _
                " Left Join InsplvlHdr IL On IL.pRowID = QRHdr.InspectionLevel " & _
                " Left Join AssoAddress Addr On Addr.pRowID = QRHdr.VendorAddress " & _
                " Where 1=1 "

            If strList <> "" Then strQry &= " And " & strList

            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( " & _
                    " umIns.UserName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " or Cust.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " or Ven.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " or Act.MainDescr Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                    " or QLMa.QualityLevel Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                    " or QLMi.QualityLevel Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                    " or IL.InspDescr Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                    " or Addr.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                    " ) "
            End If
            'QRHdr.pRowID = '" & strpRowID & "'"
            '------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            dtDtl = Dataset.Tables(0)
            FillData = dtDtl
        End Function
        Public Sub FillGrid()
           
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim strSql, strTnAMsg, strAnchorEntry, strAnchorPOItem, strPORowID, strSetRowID, strAnchorTnA, strAnchorHistory As String
            Dim j, intLoop, intAct, intRework As Integer
            Dim blnApprove, blnDelete, blnPORepeat, blnSetRepeat As Boolean
            Dim dtActivity, dtTechSpecs As DataTable

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Customer</td>")
            Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Vendor</td>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Inspector</td>")
            Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Vendor Address</td>")
            Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Activity</td>")
            Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Inspection Level</td>")
            Response.Write("<td colspan='2' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Quality Level</td>")
            Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Status</td>")
            Response.Write("<td rowspan='2' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Date of Inspection</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Major</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Minor</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            strPORowID = ""
            For j = 0 To dtDtl.Rows.Count - 1
                strSetRowID = ""
                strAnchorEntry = "javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"

                Response.Write("<tr>")

                '' Customer
                Response.Write("<td align='center' valign='top' class='BorderRight BorderTop  XXSmall'>")
                Response.Write("<a class='AncHomePage'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "</a>")
                Response.Write("&nbsp;</td>")

                '' Vendor
                Response.Write("<td align='center' valign='top' class='BorderRight  BorderTop   XXSmall'>")
                Response.Write("<a class='AncHomePage'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("Vendor")) & "</a>")
                Response.Write("&nbsp;</td>")

                '' Inspector
                Response.Write("<td align='center' valign='top' class='BorderRight  BorderTop   XXSmall'>")
                Response.Write("<a class='AncHomePage'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("Inspector")) & "</a>")
                Response.Write("&nbsp;</td>")

                '' Vendor Address
                Response.Write("<td align='center' valign='top' class='BorderRight  BorderTop   XXSmall'>")
                Response.Write("<a class='AncHomePage'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("VendorAddr")) & "</a>")
                Response.Write("&nbsp;</td>")

                '' Activity
                Response.Write("<td align='center' valign='top' class='BorderRight  BorderTop   XXSmall'>")
                Response.Write("<a class='AncHomePage'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("Activity")) & "</a>")
                Response.Write("&nbsp;</td>")

                '' Inspection Level
                Response.Write("<td align='center' valign='top' class='BorderRight  BorderTop   XXSmall'>")
                Response.Write("<a class='AncHomePage'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("InspectionLvl")) & "</a>")
                Response.Write("&nbsp;</td>")

                '' Major 
                Response.Write("<td align='center' valign='top' class='BorderRight  BorderTop   XXSmall'>")
                Response.Write("<a class='AncHomePage'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("QLMajorDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                '' Minor
                Response.Write("<td align='center' valign='top' class='BorderRight  BorderTop   XXSmall'>")
                Response.Write("<a class='AncHomePage'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("QLMinorDescr")) & "</a>")
                Response.Write("&nbsp;</td>")

                '' Status
                Response.Write("<td align='center' valign='top' class='BorderRight  BorderTop   XXSmall'>")
                Response.Write("&nbsp;<img  src='" & IIf(dtDtl.Rows(j).Item("Status") = "65", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue), _
                                                          IIf(dtDtl.Rows(j).Item("Status") = "50", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue))) & "' />")
                Response.Write("&nbsp;</td>")

                '' Date of Inspection 
                Response.Write("<td align='center' valign='top' class='BorderRight  BorderTop   XXSmall'>")
                If Not IsDBNull(dtDtl.Rows(j).Item("InspectionDt")) Then
                    Response.Write("<a class='AncHomePage'  href='" & strAnchorEntry & "'>" & Format(dtDtl.Rows(j).Item("InspectionDt"), "MMM/d/yyyy") & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                'Response.Write("<td align='center' valign='top' class='BorderRight BorderTop  XXSmall'>")
                'Response.Write("<input type='checkbox' name='chkRemove' id='chkRemove' value='" & dtDtl.Rows(j).Item("pRowID") & "'>")
                'Response.Write("&nbsp;</td>")
            Next

            Response.Write("<tr><td class='FourPX BorderTop ' colspan='10'>&nbsp;</td></tr>")
            Response.Write("</table>")

            'btnRemove.Visible = blnDelete And intPOMode = 0 And Trim(strRefID) = ""
        End Sub

        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            FillPageCombo()
            btnPageGo_ServerClick(sender, e)
        End Sub

        Protected Sub btnPageGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageGo.ServerClick
            btnPageBack.Visible = cboPage.SelectedIndex > 0
            btnPageNext.Visible = cboPage.SelectedIndex < cboPage.Items.Count - 1
            If cboPage.Items.Count > 0 Then
                dtDtl = FillData(cboPage.SelectedValue)
            Else
                dtDtl = FillData()
            End If
        End Sub

        Protected Sub btnPageNext_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageNext.ServerClick
            If cboPage.SelectedIndex < cboPage.Items.Count - 1 Then
                cboPage.SelectedIndex = cboPage.SelectedIndex + 1
            End If
            btnPageGo_ServerClick(sender, e)
        End Sub

        Protected Sub btnPageBack_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageBack.ServerClick
            If cboPage.SelectedIndex > 0 Then
                cboPage.SelectedIndex = cboPage.SelectedIndex - 1
            End If
            btnPageGo_ServerClick(sender, e)
        End Sub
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
            sbScript.Append(" InitJS('FEEDBACKLIST', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace