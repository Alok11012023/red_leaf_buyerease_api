Namespace BuyerEaseBH

    Partial Class SmplTechSpec
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtContextInfo, dtSmplTechSpec As DataTable

        Public strOptionID, strSRID, strTemplateTypeID, strTemplateTypeDs, strSpecRowID As String
        Public intDtFormat, intMode As Integer
        Public blnEdit, blnApprove, BlnEditTechSpec, IsAbbrv As Boolean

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strSRID = Trim(Request("SRID"))
            strTemplateTypeID = Trim(Request("TemplateTypeID"))
            BlnEditTechSpec = Val(Request("EditTechSpec")) > 0
            strSpecRowID = Trim(Request("TechSpecRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            IsAbbrv = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~55")) > 0

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)

            btnUpdate.Attributes.Add("onclick", "return callSubmit()")
            ErrorCode2Msg()
            Me.Title = Trim(strTemplateTypeDs)
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strSql As String

            ' -- Load Tech Spec Description ------------------------------------
            strTemplateTypeDs = FrontObject.RetrieveInfo("sysData22", "GenID = '12' And MainID = '" & strTemplateTypeID & "'", "MainDescr")
            If Trim(strTemplateTypeDs) = "" Then Return False
            ' ------------------------------------------------------------------

            ' ======== Load Data ========================================================================================
            ' -- Load Sample Request Header ------------------------------------
            strSql = " Select SmplR.pRowID, SmplR.RecvdDt, SmplR.RqstDT, SmplR.ReqdDt, SmplR.Status, SmplR.TnADays, " & _
                " RqstDT = (Case When SmplR.RqstDT is null Then getdate() Else SmplR.RqstDT End), " & _
                " TnAEndDT = (Case When SmplR.TnAEndDT is null Then (Case When SmplR.ReqdDt is null Then getdate() Else SmplR.ReqdDt End) Else SmplR.TnAEndDT End), " & _
                " SmplR.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Cust.Abbrv,'') as CustomerAbbrv, " & _
                " SmplR.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(Ven.Abbrv,'') as VendorAbbrv, " & _
                " SmplR.ItemID, ItemMst.ItemNo, SmplR.ItemDescr, ISNULL(GenColor.MainDescr,'') As ColorDescr, " & _
                " IsNulL(SmplR.CustRefNo,'') As CustRefNo, IsNulL(SmplR.VenRefNo,'') As VenRefNo, " & _
                " ISNULL(SmplR.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as Team, IsNull(COUM.UserName,'') As TeamCoOrdinator, " & _
                " ISNULL(SmplR.MRTeam,'')  As MRTeamID, ISNULL(mrST.UserName,'') As MRTeam,  " & _
                " ISNULL(SmplR.LRID,'') As LRTeamID,  ISNULL(lrST.UserName,'') As LRTeam, " & _
                " ISNULL(SmplR.QRID,'') As QRTeamID, ISNULL(qrST.UserName,'') As QRTeam, " & _
                " ISNULL(SmplR.QPAID,'') QPATeamID,  ISNULL(qpaST.UserName,'') As QPATeam, "
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " (Case ISNULL(SmplR.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " (Case ISNULL(SmplR.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            Else
                strSql &= " ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' " & _
                    "               Or UserTeams.SubTeamID in (SmplR.TeamID, SmplR.MRTeam, ISNULL(SmplR.QRID, ''), ISNULL(SmplR.QPAID,''), ISNULL(SmplR.LRID, '')) ) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode, "
            End If
            strSql &= " SmplR.recDt " & _
                " From SampleRqstHdr SmplR" & _
                " Left Join AssoHeader Cust On Cust.pRowID = SmplR.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = SmplR.VendorID " & _
                " Left Join ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID " & _
                " Left Join GenMst GenColor On GenColor.pGenRowID = SmplR.ColorID " & _
                " Left Join TeamHdr Team On Team.pRowID = SmplR.TeamID " & _
                " Left Join UserMaster COUM On COUM.pUserID= Team.CoUserID " & _
                " Left Join SubTeamHeader mrST on mrST.pRowID = SmplR.MRTeam " & _
                " Left Join SubTeamHeader qrST on qrST.pRowID = SmplR.QRID " & _
                " Left Join SubTeamHeader lrST on lrST.pRowID = SmplR.LRID " & _
                " Left Join SubTeamHeader qpaST on qpaST.pRowID = SmplR.QPAID " & _
                " Where SmplR.pRowID = '" & strSRID & "' "
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And SmplR.CustomerID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And SmplR.CustBuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " And SmplR.VendorID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And SmplR.VenMerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            End If
            ' ------------------------------------------------------------------

            ' -- Load Enclosure Details ----------------------------------------
            strSql &= "             " & Chr(253) & "           " & _
                " Select SRS.pRowID As SpecRowID, SRS.ISDefault, SRS.Title, SRS.ExtractDescr, " & _
                " ISNULL(SRS.TemplateID,'') as TemplateID, ISNULL(gdT.SubDescr,'') As TemplateDescr, " & _
                " ISNULL(SRS.FileName,'') As FileName, ISNULL(SRS.FileExt,'') As FileExt, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(SRS.FileExt)),'') As FileIcon, " & _
                " SRS.recApproveDt, DateAdd(ss," & CommonFxn.User.TimeDiff & ",SRS.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",SRS.recAddDt) recAddDt, " & _
                " ISNULL(umAppr.UserName,'') As recApprUserName, ISNULL(um.UserName,'') As recUserName, " & _
                " ISNULL(umAdd.UserName,'') As recAddUserName, " & _
                " ApproveFlag = (Case When SRS.recApproveDt is null Then 0 Else 1 End), 0 As RemoveFlag, 0 As recDirty " & _
                " From SampleRqstTechSpecs SRS " & _
                " Left Join GenMst gdT On gdT.GenID = '030' And gdT.MainID = SRS.TemplateTypeID  And gdT.pGenRowID = SRS.TemplateID " & _
                " Left join UserMaster um On um.pUserID = SRS.recUser " & _
                " Left join UserMaster umAdd On umAdd.pUserID = SRS.recAddUser " & _
                " Left join UserMaster umAppr On umAppr.pUserID = SRS.recApproveUser " & _
                " Where SRS.SRID = '" & strSRID & "' And SRS.TemplateTypeID = '" & strTemplateTypeID & "' " & _
                " Order by ISDefault Desc, SpecRowID "
            ' ------------------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            dtContextInfo = Dataset.Tables(0)
            dtSmplTechSpec = Dataset.Tables(1)
            If dtContextInfo.Rows.Count < 1 Then Return False
            If Val(dtContextInfo.Rows(0).Item("TeamMode")) < 0 Then Return False
            ' ===========================================================================================================

            ' -- Set Mode ---------------------------------------------------------
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") Or BlnEditTechSpec
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")

            If dtSmplTechSpec.Rows.Count < 1 Then
                If Not blnEdit Then Return False
                intMode = 1
            ElseIf Val(dtContextInfo.Rows(0).Item("Status")) > 0 Then       ' 20 - Approved, 50 - Closed; 65 - Cancelled
                intMode = 0
            Else
                intMode = IIf(blnEdit, 2, 0)
            End If
            ' ---------------------------------------------------------------------

            inpfileup.Visible = intMode > 0
            btnUpdate.Visible = intMode > 0 And dtSmplTechSpec.Rows.Count > 0
            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplaySRHeader()
            ' ----- Customer, Customer Item Ref., & Request Date -----------------------
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom BorderTop' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom BorderTop' nowrap='nowrap' width='38%'>")
            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("CustomerID") & Chr(34) & ")'>" & Replace(IIf(IsAbbrv AndAlso Trim(dtContextInfo.Rows(0).Item("CustomerAbbrv")) <> "", Trim(dtContextInfo.Rows(0).Item("CustomerAbbrv")), Trim(dtContextInfo.Rows(0).Item("Customer"))), "'", "&#39;") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td class='BorderLeft BorderBottom' valign='middle' nowrap='nowrap' width='2%'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17") & " &nbsp;</td>"))
            Response.Write("<td class='BorderLeft BorderBottom' width='38%'>")
            Response.Write("<input type='text' id='txtCustRefNo' name='txtCustRefNo' maxLength='50' class='InputNoBorder' readonly value='" & Replace(dtContextInfo.Rows(0).Item("CustRefNo"), "'", "&#39;") & "' style='width: 100%' />")
            Response.Write("</td>")

            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Request Date&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' nowrap='nowrap' width='18%'>")
            Response.Write("<input id='txtReciptDate' name='txtReciptDate' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("RqstDT")) & "' readonly class='InputNoBorder' style='width:90px' TabIndex='4'/>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            ' ----- Vendor, Vendor Item Ref., & Required by -----------------------
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' width='38%'>")
            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("VendorID") & Chr(34) & ")'>" & Replace(IIf(IsAbbrv AndAlso Trim(dtContextInfo.Rows(0).Item("VendorAbbrv")) <> "", Trim(dtContextInfo.Rows(0).Item("VendorAbbrv")), Trim(dtContextInfo.Rows(0).Item("Vendor"))), "'", "&#39;") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td class='BorderLeft BorderBottom' valign='middle' nowrap width='2%'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~18") & " &nbsp;</td>"))
            Response.Write("<td class='BorderLeft BorderBottom' width='38%'>")
            Response.Write("<input type='text' id='txtVenRefNo' name='txtVenRefNo' maxLength='50' class='InputNoBorder' readonly value='" & Replace(dtContextInfo.Rows(0).Item("VenRefNo"), "'", "&#39;") & "' style='width: 100%' />")
            Response.Write("</td>")

            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;End Date&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' nowrap='nowrap' width='18%'>")
            Response.Write("<input id='txtReqDt' name='txtReqDt' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("TnAEndDT")) & "' readonly class='InputNoBorder' style='width:90px' TabIndex='4'/>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            ' ----- SKU No. & Style Description -----------------------
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Style No.&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' width='38%'>")
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")'>" & Trim(dtContextInfo.Rows(0).Item("ItemNo")) & "</a>")
            Else
                Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")'>" & FrontObject.removeZeros(dtContextInfo.Rows(0).Item("ItemNo"), 2) & "</a>")
            End If
            Response.Write("&nbsp;" & Trim(dtContextInfo.Rows(0).Item("ColorDescr")) & "&nbsp;")
            Response.Write("&nbsp;</td>")

            Response.Write("<td class='BorderLeftSilver BorderTopSilver BorderRightSilver silver Questions Bold' nowrap='nowrap' align='center' valign='middle' colspan='4' width='60%'>")
            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "SR" & Chr(34) & ", " & Chr(34) & strSRID & Chr(34) & ")'>Sample Description</a>")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("Status") = "20", "Approved", IIf(dtContextInfo.Rows(0).Item("Status") = "50", "Archieve", IIf(dtContextInfo.Rows(0).Item("Status") = "65", "Cancel", ""))) & "</sup></span>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ----- M R & Style Description ----------------------->
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;M R&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' width='38%'>")
            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("MRTeamID") & Chr(34) & ")'>" & Replace(dtContextInfo.Rows(0).Item("MRTeam"), "'", "&#39;") & "</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td class='BorderLeftSilver BorderBottomSilver BorderRightSilver' valign='middle' nowrap width='60%' colspan='4' rowspan='3'>")
            Response.Write("<textarea id='txtStyleDescr' name='txtStyleDescr' tabindex='4' cols='14' rows='4' class='inputNoBorder' style='width:100%' readOnly >" & dtContextInfo.Rows(0).Item("ItemDescr") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' ----- Team ----------------------------->
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' width='38%'>")
            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "TEM" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("TeamID") & Chr(34) & ")'>" & Replace(dtContextInfo.Rows(0).Item("Team"), "'", "&#39;") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            ' ----- Coordinator ----------------------->
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' width='38%'>")
            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "TEM" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("TeamID") & Chr(34) & ")'>" & Replace(dtContextInfo.Rows(0).Item("TeamCoOrdinator"), "'", "&#39;") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            '<!------------ Template & Generate ------------------------------------------->
            '    <tr>
            '        <td align="left" class="BorderBottom" colspan="4" nowrap="nowrap" valign="middle">
            '            <%
            'Response.Write("<input id='txtTemplateDescr' name='txtTemplateDescr' type='text' value='" & Replace(dtSmplTechSpec.Rows(0).Item("TemplateDescr"), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:96%' />")
            'Response.Write("<input id='hdTemplateID' name='hdTemplateID' type='hidden' value='" & dtSmplTechSpec.Rows(0).Item("TemplateID") & "' />")
            'If intMode > 0 Then
            '    Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='89'>")
            'End If
            '            %>
            '        </td>
            '        <td align="right" class="BorderLeft BorderRight BorderBottom" nowrap="nowrap" valign="middle" width="1%">
            '            &nbsp;<a class='AncHomePage' href='javascript:EditGenDef("030","<%=strTemplateTypeID%>")'>Template</a>&nbsp;
            '        </td>
            '        <td align="right" class="BorderRight BorderBottom" nowrap="nowrap" valign="middle" width='1%'>
            '            <input id="btnGenerate" class="InputButtonBorder XXSmall" name="btnGenerate"  style="width: 80px; height: 20px" type="submit" value="Generate" runat="server" />
            '            &nbsp;
            '        </td>
            '    </tr>


        End Sub
        Public Sub DisplaySpecList()
            If IsNothing(dtSmplTechSpec) Then Exit Sub
            If dtSmplTechSpec.Rows.Count < 1 Then Exit Sub

            Dim j As Integer
            Dim strValue, strAnchorEDIFile As String

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='3%' colspan='3' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderRightWhite BorderBottomSilver'>&nbsp;</td>")
            Response.Write("<td width='35%' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver'>Title</td>")
            Response.Write("<td width='50%' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver'>Extract</td>")
            Response.Write("<td width='10%' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver'>Template</td>")
            Response.Write("<td width='1%' valign=middle align=center class='silver Bold XXSmall BorderRightWhite BorderBottomSilver'>Approve")
            If dtSmplTechSpec.Rows.Count > 1 And blnApprove Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkTSApprove, this.checked)'>")
            Response.Write("</td>")
            Response.Write("<td width='1%' valign=middle align=center class='silver Bold XXSmall BorderBottomSilver BorderRightSilver'>Remove")
            If dtSmplTechSpec.Rows.Count > 1 And intMode > 0 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkTSRemove, this.checked)'>")
            Response.Write("</td>")
            Response.Write("</tr>")

            '-------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            For j = 0 To dtSmplTechSpec.Rows.Count - 1

                Response.Write("<tr>")

                ' Sr No.
                Response.Write("<td width='1%' class='BorderLeftSilver BorderBottom BorderRight Questions' align=right valign=top nowrap>")
                Response.Write("<input type='hidden' name='hdSpecRowID' id='hdSpecRowID' value='" & Trim(dtSmplTechSpec.Rows(j).Item("SpecRowID")) & "' />")
                Response.Write("" & Format(j + 1, "0") & ".&nbsp;</td>")

                ' Set Default
                Response.Write("<td  width='1%' valign=top align=center class='BorderRight BorderBottom'>")
                Response.Write("<Input type=radio id=rdIsDeafult name=rdIsDeafult value='" & dtSmplTechSpec.Rows(j).Item("SpecRowID") & "' " & IIf(j = 0 Or Val(dtSmplTechSpec.Rows(j).Item("IsDefault")) = 1, " checked ", "") & " " & IIf(intMode > 0, " ", " disabled ") & " />")
                Response.Write("</td>")

                ' File Icon
                Response.Write("<td width='1%' class=' BorderRight BorderBottom' align=left valign=top Nowrap>")
                If Trim(dtSmplTechSpec.Rows(j).Item("FileName")) <> "" Then
                    If Trim(dtSmplTechSpec.Rows(j).Item("FileIcon")) <> "" Then
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                            & "images/" & Trim(dtSmplTechSpec.Rows(j).Item("FileIcon"))
                    Else
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                    End If
                    strAnchorEDIFile = "ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/TechSpecs/" _
                        & Trim(dtSmplTechSpec.Rows(j).Item("FileName")) & Chr(34) & ")"
                    Response.Write("<img style='CURSOR: pointer' alt='View' src='" & strValue & "' onclick='" & strAnchorEDIFile & "' />")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Title
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<input type='text' name='txtTitle' id='txtTitle' value='" & Replace(Trim(dtSmplTechSpec.Rows(j).Item("Title")), "'", "&#39;") & "' maxlength='100' " & IIf(intMode > 0 And IsDBNull(dtSmplTechSpec.Rows(j).Item("recApproveDt")), "", " readOnly ") & " class='InputNoBorder Questions' style='width:100%' />")
                Response.Write("</td>")

                ' Extract
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<textarea id='txtExtractDescr' name='txtExtractDescr' rows='3' class='inputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,1000)' " & IIf(intMode > 0 And IsDBNull(dtSmplTechSpec.Rows(j).Item("recApproveDt")), "", " readOnly ") & ">" & Trim(dtSmplTechSpec.Rows(j).Item("ExtractDescr")) & "</textarea>")
                Response.Write("</td>")

                ' Template
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("" & Replace(Trim(dtSmplTechSpec.Rows(j).Item("TemplateDescr")), "'", "&#39;") & "")
                Response.Write("&nbsp;</td>")

                ' Approved By
                Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom Questions'>")
                Response.Write("<input type=checkbox id=chkTSApprove name=chkTSApprove value='" & dtSmplTechSpec.Rows(j).Item("SpecRowID") & "' " & IIf(Val(dtSmplTechSpec.Rows(j).Item("ApproveFlag")) = 1, " checked ", "") & " " & IIf(blnApprove And intMode > 0, "", " disabled ") & " />")
                If Not IsDBNull(dtSmplTechSpec.Rows(j).Item("recApproveDt")) Then
                    strValue = CommonFxn.DateCheck.DateToString(dtSmplTechSpec.Rows(j).Item("recApproveDt")) _
                        & "<br />" & Trim(dtSmplTechSpec.Rows(j).Item("recApprUserName"))
                    Response.Write("<br />" & strValue & "")

                End If
                Response.Write("&nbsp;</td>")

                ' Delete
                Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom BorderRightSilver'>")
                Response.Write("<input type=checkbox id=chkTSRemove name=chkTSRemove value='" & dtSmplTechSpec.Rows(j).Item("SpecRowID") & "' " & IIf(Val(dtSmplTechSpec.Rows(j).Item("RemoveFlag")) = 1, " checked ", "") & " " & IIf(intMode > 0 And IsDBNull(dtSmplTechSpec.Rows(j).Item("recApproveDt")), "", " disabled ") & " />")
                Response.Write("&nbsp;</td>")

            Next

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & 11 & "'>&nbsp;</td></tr>")
            Response.Write("</table>")

            btnUpdate.Visible = intMode > 0 And dtSmplTechSpec.Rows.Count > 0
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim i As Integer
            Dim strQry As String
            Dim blnDtlDirty As Boolean

            ' -- Get Values to Data Table ----------------------------
            blnDtlDirty = GetTechSpechDetails()
            ' --------------------------------------------------------

            ' -- Server-side Validations -----------------------------
            '       - None -
            ' --------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to the Database")
                Exit Sub
            End If

            ' -- Save TnA Details ------------------------------------
            If blnDtlDirty Then
                For i = 0 To dtSmplTechSpec.Rows.Count - 1
                    If dtSmplTechSpec.Rows(i).Item("recDirty") = 1 Then
                        If Trim(dtSmplTechSpec.Rows(i).Item("SpecRowID")) = "" Then
                            If dtSmplTechSpec.Rows(i).Item("RemoveFlag") = 0 Then
                                ' Though Insert, but nore required
                            End If
                        Else
                            If dtSmplTechSpec.Rows(i).Item("RemoveFlag") = 0 Then   ' Update
                                strQry = " Update SampleRqstTechSpecs Set " & _
                                    " IsDefault = " & dtSmplTechSpec.Rows(i).Item("IsDefault") & ", " & _
                                    " Title = '" & Replace(dtSmplTechSpec.Rows(i).Item("Title"), "'", "''") & "', " & _
                                    " ExtractDescr = '" & Replace(dtSmplTechSpec.Rows(i).Item("ExtractDescr"), "'", "''") & "', "
                                If blnApprove Then
                                    If dtSmplTechSpec.Rows(i).Item("ApproveFlag") = 1 Then
                                        strQry &= " recApproveDt = getdate(), recApproveUser = '" & CommonFxn.User.ID & "', "
                                    Else
                                        strQry &= " recApproveDt = null, recApproveUser = null, "
                                    End If
                                End If
                                strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                                    " Where pRowID = '" & Trim(dtSmplTechSpec.Rows(i).Item("SpecRowID")) & "' "
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("RollBack Tran")
                                    ErrorCode2Msg("Could not Update " & Trim(strTemplateTypeDs) & " " & Trim(Replace(dtSmplTechSpec.Rows(i).Item("Title"), "'", "''")) & "!")
                                    Exit Sub
                                End If
                            Else                                                    ' Delete
                                ' Delete Record
                                strQry = " Delete SampleRqstTechSpecs " & _
                                    " Where pRowID = '" & Trim(dtSmplTechSpec.Rows(i).Item("SpecRowID")) & "' "
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("RollBack Tran")
                                    ErrorCode2Msg("Could not Delete " & Trim(strTemplateTypeDs) & " " & Trim(Replace(dtSmplTechSpec.Rows(i).Item("Title"), "'", "''")) & "!")
                                    Exit Sub
                                End If

                                ' Delete File
                                Try
                                    strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                                        & "TechSpecs\" & Trim(dtSmplTechSpec.Rows(i).Item("FileName"))
                                    IO.File.Delete(strQry)
                                Catch ex As Exception
                                    CommonFxn.ExecuteQuery("RollBack Tran")
                                    ErrorCode2Msg("Could not Delete File " & Trim(strTemplateTypeDs) & " " & Trim(Replace(dtSmplTechSpec.Rows(i).Item("Title"), "'", "''")) & "!")
                                    Exit Sub
                                End Try
                            End If
                        End If
                    End If
                Next
            End If
            ' --------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            LoadData()
            ErrorCode2Msg("")
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Get Data "
        Private Function GetTechSpechDetails() As Boolean
            Dim strTemp, arrTemp(), arrval() As String
            Dim dr() As DataRow
            Dim i As Integer
            Dim blnDtlDirty As Boolean

            strTemp = Trim(Request("hdSave"))
            If Trim(strTemp) = "" Then Return True
            arrTemp = Split(strTemp, "|~!")

            For i = 0 To arrTemp.Length - 1
                arrval = Split(arrTemp(i), "|")
                If arrval.Length < 4 Then ReDim Preserve arrval(5)
                dr = dtSmplTechSpec.Select("SpecRowID = '" & arrval(0) & "' ")
                If dr.Length > 0 Then
                    If dr(0).Item("Title") = Trim(arrval(1)) _
                            Or dr(0).Item("ExtractDescr") = Trim(arrval(2)) _
                            Or dr(0).Item("ISDefault") = Val(arrval(3)) _
                            Or dr(0).Item("ApproveFlag") = Val(arrval(4)) _
                            Or dr(0).Item("RemoveFlag") = Val(arrval(5)) Then
                        dr(0).Item("Title") = Trim(arrval(1))
                        dr(0).Item("ExtractDescr") = Trim(arrval(2))
                        dr(0).Item("ISDefault") = Val(arrval(3))
                        dr(0).Item("ApproveFlag") = Val(arrval(4))
                        dr(0).Item("RemoveFlag") = Val(arrval(5))
                        dr(0).Item("recDirty") = 1
                        blnDtlDirty = True
                    End If
                End If
            Next
            Return blnDtlDirty
        End Function

#End Region

#End Region

#Region " Upload File "
        Protected Sub btnUpload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpload.ServerClick
            Dim strQry, strNewID, strFile, strFileName, strTitle, strFileExtn, xtr() As String
            Dim dblFileSize As Double
            Dim dtCreation, dtModified As Date

            ' -- Get File Details ------------------------------------------------
            strFile = inpfileup.PostedFile.FileName
            ' dtCreation = IO.File.GetCreationTime(strFile)
            ' dtModified = IO.File.GetLastWriteTime(strFile)
            dblFileSize = inpfileup.PostedFile.ContentLength / 1024

            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then
                ErrorCode2Msg("Please specify the file to upload!")
                Exit Sub
            End If

            xtr = Split(strFileName, ".")
            strTitle = Trim(xtr(0))
            strFileExtn = Trim(xtr(UBound(xtr)))
            ' --------------------------------------------------------------------

            ' -- Server-side Validation ------------------------------------------
            '       - None -
            ' --------------------------------------------------------------------

            ' -- Save File Log ---------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            strNewID = CommonFxn.GenerateNewID("SampleRqstTechSpecs")
            strQry = " Insert Into SampleRqstTechSpecs ( pRowID, LocID, SRID, TemplateTypeID, TemplateID, IsDefault, " & _
                " Title, ExtractDescr, FileName, FileExt, FileSize,recUser, recAddUser) " & _
                " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strSRID & "', '" & strTemplateTypeID & "', null, " & _
                " " & IIf(dtSmplTechSpec.Rows.Count > 0, 0, 1) & ", " & _
                " '" & Replace(strTitle, "'", "''") & "', '" & Replace(strTitle, "'", "''") & "', " & _
                " '" & Trim(strNewID) & "." & Trim(strFileExtn) & "', '" & Trim(strFileExtn) & "', " & dblFileSize & ", " & _
                " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Insert " & Trim(strTemplateTypeDs) & "!")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' -- Upload File to Server -------------------------------------------
            strFileName = Trim(strNewID) & "." & Trim(strFileExtn)
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                & "TechSpecs\" & strNewID & "." & strFileExtn

            Try
                inpfileup.PostedFile.SaveAs(strFile)

            Catch ex As Exception
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg(ex.Message)
                Exit Sub
            End Try
            ' --------------------------------------------------------------------

            CommonFxn.ExecuteQuery("COMMIT TRAN")
            LoadData()
            ErrorCode2Msg("")
        End Sub
#End Region

#Region " Generate Using Template "
        Protected Sub btnGenerateUsingTemplate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnGenerateUsingTemplate.ServerClick
            Dim strQry, strTemplateID, strNewID, strFileName, strTitle, strFileExtn, xtr(), strSourceFolder, strDestFolder As String
            Dim dblFileSize As Double
            Dim dtCreation, dtModified As Date

            strTemplateID = Trim(Request("hdTemplateID"))
            If Trim(strTemplateID) = "" Then
                ErrorCode2Msg("Please specify the templaye to Import!")
                Exit Sub
            End If


            ' -- Get File Details ------------------------------------------------
            strQry = "Select SubDescr, ImageName, ImageExtn from GenMst " & _
                " Where GenID = '030' And MainID = '" & strTemplateTypeID & "' " & _
                "       And pGenRowID = '" & strTemplateID & "' " & _
                "       And ImageName <> '' And ImageExtn <> '' "
            Dataset = CommonFxn.GetData(strQry)

            If Dataset.Tables(0).Rows.Count < 1 Then
                ErrorCode2Msg("Could not locate the template. Cannot generate " & Trim(strTemplateTypeDs) & "!")
                Exit Sub
            End If

            strFileName = Dataset.Tables(0).Rows(0).Item("ImageName")
            strFileExtn = Dataset.Tables(0).Rows(0).Item("ImageExtn")

            xtr = Split(strFileName, ".")
            strTitle = Trim(xtr(0))
            ' --------------------------------------------------------------------

            ' -- Server-side Validation ------------------------------------------
            '       - None -
            ' --------------------------------------------------------------------

            ' -- Save File Log ---------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            strNewID = CommonFxn.GenerateNewID("SampleRqstTechSpecs")
            strQry = " Insert Into SampleRqstTechSpecs ( pRowID, LocID, SRID, TemplateTypeID, TemplateID, IsDefault, " & _
                " Title, ExtractDescr, FileName, FileExt, FileSize,recUser, recAddUser) " & _
                " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strSRID & "', '" & strTemplateTypeID & "', '" & strTemplateID & "', " & _
                " " & IIf(dtSmplTechSpec.Rows.Count > 0, 0, 1) & ", " & _
                " '" & Replace(strTitle, "'", "''") & "', '" & Replace(strTitle, "'", "''") & "', " & _
                " '" & Trim(strNewID) & "." & Trim(strFileExtn) & "', '" & Trim(strFileExtn) & "', " & dblFileSize & ", " & _
                " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Insert " & Trim(strTemplateTypeDs) & "!")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' -- Upload File to Server -------------------------------------------
            Try
                strDestFolder = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "TechSpecs\"
                strSourceFolder = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "images" & "\"
                CommonFxn.FileTransfer.CopyFile(strSourceFolder, strDestFolder, strFileName, strNewID & "." & strFileExtn)

            Catch ex As Exception
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg(ex.Message)
                Exit Sub
            End Try
            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")

            ' -- Refresh Data ----------------------------------------------------
            LoadData()
            ErrorCode2Msg("")
            ' --------------------------------------------------------------------
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SMPLTECHSPEC', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace

