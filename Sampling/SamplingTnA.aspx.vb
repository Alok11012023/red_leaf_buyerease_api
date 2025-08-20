Namespace BuyerEaseBH

    Partial Class SamplingTnA
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtContextInfo, dtTnADtl, dtColorDtl, dtComponentDtl, dtFormConfig As New DataTable

        Public strOptionID, strSRID, strTnAType, strContextID, strContextString As String
        Public strProductID, strBuyerID, arrContext(), strTeamCombo, strAssoCombo, strUserTeam As String
        Public intDtFormat, intParentID As Integer
        Public blnTarget, blnActual, blnViewCommentLog, blnResp, blnCanPlanOnHoliday, blnMaintainTargetRevisionLog, IsAbbrv As Boolean

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(SamplingTnA))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strSRID = Trim(Request("pRowID"))
            strContextID = Trim(Request("ContextID"))
            intParentID = Val(Request("ParentID"))

            arrContext = strContextID.Split("|")
            If arrContext.Length < 2 Then ReDim Preserve arrContext(1)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0
            IsAbbrv = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~55")) > 0

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            btnUpdate.Attributes.Add("onclick", "return SamplingTnA_SaveTnA()")

            Me.Title = "Activity Calendar" & IIf(Trim(strContextString) = "", "", " - " & Trim(strContextString))
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("SAMPLETNAENTRY")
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
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function CheckIfHoliday(ByVal strDate As String, ByVal intDirection As Integer) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            Return FrontObject.IsHoliday(strDate, 0)
        End Function
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim intLoop As Integer
            Dim strSql As String

            '-------- Load Header ---------------------------------------------
            strSql = " Select SmplR.pRowID, SmplR.RecvdDt, SmplR.RqstDT, SmplR.ReqdDt, SmplR.Status, SmplR.TnADays, " & _
                " RqstDT = (Case When SmplR.RqstDT is null Then getdate() Else SmplR.RqstDT End), " & _
                " TnAEndDT = (Case When SmplR.TnAEndDT is null Then (Case When SmplR.ReqdDt is null Then getdate() Else SmplR.ReqdDt End) Else SmplR.TnAEndDT End), " & _
                " SmplR.CustomerID, ISNULL(Cust.DisplayName,'') as Customer,  ISNULL(Cust.Abbrv,'') as CustomerAbbrv, " & _
                " SmplR.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(Ven.Abbrv,'') as VendorAbbrv, " & _
                " SmplR.ItemID, ItemMst.ItemNo, SmplR.ItemDescr, ISNULL(SmplR.ColorID,'') As ColorID, ISNULL(GenColor.MainDescr,'') As ColorDescr, " & _
                " IsNulL(SmplR.CustRefNo,'') As CustRefNo, IsNulL(SmplR.VenRefNo,'') As VenRefNo, " & _
                " SmplR.ItemID, ISNULL(ItemMst.STTnAID,ISNULL(cust.SRWorkFlowID,gdProd.SubDescr)) as TnAID, " & _
                "       ISNULL(TnAMst.ProdRoute,'') As TnADescr, ISNULL(TnAMst.CalenderDays,0) As TnADays, " & _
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
                " Left Join GenMst gdProd On gdProd.pGenRowID = ItemMst.ProdID And gdProd.GenID ='035' " & _
                " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(ItemMst.STTnAID,ISNULL(cust.SRWorkFlowID,gdProd.SubDescr)) " & _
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
            '------------------------------------------------------------------

            ' -- Load Color Matix ---------------------------------------------
            strSql &= "         " & Chr(253) & "            " & _
                " Select SC.pRowID, SC.ColorID, GenMst.MainDescr As ColorDescr " & _
                " From SampleRqstColor SC " & _
                " Inner Join GenMst ON GenMst.pGenRowID = SC.ColorID " & _
                " Where SRID = '" & Trim(strSRID) & "' " & _
                " Order by pRowID "
            '------------------------------------------------------------------

            ' -- Load Component Matrix ------------------------------------------------
            strSql &= "          " & Chr(253) & "            " & _
              " Select pRowID, CompDescr " & _
              " From SampleComponent " & _
              " Where SRID = '" & Trim(strSRID) & "' " & _
              " Order by pRowID "
            ' -------------------------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            dtContextInfo = Dataset.Tables(0)
            dtColorDtl = Dataset.Tables(1)
            dtComponentDtl = Dataset.Tables(2)
            If dtContextInfo.Rows.Count < 1 Then Return False
            If Val(dtContextInfo.Rows(0).Item("TeamMode")) < 0 Then Return False
            '----------------------------------------------------------------------------

            ' -- User Rights ------------------------------------------------------------
            blnTarget = False : blnActual = False
            If Val(dtContextInfo.Rows(0).Item("Status")) < 1 Then
                If CommonFxn.User.ContactType < 1 Then blnTarget = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
                blnActual = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "036")
            End If
            blnViewCommentLog = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "037")

            If Not blnTarget And Not blnActual Then If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") Then Return False
            btnUpdate.Visible = (blnTarget Or blnActual)
            '----------------------------------------------------------------------------

            '-- Load Activity List ------------------------------------------------------
            If blnTarget Then POFxn.GenerateSampleTnA(strSRID, dtColorDtl, dtComponentDtl, False)
            '----------------------------------------------------------------------------

            '-- Load Activity List ------------------------------------------------------
            strSql = "Select SmplTnA.pRowID As TnAID, SmplTnA.Remarks, " & _
                " SmplTnA.ActivityID, ISNULL(gd.MainDescr,'') As TnADescr, " & _
                " ISNULL(SmplTnA.SRColorRowID,'') As SRColorRowID, ISNULL(SC.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
                " ISNULL(SmplTnA.SRComponentRowID,'') As SRComponentRowID, ISNULL(SRComp.CompDescr,'') As ComponentDescr, " & _
                " ISNULL(gd.numVal4,0) As IsColor, ISNULL(gd.numVal6,0) As IsComponent, ISNULL(gd.numVal3,0) As ActivityType,  0 As Resubmit, " & _
                " SmplTnA.StartEstimatedDt, SmplTnA.StartEstimatedDt As OriginalStartEstimatedDt, dbo.IsHoliday(SmplTnA.StartEstimatedDt) As StartIsHoliday, " & _
                " SmplTnA.EstimatedDt, SmplTnA.EstimatedDt As OriginalEstimatedDt, dbo.IsHoliday(SmplTnA.EstimatedDt) As IsHoliday, " & _
                " ActivityDays = ISNULL((CASE WHEN SmplTnA.StartActualDt is not null AND DATEDIFF(dd, SmplTnA.StartActualDt, SmplTnA.EstimatedDt) >= 0 " & _
                "                   THEN DATEDIFF(dd, SmplTnA.StartActualDt, SmplTnA.EstimatedDt) " & _
                "                   ELSE DATEDIFF(dd, SmplTnA.StartEstimatedDt, SmplTnA.EstimatedDt) " & _
                "                END),0), " & _
                " 0 As EstimatedDtRevisionReason, Convert(varchar(2000),'') As EstimatedDtRevisionRemarks, " & _
                " SmplTnA.StartActualDt, SmplTnA.ActualDt, " & _
                " IsNull(SmplTnA.SubTeamID, '') As SubTeamID, IsNulL(ST.UserName, '') As STDescr, SmplTnA.JointResponsibilityID As JointID, " & _
                " SmplTnA.NotRqd, 0 as recDirty, 1 as IsSelected, " & _
                " " & _
                " ISNULL(sAct.SubID,'') As SubActivityID, ISNULL(uAct.SubDescr,ISNULL(sAct.SubDescr,'')) As SubActivityDescr, " & _
                " ISNULL(uAct.Priviledge,ISNULL(sAct.Priviledge,0)) As SubActivityJointID, " & _
                " SubActivityActionString = (Case When ISNULL(gd.numVal5,0) > 0 And ISNULL(sAct.MoreInfo,'') <> '' Then ISNULL(sAct.MoreInfo,'') Else ISNULL(sAct.AddOnInfo,'') End), " & _
                " SmplTnA.SubActEstimatedDt, Convert(datetime, null) As NullDt, " & _
                " Convert(char(2),'0') As SubActivityNextAction, Convert(varchar(50),'') As SubActivityNextActionDs, " & _
                " Convert(datetime, null) As SubActActualDt, Convert(varchar(100),'') As SubActivityNextActionRemarks, " & _
                " 0 As SubActivityDeleteLastAction, " & _
                " " & _
                " SubActCount = ISNULL((Select Count(*) from SmplTnASubActDtl e1 Where e1.SmplTnAID = SmplTnA.pRowID),0), " & _
                " EnclCount = ISNULL((Select Count(*) from Enclosures e1 Where e1.ContextType = '63' And e1.ContextID = SmplTnA.pRowID),0), " & _
                " CommentCount = ISNULL((Select Count(pRowID) From Comment " & _
                "               Where ContextID = SmplTnA.pRowID And ContextType = '63'),0), 0 As CommentLog, " & _
                " SmplTnA.ediDt, 0 As ActualDtDirty " & _
                " From SmplTnA  " & _
                " Left Join GenMst gd on gd.GenID = '047' And gd.pGenRowID = SmplTnA.ActivityID " & _
                " Left Join SubTeamHeader ST on ST.pRowID  = SmplTnA.SubTeamID " & _
                " Left Join SampleRqstColor SC on SC.pRowID  = SmplTnA.SRColorRowID " & _
                " Left Join GenMst gdColor on gdColor.GenID = '010' And gdColor.pGenRowID = SC.ColorID " & _
                " Left Join SampleComponent SRComp on SRComp.pRowID = SmplTnA.SRComponentRowID " & _
                " " & _
                " Left Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gd.numVal3 And sAct.SubID = SmplTnA.SubActDueID " & _
                " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID " & _
                " " & _
                " Where SmplTnA.SRID = '" & Trim(strSRID) & "' " & _
                " Order by SmplTnA.EstimatedDt, SmplTnA.pRowID "
            ''----------------------------------------------------------------------------
            '--- Load User's Team String ------------------------------------------------
            strSql &= "     " & Chr(253) & "        " & _
                " Select SubTeamID from UserTeams Where UserID = '" & CommonFxn.User.ID & "' Group by SubTeamID "
            '----------------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtTnADtl = Dataset.Tables(0)

            '--- Build User Team String -------------------------------------------------
            strUserTeam = ""
            For intLoop = 0 To Dataset.Tables(1).Rows.Count - 1
                strUserTeam &= "|" & Dataset.Tables(1).Rows(intLoop).Item("SubTeamID") & "|"
            Next
            '----------------------------------------------------------------------------
            ' -- Build Team Combo - Responsibilities ------------------------------------
            strTeamCombo = ""
            If Trim(dtContextInfo.Rows(0).Item("MRTeam")) <> "" Then strTeamCombo &= IIf(Trim(strTeamCombo) = "", "", "|") & Trim(dtContextInfo.Rows(0).Item("MRTeam")) & "~" & Trim(dtContextInfo.Rows(0).Item("MRTeamID"))
            If Trim(dtContextInfo.Rows(0).Item("QRTeam")) <> "" Then strTeamCombo &= IIf(Trim(strTeamCombo) = "", "", "|") & Trim(dtContextInfo.Rows(0).Item("QRTeam")) & "~" & Trim(dtContextInfo.Rows(0).Item("QRTeamID"))
            If Trim(dtContextInfo.Rows(0).Item("LRTeam")) <> "" Then strTeamCombo &= IIf(Trim(strTeamCombo) = "", "", "|") & Trim(dtContextInfo.Rows(0).Item("LRTeam")) & "~" & Trim(dtContextInfo.Rows(0).Item("LRTeamID"))
            If Trim(dtContextInfo.Rows(0).Item("QPATeam")) <> "" Then strTeamCombo &= IIf(Trim(strTeamCombo) = "", "", "|") & Trim(dtContextInfo.Rows(0).Item("QPATeam")) & "~" & Trim(dtContextInfo.Rows(0).Item("QPATeamID"))

            strAssoCombo = "Employee~0"
            If CommonFxn.ApplicationValues.Item("NoOfCustomers") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Customer~1"
            End If
            If CommonFxn.ApplicationValues.Item("NoOfVendors") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Vendor~2"
            End If
            'If CommonFxn.ApplicationValues.Item("NoOfLiasionAgencies") >= 0 Then
            '    strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Agencies~21"
            'End If
            ''----------------------------------------------------------------------------
            blnMaintainTargetRevisionLog = False
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~54")) < 1 Then
                blnMaintainTargetRevisionLog = dtTnADtl.Select("StartActualDt is not null Or ActualDt is not null Or SubActCount + EnclCount + CommentCount > 0").Length > 0
            End If
            ' ===========================================================================================================
            Return True
        End Function
#End Region

#Region " Display Header "
        Public Sub DisplaySRHeader()

            ' ----------- Customer, Customer Item Ref., & Request Date ----------------------------
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom BorderTop' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom BorderTop' nowrap='nowrap' width='38%'>")
            Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("CustomerID") & Chr(34) & ")'>" & Replace(IIf(IsAbbrv AndAlso Trim(dtContextInfo.Rows(0).Item("CustomerAbbrv")) <> "", Trim(dtContextInfo.Rows(0).Item("CustomerAbbrv")), Trim(dtContextInfo.Rows(0).Item("Customer"))), "'", "&#39;") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' valign='middle' nowrap='nowrap' width='2%'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17")) & "</td>")
            Response.Write("<td class='BorderLeft BorderBottom' width='38%'>")
            Response.Write("<input type='text' id='txtCustRefNo' name='txtCustRefNo' maxLength='50' class='InputNoBorder' readonly value='" & Replace(dtContextInfo.Rows(0).Item("CustRefNo"), "'", "&#39;") & "' style='width: 100%' />")
            Response.Write("</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Request Date&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' nowrap='nowrap' width='18%'>")
            Response.Write("<input id='txtReciptDate' name='txtReciptDate' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("RqstDT")) & "' readonly class='InputNoBorder' style='width:90px' TabIndex='4'/>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------------------

            ' ----------- Vendor, Vendor Item Ref., & Required by ----------------------------------
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' width='38%'>")
            Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("VendorID") & Chr(34) & ")'>" & Replace(IIf(IsAbbrv AndAlso Trim(dtContextInfo.Rows(0).Item("VendorAbbrv")) <> "", Trim(dtContextInfo.Rows(0).Item("VendorAbbrv")), Trim(dtContextInfo.Rows(0).Item("Vendor"))), "'", "&#39;") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' valign='middle' nowrap width='2%'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~18")) & "</td>")
            Response.Write("<td class='BorderLeft BorderBottom' width='38%'>")
            Response.Write("<input type='text' id='txtVenRefNo' name='txtVenRefNo' maxLength='50' class='InputNoBorder' readonly value='" & Replace(dtContextInfo.Rows(0).Item("VenRefNo"), "'", "&#39;") & "' style='width: 100%' />")
            Response.Write("</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;End Date&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderRight BorderBottom' nowrap='nowrap' width='18%'>")
            Response.Write("<input id='txtReqDt' name='txtReqDt' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("TnAEndDT")) & "' readonly class='InputNoBorder' style='width:90px' TabIndex='4'/>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------------------

            ' ----------- SKU No. & Style Description ---------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Style No.&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' width='38%'>")
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")'>" & Trim(dtContextInfo.Rows(0).Item("ItemNo")) & "</a>")
            Else
                Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("ItemID") & Chr(34) & ")'>" & FrontObject.removeZeros(dtContextInfo.Rows(0).Item("ItemNo"), 2) & "</a>")
            End If
            Response.Write("&nbsp;" & Trim(dtContextInfo.Rows(0).Item("ColorDescr")) & "&nbsp;")
            Response.Write("&nbsp;</td>")
            Response.Write("<td class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold' nowrap='nowrap' align='center' valign='middle' colspan='4' width='60%'>")
            Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "SRE" & Chr(34) & ", " & Chr(34) & strSRID & Chr(34) & ")'>Sample Description</a>")
            Response.Write("&nbsp;<span class='ErrorMessage Bold'><sup>" & IIf(dtContextInfo.Rows(0).Item("Status") = "20", "Approved", IIf(dtContextInfo.Rows(0).Item("Status") = "50", "Archieve", IIf(dtContextInfo.Rows(0).Item("Status") = "65", "Cancel", ""))) & "</sup></span>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------------------

            ' ----------- M R & Style Description -------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;M R&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' width='38%'>")
            Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "SUBT" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("MRTeamID") & Chr(34) & ", " & Chr(34) & "01" & Chr(34) & ")'>" & Replace(dtContextInfo.Rows(0).Item("MRTeam"), "'", "&#39;") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td class='BorderLeftSilver BorderBottomSilver BorderRightSilver' valign='middle' nowrap width='60%' colspan='4' rowspan='" & IIf(Trim(dtContextInfo.Rows(0).Item("TnADescr")) <> "", "6", "5") & "'>")
            Response.Write("<textarea id='txtStyleDescr' name='txtStyleDescr' tabindex='4' cols='14' rows='6' class='inputNoBorder' style='width:100%' readOnly >" & dtContextInfo.Rows(0).Item("ItemDescr") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------------------

            ' ----------- Team --------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' width='38%'>")
            Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "TEAME" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("TeamID") & Chr(34) & ", " & Chr(34) & "05" & Chr(34) & ")'>" & Replace(dtContextInfo.Rows(0).Item("Team"), "'", "&#39;") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------------------

            ' ----------- Coordinator -------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' width='38%'>")
            Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "TEAME" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("TeamID") & Chr(34) & ", " & Chr(34) & "05" & Chr(34) & ")'>" & Replace(dtContextInfo.Rows(0).Item("TeamCoOrdinator"), "'", "&#39;") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------------------

            ' ----------- Coordinator -------------------------------------------------------------
            'If Trim(dtContextInfo.Rows(0).Item("TnADescr")) <> "" Then
            Response.Write("<tr>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap='nowrap' valign='middle' width='2%'>&nbsp;Sample Track&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottom' nowrap width='38%'>")
            Response.Write("<input type='hidden' id='hdSTTnaID' name='hdSTTnaID' value='" & dtContextInfo.Rows(0).Item("TnAID") & "' />")
            Response.Write("<input id='hdSTTna' name='hdSTTna' type='text' maxLength='100' value='" & Replace(dtContextInfo.Rows(0).Item("TnADescr"), "'", "&#39;") & "' readonly class='InputNoBorder questions' style='width:160px; cursor :pointer' onclick='javascript:jsCallMasterForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("TnAID") & Chr(34) & ")' />")
            If Trim(dtContextInfo.Rows(0).Item("TnAID")) = "" Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenActivityTemplateHelp(10)' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            'End If
            ' -------------------------------------------------------------------------------------

            ' ----------- Compliance --------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write(" <td class='BorderLeft BorderBottomSilver' nowrap='nowrap' valign='middle' width='2%'>")
            Response.Write("&nbsp;Compliance&nbsp;</td>")
            Response.Write("<td class='BorderLeft BorderBottomSilver' nowrap='nowrap' width='38%'>")
            Dim blnCompliant As Boolean
            blnCompliant = POFxn.IsVendorCompliant(dtContextInfo.Rows(0).Item("CustomerID"), dtContextInfo.Rows(0).Item("VendorID"))
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CMPL_CUST_VEN" & Chr(34) & "," & Chr(34) & dtContextInfo.Rows(0).Item("CustomerID") & Chr(34) & ", " & Chr(34) & dtContextInfo.Rows(0).Item("VendorID") & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ")' class='SmallCaps " & IIf(blnCompliant, "AncHomePage", "ErrorMessage Bold") & "'>")
            Response.Write("" & IIf(blnCompliant, "Pass", "Fail") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------------------

            Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>")

        End Sub
#End Region

#Region " Display Data "
        Protected Function BuildClientSideScript_SamplingTnA() As String
            Dim iLoop, intLastActivityAssoType, intUnreadComment, iTnAMinDays, iTnAMaxDays As Integer
            Dim strSomeScript, strSubActLogString, strTargetRevisionLogString As String
            Dim blnIsTeam, blnIsNextSATeam, blnIsLastSATeam As Boolean

            strSomeScript = ""
            iTnAMinDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMinDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")))
            iTnAMaxDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMaxDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")))

            ' ---------- Build Array ----------------------------------------------------------------------
            strSomeScript &= " SamplingTnA_SubTeamTypeArray = new Array( " _
                & " '" & Trim(dtContextInfo.Rows(0).Item("MRTeamID")) & "', " _
                & " '" & IIf(Trim(dtContextInfo.Rows(0).Item("LRTeamID")) <> "", Trim(dtContextInfo.Rows(0).Item("LRTeamID")), Trim(dtContextInfo.Rows(0).Item("MRTeamID"))) & "', " _
                & " '" & IIf(Trim(dtContextInfo.Rows(0).Item("QRTeamID")) <> "", Trim(dtContextInfo.Rows(0).Item("QRTeamID")), Trim(dtContextInfo.Rows(0).Item("MRTeamID"))) & "', " _
                & " '" & IIf(Trim(dtContextInfo.Rows(0).Item("QPATeamID")) <> "", Trim(dtContextInfo.Rows(0).Item("QPATeamID")), Trim(dtContextInfo.Rows(0).Item("MRTeamID"))) & "' " _
                & " );"
            strSomeScript &= FrontObject.JSComboArrayWithMultipleColumn(dtColorDtl, "SamplingTnA_Color", "SCRowID~ColorID~ColorDescr|0~1~2")
            strSomeScript &= FrontObject.JSComboArrayWithMultipleColumn(dtComponentDtl, "SamplingTnA_Component", "ComponentID~ComponentDescr|0~1")
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("SamplingTnAJS", "SamplingTnA.js")
            strSomeScript &= "SamplingTnA_setVars('" & strOptionID & "', " _
                & " " & CommonFxn.User.ScreenType & ", " & CommonFxn.User.ContactType & ", " _
                & " " & iTnAMinDays & ", " & iTnAMaxDays & ", " & IIf(blnTarget, 1, 0) & ", " & IIf(blnActual, 1, 0) & ", " _
                & " " & IIf(blnMaintainTargetRevisionLog, 1, 0) & ", " & IIf(blnViewCommentLog, 1, 0) & ", " _
                & " " & IIf(Trim(dtContextInfo.Rows(0).Item("ColorID")) = "", 0, 1) & ", " _
                & " '" & Replace(strTeamCombo, "'", "&#39;") & "', '" & Replace(strAssoCombo, "'", "&#39;") & "', " _
                & " '" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("RqstDT")) & "', " _
                & " '" & CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("TnAEndDt")) & "', " _
                & " " & Val(dtContextInfo.Rows(0).Item("TnADays")) & ");" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtTnADtl.Rows.Count - 1

                ' -- Check Comment Count ----------------------------------------
                If dtTnADtl.Rows(iLoop).Item("CommentCount") > 0 Then
                    intUnreadComment = POFxn.GetCommentStats("63", Trim(dtTnADtl.Rows(iLoop).Item("TnAID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.Anybody)
                Else : intUnreadComment = 0
                End If
                ' ---------------------------------------------------------------

                ' -- Get Target Revision Log ------------------------------------
                strTargetRevisionLogString = GetTargetRevisionLog(dtTnADtl.Rows(iLoop).Item("TnAID"))
                ' ---------------------------------------------------------------

                ' -- Get Sub Activity Log ---------------------------------------
                intLastActivityAssoType = 0
                strSubActLogString = GetSubActLog(dtTnADtl.Rows(iLoop).Item("TnAID"), intLastActivityAssoType)
                ' ---------------------------------------------------------------

                '' -- Check User Rights ------------------------------------------
                If CommonFxn.User.ContactType > 0 Then
                    blnIsTeam = Val(dtTnADtl.Rows(iLoop).Item("JointID")) = Val(CommonFxn.User.ContactType)
                    blnIsNextSATeam = dtTnADtl.Rows(iLoop).Item("SubActivityJointID") = CommonFxn.User.ContactType
                    blnIsLastSATeam = intLastActivityAssoType = CommonFxn.User.ContactType
                Else
                    blnIsTeam = InStr(strUserTeam, "|" & dtTnADtl.Rows(iLoop).Item("SubTeamID") & "|") > 0
                    blnIsNextSATeam = blnIsTeam : blnIsLastSATeam = blnIsTeam
                End If
                ' ---------------------------------------------------------------

                ' -- Put Row Data -----------------------------------------------
                strSomeScript &= "SamplingTnA_addItem( '" & Trim(dtTnADtl.Rows(iLoop).Item("TnAID")) & "', " _
                    & " '" & Replace(dtTnADtl.Rows(iLoop).Item("TnADescr"), "'", "&#39;") & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("ActivityID")) & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("ActivityType")) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("Resubmit")) & ", " _
                    & " " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("EstimatedDt")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("StartEstimatedDt")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("ActualDt")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("StartActualDt")) & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("ActivityDays")) & ", " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("SubTeamID")) & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("JointID")) & ", " _
                    & " '" & Replace(Trim(dtTnADtl.Rows(iLoop).Item("Remarks")), "'", "&#39;") & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("IsSelected")) & ", " _
                    & " " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("CommentCount")) & ", " _
                    & " " & Val(intUnreadComment) & ", " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("EnclCount")) & ", " _
                    & " " _
                    & " '" & IIf(Not blnMaintainTargetRevisionLog, "", CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("OriginalEstimatedDt"))) & "', " _
                    & " '" & IIf(Not blnMaintainTargetRevisionLog, "", CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("OriginalStartEstimatedDt"))) & "', " _
                    & " '" & Replace(Trim(dtTnADtl.Rows(iLoop).Item("IsHoliday")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtTnADtl.Rows(iLoop).Item("StartIsHoliday")), "'", "&#39;") & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("EstimatedDtRevisionReason")) & ", " _
                    & " '" & Replace(Trim(dtTnADtl.Rows(iLoop).Item("EstimatedDtRevisionRemarks")), "'", "&#39;") & "', " _
                    & " " _
                    & " '" & Replace(dtTnADtl.Rows(iLoop).Item("ColorDescr"), "'", "&#39;") & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("ColorID")) & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("SRColorRowID")) & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("IsColor")) & ", " _
                    & " " _
                    & " '" & Replace(Trim(dtTnADtl.Rows(iLoop).Item("ComponentDescr")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("SRComponentRowID")) & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("IsComponent")) & ", " _
                    & " " _
                    & " '" & Replace(Trim(dtTnADtl.Rows(iLoop).Item("SubActivityDescr")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("SubActivityID")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("SubActEstimatedDt")) & "', " _
                    & " '" & Trim(dtTnADtl.Rows(iLoop).Item("SubActivityNextAction")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(iLoop).Item("SubActActualDt")) & "', " _
                    & " '" & Replace(Trim(dtTnADtl.Rows(iLoop).Item("SubActivityNextActionRemarks")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtTnADtl.Rows(iLoop).Item("SubActivityNextActionDs")), "'", "&#39;") & "', " _
                    & " " & Val(dtTnADtl.Rows(iLoop).Item("SubActivityDeleteLastAction")) & ", " _
                    & " " _
                    & " '" & Replace(strTargetRevisionLogString, "'", "&#39;") & "', " _
                    & " '" & Replace(strSubActLogString, "'", "&#39;") & "', " _
                    & " '" & Replace(dtTnADtl.Rows(iLoop).Item("SubActivityActionString") & "|Pending~0", "'", "&#39;") & "', " _
                    & " " & IIf(blnIsLastSATeam, 1, 0) & ", " & IIf(blnIsNextSATeam, 1, 0) & ", " _
                    & " " & IIf(blnIsTeam, 1, 0) & ");" & vbNewLine

                ' ---------------------------------------------------------------
            Next
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "SamplingTnA_SetIndex(SamplingTnA_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Private Function GetTargetRevisionLog(ByVal strSmplTnAID As String) As String
            Dim intTRLoop As Integer
            Dim strSQL, strTargetRevisionLog As String

            If Not blnMaintainTargetRevisionLog Then Return ""

            ' -- Get Data ---------------------------------------------------
            strSQL = " Select tr.pRowID, tr.StartEstimatedDt, tr.EstimatedDt, tr.recStatus, tr.ExtnRemarks As AddonRemarks, " & _
                " tr.recUser, ISNULL(um.UserName,'') as recUserName, tr.recDt " & _
                " From SmplTnATargetRevision tr " & _
                " Left Join userMaster um On um.pUserID = tr.recUser " & _
                " Where tr.SmplTnAID = '" & Trim(strSmplTnAID) & "' "
            strSQL &= " Order by tr.recDt Desc, tr.pRowID Desc "
            Dataset = CommonFxn.GetData(strSQL)
            If Dataset.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            ' -- Build Text String ------------------------------------------
            strTargetRevisionLog = ""
            For intTRLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                strTargetRevisionLog &= IIf(Trim(strTargetRevisionLog) = "", "", "|") _
                    & Dataset.Tables(0).Rows(intTRLoop).Item("pRowID") _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intTRLoop).Item("StartEstimatedDt")) _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intTRLoop).Item("EstimatedDt")) _
                    & "~" & Format(Dataset.Tables(0).Rows(intTRLoop).Item("recStatus"), "0") _
                    & "~" & Replace(Dataset.Tables(0).Rows(intTRLoop).Item("AddonRemarks"), "'", "&#39;") _
                    & "~" & Replace(Dataset.Tables(0).Rows(intTRLoop).Item("recUserName"), "'", "&#39;") _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intTRLoop).Item("recDt"))
            Next
            ' ---------------------------------------------------------------

            Return strTargetRevisionLog
        End Function
        Private Function GetSubActLog(ByVal strSmplTnAID As String, ByRef intLastActivityAssoType As Int16) As String
            Dim intSALoop As Integer
            Dim strSQL, strSubActLog As String

            ' -- Get Data ---------------------------------------------------
            strSQL = " Select sa.pRowID As SubActRowID, sa.SubActDueID As SubActivityID, " & _
                " ISNULL(uAct.SubDescr,sAct.SubDescr) As SubActivityDescr, ISNULL(uAct.Priviledge,sAct.Priviledge) As AssoTypeID, " & _
                " sa.SubActEstimatedDt, sa.SubActActualDt, sa.Remarks, sa.AddonRemarks, sa.SubActNextDueID, " & _
                " sa.recUser, ISNULL(um.UserName,'') as recUserName, " & _
                " Convert(int,ISNULL(uAsso.AssociateTypeID,'0')) As recUserType, sa.recDt, sAct.Form " & _
                " From SmplTnASubActDtl sa " & _
                " Inner Join SmplTnA on SmplTnA.pRowID = sa.SmplTnAID " & _
                " Inner Join GenMst gdAct on gdAct.GenID='047' And gdAct.pGenRowID = SmplTnA.ActivityID " & _
                " Inner Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gdAct.numVal3 And sAct.SubID = sa.SubActDueID " & _
                " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID " & _
                " Left Join userMaster um On um.pUserID = sa.recUser " & _
                " Left Join AssoHeader uAsso on uAsso.pRowID = um.fContactID " & _
                " Where sa.SmplTnAID = '" & Trim(strSmplTnAID) & "' "
            If CommonFxn.User.ContactType = 1 Then
                strSQL &= " And (gdAct.numVal5 < 1 Or ISNUMERIC(sAct.Form) = 0 Or Convert(int,sAct.Form) in (1,3) ) "
            ElseIf CommonFxn.User.ContactType = 2 Then
                strSQL &= " And (gdAct.numVal5 < 1 Or ISNUMERIC(sAct.Form) = 0 Or Convert(int,sAct.Form) in (2,3) ) "
            End If
            strSQL &= " Order by sa.recDt Desc, sa.pRowID Desc "
            Dataset = CommonFxn.GetData(strSQL)
            If Dataset.Tables(0).Rows.Count < 1 Then Return ""
            intLastActivityAssoType = Dataset.Tables(0).Rows(0).Item("AssoTypeID")
            ' ---------------------------------------------------------------

            ' -- Build Text String ------------------------------------------
            strSubActLog = ""
            For intSALoop = 0 To Dataset.Tables(0).Rows.Count - 1
                strSubActLog &= IIf(Trim(strSubActLog) = "", "", "|") _
                    & Dataset.Tables(0).Rows(intSALoop).Item("SubActRowID") _
                    & "~" & Replace(Dataset.Tables(0).Rows(intSALoop).Item("SubActivityDescr"), "'", "&#39;") _
                    & "~" & Dataset.Tables(0).Rows(intSALoop).Item("SubActivityID") _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intSALoop).Item("SubActEstimatedDt")) _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intSALoop).Item("SubActActualDt")) _
                    & "~"
                'If CommonFxn.User.ContactType <> 2 Or Dataset.Tables(0).Rows(intSALoop).Item("recUserType") <> 1 Then
                '    '    If CommonFxn.User.ContactType <> 2 Or Val(Mid(Dataset.Tables(0).Rows(intSALoop).Item("SubActNextDueID"), 2, 1)) <> 7 Then
                strSubActLog &= Replace(Dataset.Tables(0).Rows(intSALoop).Item("Remarks"), "'", "&#39;")
                'End If
                strSubActLog &= "~" & Replace(Dataset.Tables(0).Rows(intSALoop).Item("recUserName"), "'", "&#39;") _
                    & "~" & CommonFxn.DateCheck.DateToString(Dataset.Tables(0).Rows(intSALoop).Item("recDt")) _
                    & "~" & Replace(Dataset.Tables(0).Rows(intSALoop).Item("AddonRemarks"), "'", "&#39;")
            Next
            ' ---------------------------------------------------------------

            Return strSubActLog
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim i As Integer
            Dim strQry, strNewRowID As String
            Dim blnDtlDirty, blnIsHoliday As Boolean

            ' -- Get Values to Data Table ----------------------------
            blnDtlDirty = GetTnAInsepRoute()
            ' --------------------------------------------------------

            ' -- Server-side Validations -----------------------------
            blnIsHoliday = False
            For i = 0 To dtTnADtl.Rows.Count - 1
                dtTnADtl.Rows(i).Item("IsHoliday") = FrontObject.IsHoliday(dtTnADtl.Rows(i).Item("EstimatedDt"))
                If Trim(dtTnADtl.Rows(i).Item("IsHoliday")) <> "" And Not blnCanPlanOnHoliday Then
                    blnIsHoliday = True
                    dtTnADtl.Rows(i).Item("IsHoliday") = CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("EstimatedDt")) & " is " & dtTnADtl.Rows(i).Item("IsHoliday")
                    dtTnADtl.Rows(i).Item("EstimatedDt") = FrontObject.GetWorkingDay(dtTnADtl.Rows(i).Item("EstimatedDt"), -1)
                End If
            Next
            If blnIsHoliday And Not blnCanPlanOnHoliday Then
                ErrorCode2Msg("Some Activity Targets, being a holiday, have been revised.  Please review & update")
                Exit Sub
            End If
            ' --------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to the Database")
                Exit Sub
            End If
            'Added by Vivek Singh 31-March-2016 for ACBrother , use for all client
            If Trim(Request("hdSTTnaID")) <> "" Then
                strQry = "Update itemmst set STTnAID='" & Trim(Request("hdSTTnaID")) & "' where ProwID='" & Trim(dtContextInfo.Rows(0).Item("ItemID")) & "' "
                If CommonFxn.ExecuteQuery(strQry, Request("hdSTTnaID"), "Updation", "SmplTnA") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not update the Sample Tracker")
                    Exit Sub
                End If
            End If

            ' -- Save TnA Details ------------------------------------
            If blnDtlDirty Then
                For i = 0 To dtTnADtl.Rows.Count - 1
                    If dtTnADtl.Rows(i).Item("recDirty") = 1 Then
                        If dtTnADtl.Rows(i).Item("IsSelected") > 0 Then
                            If dtTnADtl.Rows(i).Item("TnAID") = "" Then
                                strNewRowID = CommonFxn.GenerateNewID("SmplTnA")

                                If InStr("__5__6__7__8__", "_" & Format(Val(dtTnADtl.Rows(i).Item("ActivityType")), "0") & "_") > 0 Then
                                    dtTnADtl.Rows(i)("SubActivityID") = POFxn.GetFirstSubActivity(Trim(dtTnADtl.Rows(i).Item("ActivityID")), 0, "047")
                                End If

                                strQry = " Insert into SmplTnA (pRowID, LocID, SRID, ActivityID, SRColorRowID, SRComponentRowID, " & _
                                    " NotRqd, StartEstimatedDt, EstimatedDt, StartActualDt, ActualDt, SubTeamID, JointResponsibilityID," & _
                                    " Remarks, SubActDueID, SubActEstimatedDt, ediDt, recEnable, recDirty, recUser) " & _
                                    " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & Trim(strSRID) & "', " & _
                                    " '" & dtTnADtl.Rows(i).Item("ActivityID") & "', " & _
                                    " " & IIf(Trim(dtTnADtl.Rows(i).Item("SRColorRowID")) = "" Or Trim(dtContextInfo.Rows(0).Item("ColorID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("SRColorRowID")) & "'") & ", " & _
                                    " " & IIf(Trim(dtTnADtl.Rows(i).Item("SRComponentRowID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("SRComponentRowID")) & "'") & ", " & _
                                    " " & dtTnADtl.Rows(i).Item("NotRqd") & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartEstimatedDt"))) & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("EstimatedDt"))) & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartActualDt"))) & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ActualDt"))) & ", " & _
                                    " '" & dtTnADtl.Rows(i).Item("SubTeamID") & "', " & _
                                    " " & Val(dtTnADtl.Rows(i).Item("JointID")) & ", " & _
                                    " '" & Replace(dtTnADtl.Rows(i).Item("Remarks"), "'", "''") & "', " & _
                                    " " & IIf(Trim(dtTnADtl.Rows(i).Item("SubActivityID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("SubActivityID")) & "'") & ", " & _
                                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("EstimatedDt"))) & ", " & _
                                    " " & IIf(Val(dtTnADtl.Rows(i).Item("ActualDtDirty")) = 1, "getDate()", "NULL") & "," & _
                                    " 1, 1, '" & CommonFxn.User.ID & "') "
                                If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Insertion", "SmplTnA") < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not insert the Activity Calendar")
                                    Exit Sub
                                End If
                            Else
                                SaveTargetRevisionLog(dtTnADtl.Rows(i))

                                If InStr("__5__6__7__8__", "_" & Format(Val(dtTnADtl.Rows(i).Item("ActivityType")), "0") & "_") > 0 Then
                                    If Val(Mid(dtTnADtl.Rows(i).Item("SubActivityNextAction"), 2, 1)) > 0 Then
                                        SaveThisNGetNextSubActivity(dtTnADtl.Rows(i))
                                    ElseIf dtTnADtl.Rows(i).Item("SubActivityDeleteLastAction") > 0 Then
                                        DeleteLastSubActivity(dtTnADtl.Rows(i))
                                    End If
                                End If


                                strQry = " Update SmplTnA set " & _
                                    " StartEstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartEstimatedDt"))) & ", " & _
                                    " EstimatedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("EstimatedDt"))) & ", " & _
                                    " StartActualDt = " & IIf(Val(dtTnADtl.Rows(i).Item("Resubmit")) > 0, "null", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("StartActualDt")))) & ", " & _
                                    " ActualDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("ActualDt"))) & ", " & _
                                    " ActivityID = '" & dtTnADtl.Rows(i).Item("ActivityID") & "', " & _
                                    " SRColorRowID = " & IIf(Trim(dtTnADtl.Rows(i).Item("SRColorRowID")) = "" Or Trim(dtContextInfo.Rows(0).Item("ColorID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("SRColorRowID")) & "'") & ", " & _
                                    " SRComponentRowID = " & IIf(Trim(dtTnADtl.Rows(i).Item("SRComponentRowID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("SRComponentRowID")) & "'") & ", " & _
                                    " NotRqd = " & dtTnADtl.Rows(i).Item("NotRqd") & ", " & _
                                    " SubTeamID = '" & dtTnADtl.Rows(i).Item("SubTeamID") & "', " & _
                                    " JointResponsibilityID = " & Val(dtTnADtl.Rows(i).Item("JointID")) & ", " & _
                                    " Remarks = '" & Replace(dtTnADtl.Rows(i).Item("Remarks"), "'", "''") & "', " & _
                                    " SubActDueID = " & IIf(Trim(dtTnADtl.Rows(i).Item("SubActivityID")) = "", "null", "'" & Trim(dtTnADtl.Rows(i).Item("SubActivityID")) & "'") & ", " & _
                                    " SubActEstimatedDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtTnADtl.Rows(i).Item("SubActEstimatedDt"))) & ", " & _
                                    " ediDt = " & IIf(Val(dtTnADtl.Rows(i).Item("ActualDtDirty")) = 1, "getDate()", "ediDt") & ", " & _
                                    " recDirty = 1, recEnable = 1, recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                                    " Where pRowID = '" & dtTnADtl.Rows(i).Item("TnAID") & "' "
                                If CommonFxn.ExecuteQuery(strQry, dtTnADtl.Rows(i).Item("TnAID"), "Updation", "SmplTnA") < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not update the Activity Calendar")
                                    Exit Sub
                                End If
                            End If
                        Else
                            If dtTnADtl.Rows(i).Item("TnAID") <> "" Then
                                ' Delete Comments 
                                If Not POFxn.DeleteComment("63", dtTnADtl.Rows(i).Item("TnAID")) Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity's Comments")
                                    Exit Sub
                                End If
                                ' Delete Enclosures 
                                If Not POFxn.DeleteEnclosures("63", dtTnADtl.Rows(i).Item("TnAID")) Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity's Enclosures")
                                    Exit Sub
                                End If

                                ' Delete Target Revision Log 
                                strQry = " Delete SmplTnATargetRevision Where SmplTnAID = '" & dtTnADtl.Rows(i).Item("TnAID") & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity Target Revision Log")
                                    Exit Sub
                                End If

                                ' Delete Sub Activity Log
                                strQry = " Delete SmplTnASubActDtl Where SmplTnAID = '" & dtTnADtl.Rows(i).Item("TnAID") & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity Calendar Log")
                                    Exit Sub
                                End If

                                strQry = " Delete SmplTnA Where pRowID = '" & dtTnADtl.Rows(i).Item("TnAID") & "'"
                                If CommonFxn.ExecuteQuery(strQry, dtTnADtl.Rows(i).Item("TnaID"), "Updation", "SmplTnA") < 0 Then
                                    CommonFxn.ExecuteQuery("Rollback Tran")
                                    ErrorCode2Msg("Could not Delete Activity Calendar")
                                    Exit Sub
                                End If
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

        Public Function SaveTargetRevisionLog(ByVal drTnA As DataRow) As Boolean
            Dim strEstimatedDt, strStartEstimatedDt As String

            If Not blnMaintainTargetRevisionLog Then Return True

            ' -- Save Target Revision Log -----------------------
            strEstimatedDt = "" : strStartEstimatedDt = ""
            If Val(drTnA.Item("EstimatedDtRevisionReason")) > 0 OrElse Trim(drTnA.Item("EstimatedDtRevisionRemarks")) <> "" Then
                If CommonFxn.DateCheck.GetDatesDifference(drTnA.Item("EstimatedDt"), drTnA.Item("OriginalEstimatedDt")) <> 0 Then
                    strEstimatedDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("OriginalEstimatedDt")))
                End If

                If InStr("__2__3__", "_" & Format(Val(drTnA.Item("ActivityType")), "0") & "_") > 0 Then
                    If CommonFxn.DateCheck.GetDatesDifference(drTnA.Item("StartEstimatedDt"), drTnA.Item("OriginalStartEstimatedDt")) <> 0 Then
                        strStartEstimatedDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("OriginalStartEstimatedDt")))
                    End If
                End If

                If Not SaveTargetRevisionLog2DB(Trim(drTnA.Item("TnAID")), strEstimatedDt, strStartEstimatedDt, Val(drTnA.Item("EstimatedDtRevisionReason")), Trim(drTnA.Item("EstimatedDtRevisionRemarks"))) Then
                    ErrorCode2Msg("Could not insert the Activity Calendar Target Revision Log")
                    Return False
                End If
            End If
            ' ---------------------------------------------------

            ' -- Save Resubmission Log --------------------------
            strEstimatedDt = "" : strStartEstimatedDt = ""
            If InStr("__2__3__", "_" & Format(Val(drTnA.Item("ActivityType")), "0") & "_") > 0 AndAlso Val(drTnA.Item("Resubmit")) > 0 Then
                strStartEstimatedDt = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("StartActualDt")))
                If Not SaveTargetRevisionLog2DB(Trim(drTnA.Item("TnAID")), strEstimatedDt, strStartEstimatedDt, 1, "") Then
                    ErrorCode2Msg("Could not insert the Activity Calendar Target Revision Log")
                    Return False
                End If
            End If
            ' ---------------------------------------------------
            Return True
        End Function

        Public Function SaveTargetRevisionLog2DB(ByVal strSMTnAID As String, ByVal strEstimatedDt As String, ByVal strStartEstimatedDt As String, ByVal iRejected As Integer, ByVal strReason As String) As Boolean
            Dim strTRQry, strTRNewRowID As String

            If Trim(strEstimatedDt) = "" And Trim(strStartEstimatedDt) = "" Then Return True

            ' -- Save Target Revision Log -----------------------
            strTRNewRowID = CommonFxn.GenerateNewID("SmplTnATargetRevision")
            strTRQry = " INSERT INTO SmplTnATargetRevision (pRowID, LocID, SmplTnAID, " & _
                " StartEstimatedDt, EstimatedDt, recStatus, ExtnRemarks, recEnable, recDirty, recUser) " & _
                " VALUES( '" & strTRNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Trim(strSMTnAID) & "', " & _
                " " & IIf(Trim(strStartEstimatedDt) = "", "null", Trim(strStartEstimatedDt)) & ", " & _
                " " & IIf(Trim(strEstimatedDt) = "", "null", Trim(strEstimatedDt)) & ", " & _
                " " & iRejected & ", '" & Replace(Trim(strReason), "'", "''") & "', " & _
                " 1, 1, '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(strTRQry) < 0 Then Return False
            ' ---------------------------------------------------
            Return True
        End Function

        Public Function SaveThisNGetNextSubActivity(ByVal drTnA As DataRow) As Boolean
            Dim intAddDays As Integer
            Dim strSAQry, strSANewRowID As String

            ' -- Save Sub Activity Log --------------------------
            strSANewRowID = CommonFxn.GenerateNewID("SmplTnASubActDtl")
            strSAQry = " Insert into SmplTnASubActDtl (pRowID, LocID, SmplTnAID, SubActDueID, " & _
                " SubActEstimatedDt, SubActActualDt, Remarks, AddonRemarks, SubActNextDueID, " & _
                " recEnable, recDirty, recUser) " & _
                " Values( '" & strSANewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(drTnA.Item("TnAID")) & "', '" & Trim(drTnA.Item("SubActivityID")) & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("SubActEstimatedDt"))) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drTnA.Item("SubActActualDt"))) & ", " & _
                    " '" & Replace(drTnA.Item("SubActivityNextActionRemarks"), "'", "''") & "', " & _
                    " '" & Replace(drTnA.Item("SubActivityNextActionDs"), "'", "''") & "', " & _
                    " '" & Trim(drTnA.Item("SubActivityNextAction")) & "', 1, 1, '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(strSAQry) < 0 Then
                ErrorCode2Msg("Could not insert the Activity Calendar Sub Activity Log")
                Return False
            End If
            ' ---------------------------------------------------

            ' -- Set Next Sub Activity --------------------------
            If Val(drTnA.Item("SubActivityNextAction")) = 99 Then
                drTnA.Item("SubActivityID") = ""
                drTnA.Item("SubActEstimatedDt") = drTnA.Item("NullDt")
                If (CommonFxn.DateCheck.DateToString(drTnA.Item("SubActActualDt")) <> "") Then drTnA.Item("ActualDt") = drTnA.Item("SubActActualDt")
            Else
                intAddDays = Val(FrontObject.RetrieveInfo("sysData22", "GenID='46' And Convert(int, MainID) = " & Val(drTnA.Item("ActivityType")) & " And SubID = '" & Trim(drTnA.Item("SubActivityNextAction")) & "'", "Str(NumVal2)"))
                drTnA.Item("SubActivityID") = drTnA.Item("SubActivityNextAction")
                If (CommonFxn.DateCheck.DateToString(drTnA.Item("SubActActualDt")) <> "") Then drTnA.Item("SubActEstimatedDt") = drTnA.Item("SubActActualDt").AddDays(intAddDays)
            End If
            ' ---------------------------------------------------

            Return True
        End Function
        Public Function DeleteLastSubActivity(ByVal drTnA As DataRow) As Boolean
            Dim strSAQry As String

            ' -- Get Last Activity Log --------------------------
            strSAQry = " Select pRowID, SubActDueID, SubActEstimatedDt " & _
                " From SmplTnASubActDtl " & _
                " Where SmplTnAID = '" & Trim(drTnA.Item("TnAID")) & "' " & _
                " Order by recDt Desc, pRowID Desc "
            Dataset = CommonFxn.GetData(strSAQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Return False
            ' ---------------------------------------------------

            ' -- Delete Last Sub Activity -----------------------
            strSAQry = " Delete SmplTnASubActDtl Where SmplTnAID = '" & Trim(drTnA.Item("TnAID")) & "' " & _
                " And pRowID = '" & Trim(Dataset.Tables(0).Rows(0).Item("pRowID")) & "' "
            If CommonFxn.ExecuteQuery(strSAQry) < 0 Then
                ErrorCode2Msg("Could not delete the Activity Calendar Sub Activity Log")
                Return False
            End If
            ' ---------------------------------------------------

            ' -- Set Last Sub Activity --------------------------
            drTnA.Item("SubActivityID") = Dataset.Tables(0).Rows(0).Item("SubActDueID")
            drTnA.Item("SubActEstimatedDt") = Dataset.Tables(0).Rows(0).Item("SubActEstimatedDt")
            drTnA.Item("ActualDt") = drTnA.Item("NullDt")
            ' ---------------------------------------------------

            Return True
        End Function

        Private Function GetTnAInsepRoute() As Boolean
            Dim strTemp, arrTemp(), arrval() As String
            Dim dr(), Ndr As DataRow
            Dim i As Integer
            Dim blnDtlDirty, blnActualDtDirty As Boolean

            strTemp = Trim(Request("hdSamplingTnA_Save"))
            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")

            For i = 0 To arrTemp.Length - 1
                arrval = Split(arrTemp(i), "|")
                If arrval.Length < 31 Then ReDim Preserve arrval(30)

                dr = dtTnADtl.Select("TnAID = '" & arrval(0) & "' ")        '   and ActivityID = '" & Trim(arrval(10)) & "'
                If dr.Length = 0 Then
                    Ndr = dtTnADtl.NewRow()
                    Ndr("TnAID") = "" : Ndr("IsHoliday") = "" : Ndr("STDescr") = "" : Ndr("NotRqd") = 0

                    Ndr("IsSelected") = Val(arrval(1))

                    'Activity(3)
                    Ndr("TnADescr") = arrval(2)
                    Ndr("ActivityID") = Trim(arrval(3))
                    Ndr("ActivityType") = Val(arrval(4))

                    'Dates(4)
                    Ndr("EstimatedDt") = CommonFxn.DateCheck.GetStringToDate(arrval(5))
                    Ndr("StartEstimatedDt") = CommonFxn.DateCheck.GetStringToDate(arrval(6))
                    Ndr("ActualDt") = CommonFxn.DateCheck.GetStringToDate(arrval(7))
                    Ndr("StartActualDt") = CommonFxn.DateCheck.GetStringToDate(arrval(8))

                    'Responsibility(2)
                    Ndr("SubTeamID") = Trim(arrval(9))
                    Ndr("JointID") = Val(arrval(10))

                    'Remarks & Holiday(3)
                    Ndr("Remarks") = Trim(arrval(11))
                    Ndr.Item("IsHoliday") = Trim(arrval(12))
                    Ndr.Item("StartIsHoliday") = Trim(arrval(13))

                    ' Revision(2)
                    Ndr.Item("EstimatedDtRevisionReason") = 0
                    Ndr.Item("EstimatedDtRevisionRemarks") = ""

                    'Color(4)
                    Ndr("ColorDescr") = Trim(arrval(16))
                    Ndr("ColorID") = Trim(arrval(17))
                    Ndr("SRColorRowID") = Trim(arrval(18))
                    Ndr("IsColor") = Val(arrval(19))

                    ' Component(3)
                    Ndr("ComponentDescr") = Trim(arrval(20))
                    Ndr("SRComponentRowID") = Trim(arrval(21))
                    Ndr("IsComponent") = Val(arrval(22))

                    ' Sub Activity (8)
                    Ndr("SubActivityID") = ""
                    Ndr("SubActivityDescr") = ""
                    Ndr("SubActivityJointID") = 0
                    Ndr("SubActivityActionString") = ""
                    Ndr("SubActivityNextAction") = ""
                    Ndr("SubActivityNextActionRemarks") = ""
                    Ndr("SubActivityNextActionDs") = ""
                    Ndr("SubActivityDeleteLastAction") = 0

                    Ndr("EnclCount") = 0
                    Ndr("CommentCount") = 0
                    Ndr("Resubmit") = 0
                    Ndr("recDirty") = 1
                    Ndr("ActualDtDirty") = 1
                    dtTnADtl.Rows.Add(Ndr)
                    blnDtlDirty = True
                Else
                    blnActualDtDirty = False
                    'Include
                    dr(0).Item("IsSelected") = Val(arrval(1))

                    'Activity
                    dr(0).Item("ActivityType") = Val(arrval(4))

                    'Dates(4)
                    dr(0).Item("EstimatedDt") = CommonFxn.DateCheck.GetStringToDate(arrval(5))
                    dr(0).Item("StartEstimatedDt") = CommonFxn.DateCheck.GetStringToDate(arrval(6))

                    'dr(0).Item("ActualDt") = CommonFxn.DateCheck.GetStringToDate(arrval(7))
                    blnActualDtDirty = FrontObject.SetValueToDataRow(dr(0), "ActualDt", Trim(arrval(7)), blnActualDtDirty, "D")
                    dr(0).Item("ActualDtDirty") = IIf(blnActualDtDirty, 1, 0)

                    dr(0).Item("StartActualDt") = CommonFxn.DateCheck.GetStringToDate(arrval(8))

                    'Responsibility(2)
                    dr(0).Item("SubTeamID") = Trim(arrval(9))
                    dr(0).Item("JointID") = Val(arrval(10))

                    'Remarks & Holiday(3)
                    dr(0).Item("Remarks") = Trim(arrval(11))
                    dr(0).Item("IsHoliday") = Trim(arrval(12))
                    dr(0).Item("StartIsHoliday") = Trim(arrval(13))

                    ' Revision(2)
                    dr(0).Item("EstimatedDtRevisionReason") = Val(arrval(14))
                    dr(0).Item("EstimatedDtRevisionRemarks") = Trim(arrval(15))

                    'Color(4)
                    dr(0).Item("ColorDescr") = Trim(arrval(16))
                    dr(0).Item("ColorID") = Trim(arrval(17))
                    dr(0).Item("SRColorRowID") = Trim(arrval(18))
                    dr(0).Item("IsColor") = Val(arrval(19))

                    ' Component(3)
                    dr(0)("ComponentDescr") = Trim(arrval(20))
                    dr(0)("SRComponentRowID") = Trim(arrval(21))
                    dr(0)("IsComponent") = Val(arrval(22))

                    ' Sub Activity(7)
                    dr(0).Item("SubActEstimatedDt") = CommonFxn.DateCheck.GetStringToDate(arrval(24))
                    dr(0).Item("SubActActualDt") = CommonFxn.DateCheck.GetStringToDate(arrval(25))
                    dr(0).Item("SubActivityNextAction") = Trim(arrval(26))
                    dr(0).Item("SubActivityNextActionRemarks") = Trim(arrval(27))
                    dr(0).Item("SubActivityNextActionDs") = Trim(arrval(28))
                    dr(0).Item("SubActivityDeleteLastAction") = Val(arrval(29))

                    ' Re-Submit
                    dr(0).Item("Resubmit") = Val(arrval(30))
                    dr(0).Item("recDirty") = 1
                    blnDtlDirty = True
                End If
            Next
            Return blnDtlDirty
        End Function

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SamplingTnA,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SAMPLETNAENTRY', SamplingTnA, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- System Alert Configuration -------------------------------------
            sbScript.Append(BuildClientSideScript_SamplingTnA())
            '' ---------------------------------------------------------------------- 

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            'If Not Page.IsPostBack Then
            '    sbScript.Append("   jsSetWindowPosition(760, screen.availHeight - 120, true);" & vbNewLine)
            'End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace