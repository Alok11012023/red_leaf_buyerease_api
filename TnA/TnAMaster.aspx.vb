Namespace BuyerEaseBH

    Partial Class TnAMaster
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds, dsAssoInfo As DataSet
        Public dtHdr, dtActivity, dtSubActivity As DataTable

        Public strProdID, strpRowID, strOptionID, strGenID, strActivityCalendarTypeDs, strImageFileName, strPOModeApplicability As String
        Public intActivityCalendarType, intDtFormat, intMode, intSaveSuccess, isSet As Integer
        Public arr(), strTeamCombo, strAssoCombo, strAuditLog As String
        Dim blnMatrixDirty, blnItemDirty As Boolean
        Public IsBaseMaterialApplicable, blnShowCoordination, blnShowSales, blnShowPurchase As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(TnAMaster))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intActivityCalendarType = Val(Request("ActivityCalendarType"))
            intMode = Val(Request("intMode"))
            IsBaseMaterialApplicable = (intActivityCalendarType Mod 10) = 0

            If Trim(Request("hdStyleRowID")) <> "" Then strpRowID = Trim(Request("hdStyleRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not Page.IsPostBack Then
                If IsBaseMaterialApplicable Then FrontObject.FillGenDef(cboBase, "140", "SubDescr", "MainID = '02'", "[Any]")
                cboBase.Enabled = cboBase.Items.Count > 1
                cboBase.Visible = IsBaseMaterialApplicable
            End If

            LoadData()
            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            btnCopy.Attributes.Add("onclick", "return CallSubmit()")
            ErrorCode2Msg()
            Me.Title = Trim(strActivityCalendarTypeDs)
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim intLoop As Int16
            Dim strQry, strValue As String
            Dim drStyle As DataRow

            ' ======= Load Header =======================================================================================
            ' -- Load Activity Calndar Template Header ------------------------
            strQry = "Select TnA.pRowID, TnA.ActivityCalendarType, sys.MainDescr As ActivityCalendarTypeDs, " & _
                " ISNULL(TnA.ProdRoute, '') As ProdRoute, ISNULL(TnA.CalenderDays, 0) As CalenderDays, " & _
                " ISNULL(Gen.MainDescr, '') As BaseMatDescr, ISNULL(TnA.BaseMat, '') As BaseMat, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",TnA.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",TnA.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, TnA.recDirty, TnA.recEnable, ISNULL(TnA.Status,0) As Status " & _
                " From TnAMasterRoute TnA" & _
                " Inner join sysData22 sys on sys.GenID='47' And Convert(int, sys.MainID) = TnA.ActivityCalendarType " & _
                " Left join GenMst Gen On Gen.pGenRowID = TnA.BaseMat " & _
                " Left join UserMaster um On um.pUserID = TnA.recUser " & _
                " Where TnA.pRowID = '" & strpRowID & "' "
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            ' -----------------------------------------------------------------

            ' -- Set Default Values -------------------------------------------
            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drStyle = dtHdr.NewRow()
                drStyle("pRowID") = "" : drStyle("ActivityCalendarType") = intActivityCalendarType
                drStyle("ActivityCalendarTypeDs") = FrontObject.RetrieveInfo("sysData22", "GenID='47' And Convert(int, MainID) = " & intActivityCalendarType & " ", "MainDescr")
                drStyle("ProdRoute") = "" : drStyle("CalenderDays") = 0
                drStyle("BaseMat") = "" : drStyle("BaseMatDescr") = ""
                drStyle("Status") = 0 : drStyle("recDt") = Now.Date : drStyle("recAddDt") = Now.Date
                drStyle("recUserName") = CommonFxn.User.Name
                dtHdr.Rows.Add(drStyle)
            Else
                intMode = 0
                intActivityCalendarType = dtHdr.Rows(0).Item("ActivityCalendarType")
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            ' -----------------------------------------------------------------
            ' ===========================================================================================================
            IsBaseMaterialApplicable = (intActivityCalendarType Mod 10) = 0
            strActivityCalendarTypeDs = FrontObject.RetrieveInfo("sysData22", "GenID = '47' And Convert(int,MainID) = " & intActivityCalendarType & "", "MainDescr")
            strActivityCalendarTypeDs &= IIf(Trim(strActivityCalendarTypeDs) = "", "", " - ") & "Activity Calendar Template"

            ' == Check PO Modes Applicability ===========================================================================
            strPOModeApplicability = CommonFxn.ApplicationValues.Item("POMode")
            blnShowCoordination = Val(Mid(strPOModeApplicability, 1, 1)) > 0 And (Val(Mid(strPOModeApplicability, 2, 1)) + Val(Mid(strPOModeApplicability, 3, 1))) > 0
            blnShowSales = Val(Mid(strPOModeApplicability, 2, 1)) > 0 And (Val(Mid(strPOModeApplicability, 1, 1)) + Val(Mid(strPOModeApplicability, 3, 1))) > 0
            blnShowPurchase = Val(Mid(strPOModeApplicability, 3, 1)) > 0 And (Val(Mid(strPOModeApplicability, 1, 1)) + Val(Mid(strPOModeApplicability, 2, 1))) > 0
            ' ===========================================================================================================

            ' == Set Mode ===============================================================================================
            Dim blnCanApprove As Boolean
            blnCanApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")  '  Approve

            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            ElseIf dtHdr.Rows(0).Item("Status") = 3 Then
                intMode = 0
            Else
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If
            ' ===========================================================================================================


            ' ==== Load Data ============================================================================================
            ' -- Load TnA Calendar ------------------------------------------
            strQry = " Select tnI.pRowID, tnI.SeqNo, tnI.StartsAfter, tnI.DaysReqd, " & _
                " tnI.NotRqdForRepeat, tnI.RqdForCoordinationOrder, tnI.RqdForSalesOrder, tnI.RqdForPurchaseOrder, " & _
                " " & _
                " ISNULL(tnI.ActivityID,'') As ActivityID, ISNULL(tnI.ActivityID1,'') As ActivityID1, " & _
                " ISNULL(gdAct.MainDescr,'') As ActivityDescr, " & _
                " ISNULL(gdAct.numVal3,0) AS ActivityTypeID, ISNULL(sysActType.ActivityTypeDescr,'') AS ActivityTypeDescr, " & _
                " ISNULL(gdAct.numVal6,0) AS ActivityStage, dbo.GetActivityStageDescription(gdAct.numVal6) As ActivityStageDescr, " & _
                " tnI.ResponsibilityID, Convert(int, tnI.JointResponsibilityID) As JointResponsibilityID, " & _
                " " & _
                " 0 as recDirty, 1 as IsSelected " & _
                " From TnAInspecRoute TnI " & _
                " Inner Join GenMst gdAct on gdAct.GenID='" & IIf(intActivityCalendarType = 10, "047", "045") & "' And gdAct.pGenRowID = TnI.ActivityID " & _
                " LEFT JOIN (SELECT CONVERT(int,MainID) As ActivityTypeID, MainDescr As ActivityTypeDescr FROM sysData22 WHERE GenID = '46' " & _
                "               GROUP BY MainID, MainDescr) sysActType on sysActType.ActivityTypeID =  ISNULL(gdAct.numVal3,0) " & _
                " Where TnI.TnAHdrID = '" & Trim(strpRowID) & "' And TnI.ActivityID1 is null "
            If intActivityCalendarType = 0 Then
                strQry &= " UNION Select ISNULL(tnI.pRowID,'') As pRowID, ISNULL(tnI.SeqNo,99) As SeqNo, " & _
                    " ISNULL(tnI.StartsAfter,0) As StartsAfter, ISNULL(tnI.DaysReqd,0) As DaysReqd, " & _
                    " ISNULL(tnI.NotRqdForRepeat,0) As NotRqdForRepeat, ISNULL(tnI.RqdForCoordinationOrder,0) As RqdForCoordinationOrder, " & _
                    " ISNULL(tnI.RqdForSalesOrder,0) As RqdForSalesOrder, ISNULL(tnI.RqdForPurchaseOrder,0) As RqdForPurchaseOrder, " & _
                    " " & _
                    " ISNULL(tnI.ActivityID,'') As ActivityID, gdAct.MainID As ActivityID1, ISNULL(gdAct.MainDescr,'') As ActivityDescr, " & _
                    " 4 AS ActivityTypeID, 'Procurement' As ActivityTypeDescr, 0 AS ActivityStage, 'Production' As ActivityStageDescr, " & _
                    " ISNULL(tnI.ResponsibilityID,gdAct.SubID) As ResponsibilityID, ISNULL(Convert(int, tnI.JointResponsibilityID),0) As JointResponsibilityID, " & _
                    " " & _
                    " 0 as recDirty, IsSelected = (Case When tnI.pRowID is null Then 0 Else 1 End)  " & _
                    " From sysData22 gdAct " & _
                    " " & IIf(intMode > 0, "Left", "Inner") & " Join TnAInspecRoute TnI " & _
                    "           on TnI.TnAHdrID = '" & Trim(strpRowID) & "' And TnI.ActivityID is null And TnI.ActivityID1 = gdAct.MainID " & _
                    " Where gdAct.GenID='03' "
            End If
            strQry &= " Order by SeqNo "
            ' ---------------------------------------------------------------

            ' -- Load Sub-Activities ----------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select TnI.pRowID As ActRowID, ISNULL(TnD.pRowID,'') As SubActRowID, " & _
                " tnI.ActivityID, gdAct.numVal3 AS ActivityTypeID, ISNULL(gdAct.MainDescr,'') As ActivityDescr, " & _
                " sAct.SubID As SubActivityID, ISNULL(TnD.SubActivityDescr,ISNULL(uAct.SubDescr,sAct.SubDescr)) As SubActivityDescr, " & _
                " ISNULL(TnD.DaysReqd,ISNULL(uAct.NumVal2,sAct.NumVal2)) As DaysReqd, " & _
                " ISNULL(Convert(int,TnD.AssoTypeID),ISNULL(uAct.Priviledge,sAct.Priviledge)) As AssoTypeID, " & _
                " 0 as recDirty, 1 as IsSelected " & _
                " From TnAInspecRoute TnI " & _
                " Inner Join GenMst gdAct on gdAct.GenID='" & IIf(intActivityCalendarType = 10, "047", "045") & "' And gdAct.pGenRowID = TnI.ActivityID " & _
                " Inner Join sysData22 sAct On sAct.GenID='46' And Convert(int, sAct.MainID) = gdAct.numVal3 " & _
                " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID " & _
                " Left Join TnAInspecRouteDtl TnD on TnD.TnAActRowID = tnI.pRowID And TnD.SubActivityID = sAct.SubID " & _
                " Where TnI.TnAHdrID = '" & Trim(strpRowID) & "' "

            strValue = ""
            If Val(Mid(strPOModeApplicability, 1, 1)) < 1 Then strValue &= IIf(Trim(strValue) = "", "", ",") & "'C'"
            If Val(Mid(strPOModeApplicability, 2, 1)) < 1 Then strValue &= IIf(Trim(strValue) = "", "", ",") & "'S'"
            If Val(Mid(strPOModeApplicability, 3, 1)) < 1 Then strValue &= IIf(Trim(strValue) = "", "", ",") & "'P'"
            If Trim(strValue) <> "" Then strQry &= " And Substring(sAct.SubID,1,1) not in (" & strValue & ")"
            strQry &= " Order by tnI.pRowID, sAct.SubID "
            ' ---------------------------------------------------------------

            ' -- Load Teams for Responsibilities ----------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select sys.SubID As RoleID, ISNULL(ur.SubDescr,sys.SubDescr) As RoleDs " & _
                " From SysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " Where sys.GenID='35' And sys.MainID='00' And ISNULL(ur.numVal1,sys.numVal1)=1 And ISNULL(ur.numVal2,sys.numVal2)=1 " & _
                " Order by sys.AddOnInfo, sys.SubID "
            ' ---------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtActivity = ds.Tables(0)
            dtSubActivity = ds.Tables(1)
            ' ---------------------------------------------------------------

            ' -- Build Team Combo - Responsibilities ------------------------
            strTeamCombo = ""
            For intLoop = 0 To ds.Tables(2).Rows.Count - 1
                strTeamCombo &= IIf(Trim(strTeamCombo) = "", "", "|") _
                    & Trim(ds.Tables(2).Rows(intLoop).Item("RoleDs")) & "~" _
                    & Trim(ds.Tables(2).Rows(intLoop).Item("RoleID"))
            Next
            strAssoCombo = "Employee~0"

            If CommonFxn.ApplicationValues.Item("NoOfCustomers") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Customer~1"
            End If
            If CommonFxn.ApplicationValues.Item("NoOfVendors") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Vendor~2"
            End If
            If CommonFxn.ApplicationValues.Item("NoOfLiasionAgencies") >= 0 Then
                strAssoCombo &= IIf(Trim(strAssoCombo) = "", "", "|") & "Agencies~21"
            End If

            ' -- Load TnA Calendar ------------------------------------------
            'If dtActivity.Rows.Count < 1 Then
            '    strQry = " Select '' As pRowID, 0 as SeqNo, gdAct.numVal1 as StartsAfter, gdAct.numVal1 as DaysReqd, " & _
            '        " numVal2 As NotRqdForRepeat, 1 As RqdForCoordinationOrder, 0 As RqdForSalesOrder, 1 As RqdForPurchaseOrder, " & _
            '        " " & _
            '        " gdAct.pGenRowID Aa ActivityID, chrVal1 As ResponsibilityID, " & _
            '        " gdAct.numVal3 As ActivityTypeID, ISNULL(gdAct.MainDescr,'') As ActivityDescr, " & _
            '        " 0 as recDirty, 1 as IsSelected " & _
            '        " From GenMst gdAct " & _
            '        " Where gdAct.GenID = '045' And gdAct.LocID = 'SYS' " & _
            '        " Order by SeqNo "
            '    ds = CommonFxn.GetData(strQry)
            '    dtActivity = ds.Tables(0)
            'End If
            ' ---------------------------------------------------------------
            ' ===========================================================================================================

            ' == Set Form Objects =======================================================================================
            If Not Page.IsPostBack And IsBaseMaterialApplicable Then
                FrontObject.FindDropDown(cboBase, Trim(dtHdr.Rows(0).Item("BaseMat")))
            End If
            cboBase.Visible = IsBaseMaterialApplicable
            cboBase.Enabled = intMode > 0 And cboBase.Items.Count > 1

            btnUpdate.Visible = intMode <> 0
            btnCopy.Visible = intMode <> 0 And Trim(strpRowID) <> ""
            btnApprove.Visible = Trim(strpRowID) <> "" And dtHdr.Rows(0).Item("Status") <> 3 And blnCanApprove
            btnRework.Visible = Trim(strpRowID) <> "" And dtHdr.Rows(0).Item("Status") = 3 And blnCanApprove
            ' ===========================================================================================================

            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayActivity()
            Dim strValue As String
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td  width='99%' colspan='5' valign='top' class=''>")
            Response.Write("<table ID='TnAMaster_Activity_Table' name='TnAMaster_Activity_Table' width='100%' cellpadding='1' cellspacing='0' border='0' bordercolor='silver'></table>")
            Response.Write("</td>")
            If intMode > 0 Then
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='FourPX'>")
                Response.Write("<input type='button' disabled id='btnTnAMaster_Activity_Shuffle_Top' name='btnTnAMaster_Activity_Shuffle_Top' onclick='TnAMaster_Activity_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='width:60px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnTnAMaster_Activity_Shuffle_Up' name='btnTnAMaster_Activity_Shuffle_Up' onclick='TnAMaster_Activity_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='width:60px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnTnAMaster_Activity_Shuffle_Dn' name='btnTnAMaster_Activity_Shuffle_Dn' onclick='TnAMaster_Activity_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:60px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnTnAMaster_Activity_Shuffle_Last' name='btnTnAMaster_Activity_Shuffle_Last' onclick='TnAMaster_Activity_ShuffleRow(100)' value='Last' class='InputButtonBorder XXSmall' style='width:60px' />")
                Response.Write("<span class='NinePX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnTnAMaster_Activity_Shuffle_MoveTo' name='btnTnAMaster_Activity_Shuffle_MoveTo' onclick='TnAMaster_Activity_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='width:60px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' align='left' valign='middle' class='FourPX'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<input type='button' id='btnAdd' name='btnAdd' value='Add an Activity' onclick='TnAMaster_Activity_OpenActivityHelp()' class='InputButtonBorder XXSmall' style='Width: 100px; HEIGHT: 20px'/>")
            End If
            Response.Write("<input type='button' name='btnTnAMaster_Activity_AddRow' id='btnTnAMaster_Activity_AddRow' onclick='TnAMaster_Activity_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdTnAMaster_Activity_AddRowDs' id='hdTnAMaster_Activity_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdTnAMaster_Activity_AddRowID' id='hdTnAMaster_Activity_AddRowID' />")
            Response.Write("<input type='hidden' name='hdTnAMaster_Activity_Save' id='hdTnAMaster_Activity_Save' />")
            Response.Write("</td>")

            Response.Write("<td colspan='4' align='right' valign='middle' class='FourPX'>&nbsp;")
            If btnUpdate.Visible Then
                Response.Write("<input type='button' id='btnSaveNow' name='btnSaveNow' value='Save' onclick=SetAttributeByID('" & btnUpdate.ClientID & "','btn','click','') class='InputButtonBorder XXSmall' style='Width: 70px; HEIGHT: 20px; margin-left: 4px' />")
            End If
            If btnCopy.Visible Then
                Response.Write("<input type='button' id='btnCopyNow' name='btnCopyNow' value='Save As' onclick=SetAttributeByID('" & btnCopy.ClientID & "','btn','click','') class='InputButtonBorder XXSmall' style='Width: 70px; HEIGHT: 20px; margin-left: 4px' />")
            End If
            If btnApprove.Visible Then
                Response.Write("<input type='button' id='btnApproveNow' name='btnApproveNow' value='Approve' onclick=SetAttributeByID('" & btnApprove.ClientID & "','btn','click','') class='InputButtonBorder XXSmall' style='Width: 70px; HEIGHT: 20px; margin-left: 4px' />")
            End If
            If btnRework.Visible Then
                Response.Write("<input type='button' id='btnReworkNow' name='btnReworkNow' value='Rework' onclick=SetAttributeByID('" & btnRework.ClientID & "','btn','click','') class='InputButtonBorder XXSmall' style='Width: 70px; HEIGHT: 20px; margin-left: 4px' />")
            End If
            If Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                strValue = "jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & ", 0, " _
                    & " " & Chr(34) & Trim(strOptionID) & Chr(34) & ", " _
                    & " " & Chr(34) & Trim(strpRowID) & Chr(34) & ", " _
                    & " " & Chr(34) & "" & Chr(34) & ", " _
                    & " " & Chr(34) & "PRODROUTE" & Chr(34) & ")"
                Response.Write("<input type='button' id='btnPrint' name='btnPrint' value='Print' onclick='javascript:" & strValue & "' class='InputButtonBorder XXSmall' style='Width: 70px; HEIGHT: 20px; margin-left: 4px' />")
            End If
            Response.Write("</td>")
            Response.Write("</table>")
        End Sub
        Protected Function BuildClientSideScript_Activity() As String

            Dim iLoop As Integer
            Dim strSomeScript, strSubActString As String

            strSomeScript = ""

            '' ---------- Put Heading ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("TnAMaster_Activity_JS", "TnAMaster_Activity.js")
            strSomeScript &= "TnAMaster_Activity_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " _
                & " " & Format(intActivityCalendarType, "0") & ", " _
                & " " & IIf(blnShowCoordination, "1", "0") & ", " _
                & " " & IIf(blnShowSales, "1", "0") & ", " _
                & " " & IIf(blnShowPurchase, "1", "0") & ", " _
                & "'" & Replace(strPOModeApplicability, "'", "&#39;") & "', " _
                & "'" & Replace(strTeamCombo, "'", "&#39;") & "', " _
                & "'" & Replace(strAssoCombo, "'", "&#39;") & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtActivity.Rows.Count - 1
                strSubActString = ""
                If Trim(dtActivity.Rows(iLoop).Item("ActivityID")) <> "" Then
                    strSubActString = BuildSubActivityString(dtSubActivity.Select("ActivityID='" & Trim(dtActivity.Rows(iLoop).Item("ActivityID")) & "'"))
                End If

                strSomeScript &= "TnAMaster_Activity_addItem(" _
                    & " '" & Trim(dtActivity.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Trim(dtActivity.Rows(iLoop).Item("ActivityID")) & "', " _
                    & " '" & Trim(dtActivity.Rows(iLoop).Item("ActivityID1")) & "', " _
                    & " '" & Replace(Trim(dtActivity.Rows(iLoop).Item("ActivityDescr")), "'", "&#39;") & "', " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("ActivityTypeID")) & ", " _
                    & " '" & Replace(Trim(dtActivity.Rows(iLoop).Item("ActivityTypeDescr")), "'", "&#39;") & "', " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("ActivityStage")) & ", " _
                    & " '" & Replace(Trim(dtActivity.Rows(iLoop).Item("ActivityStageDescr")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(strSubActString), "'", "&#39;") & "', " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("NotRqdForRepeat")) & ", " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("StartsAfter")) & ", " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("DaysReqd")) & ", " _
                    & " '" & Trim(dtActivity.Rows(iLoop).Item("ResponsibilityID")) & "', " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("JointResponsibilityID")) & ", " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("RqdForCoordinationOrder")) & ", " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("RqdForSalesOrder")) & ", " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("RqdForPurchaseOrder")) & ", " _
                    & " " & Val(dtActivity.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "TnAMaster_Activity_SetIndex(TnAMaster_Activity_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetSubActivity(ByVal int0ActivityTypeID As Integer, ByVal str0POModeApplicability As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            Dim str0Qry, str0Value As String
            Dim dt0 As DataTable

            ' -- Load Sub-Activities ----------------------------------------
            str0Qry = " Select '' As SubActRowID, " & _
                " sAct.SubID As SubActivityID, ISNULL(uAct.SubDescr,sAct.SubDescr) As SubActivityDescr, " & _
                " ISNULL(uAct.NumVal2,sAct.NumVal2) As DaysReqd, ISNULL(uAct.Priviledge,sAct.Priviledge) As AssoTypeID, " & _
                " 0 as recDirty, 1 as IsSelected " & _
                " From sysData22 sAct " & _
                " Left Join userData22 uAct On uAct.GenID=sAct.GenID And uAct.MainID = sAct.MainID And uAct.SubID = sAct.SubID " & _
                " Where sAct.GenID='46' And Convert(int, sAct.MainID) = " & int0ActivityTypeID & " "

            str0Value = ""
            If Val(Mid(str0POModeApplicability, 1, 1)) < 1 Then str0Value &= IIf(Trim(str0Value) = "", "", ",") & "'C'"
            If Val(Mid(str0POModeApplicability, 2, 1)) < 1 Then str0Value &= IIf(Trim(str0Value) = "", "", ",") & "'S'"
            If Val(Mid(str0POModeApplicability, 3, 1)) < 1 Then str0Value &= IIf(Trim(str0Value) = "", "", ",") & "'P'"
            If Trim(str0Value) <> "" Then str0Qry &= " And Substring(sAct.SubID,1,1) not in (" & str0Value & ")"
            str0Qry &= " Order by sAct.SubID "
            dt0 = CommonFxn.GetData(str0Qry).Tables(0)
            ' ---------------------------------------------------------------

            str0Value = BuildSubActivityString(dt0.Select("1=1"))
            Return str0Value
        End Function
        Public Function BuildSubActivityString(ByVal dr00() As DataRow) As String
            Dim int00 As Integer
            Dim str00 As String

            ' -- Build String -----------------------------------------------
            str00 = ""
            For int00 = 0 To dr00.Length - 1
                If Trim(dr00(int00).Item("SubActivityID")) <> "" Then
                    str00 &= IIf(Trim(str00) = "", "", "|") _
                        & Trim(dr00(int00).Item("SubActRowID")) _
                        & "~" & Replace(dr00(int00).Item("SubActivityDescr"), "'", "&#39;") _
                        & "~" & Mid(Trim(dr00(int00).Item("SubActivityID")), 1, 1) _
                        & "~" & Trim(dr00(int00).Item("SubActivityID")) _
                        & "~" & Format(dr00(int00).Item("DaysReqd"), "0") _
                        & "~" & Format(dr00(int00).Item("AssoTypeID"), "0") _
                        & "~" & dr00(int00).Item("IsSelected")
                End If
            Next
            ' ---------------------------------------------------------------
            Return str00
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry As String
            Dim blnHdrDirty, blnDtlDirty As Boolean

            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = GetTemplateHeader()
            blnDtlDirty = GetTemplateActivityDetails()
            ' ------------------------------------------------------------

            ' -- Server side validations --------------------------------
            strQry = " Select pRowID From TnAMasterRoute " & _
                " Where pRowID <> '" & strpRowID & "' And ActivityCalendarType = " & intActivityCalendarType & " " & _
                "       And BaseMat " & IIf(Trim(dtHdr.Rows(0).Item("BaseMat")) = "", "is null", " = '" & Trim(dtHdr.Rows(0).Item("BaseMat")) & "'") & " " & _
                "       And ProdRoute = '" & Replace(dtHdr.Rows(0).Item("ProdRoute"), "'", "''") & "' "
            ds = CommonFxn.GetData(strQry)

            If ds.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Duplicate Activity Calendar Template Name!")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' == Save DataTable to Database ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Save Template Header -----------------------------------
            If blnHdrDirty Then         ' Save Header Information
                If strpRowID = "" Then
                    strpRowID = CommonFxn.GenerateNewID("TnAMasterRoute")
                    'Inserting the Data
                    strQry = "Insert into TnAMasterRoute (pRowID, LocID, ActivityCalendarType, " & _
                        " ProdRoute, CalenderDays, BaseMat, Status, recDirty, recEnable, recUser) " & _
                        " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "',  " & _
                        " " & intActivityCalendarType & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("ProdRoute")), "'", "''") & "', " & _
                        " " & Val(dtHdr.Rows(0).Item("CalenderDays")) & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("BaseMat")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("BaseMat")) & "'") & ", " & _
                        " 1, 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of TnAMasterRoute", "TnAMasterRoute") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert TnAMasterRoute record!")
                        Exit Sub
                    End If
                Else
                    strQry = "Update TnAMasterRoute Set ProdRoute = '" & Replace(Trim(dtHdr.Rows(0).Item("ProdRoute")), "'", "''") & "', " & _
                        " CalenderDays = " & Val(dtHdr.Rows(0).Item("CalenderDays")) & ", " & _
                        " BaseMat = " & IIf(Trim(dtHdr.Rows(0).Item("BaseMat")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("BaseMat")) & "'") & ", " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                        " Status= " & IIf(Val(dtHdr.Rows(0).Item("Status")) = 2, 1, Val(dtHdr.Rows(0).Item("Status"))) & " " & _
                        " Where pRowID = '" & strpRowID & "' And ActivityCalendarType = " & intActivityCalendarType & " "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of TnAMasterRoute", "TnAMasterRoute") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update TnAMasterRoute record!")
                        Exit Sub
                    End If
                End If
            End If
            ' ------------------------------------------------------------

            ' -- Save Activity Details ----------------------------------
            If blnDtlDirty Or intMode = 1 Then
                If Not SaveTemplateActivityDetails() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not update the Activity Calendar")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")

            If Not LoadData() Then
                intSaveSuccess = 7
            Else
                intSaveSuccess = 1
            End If
        End Sub
        Private Function GetTemplateHeader() As Boolean
            Dim blnDirty As Boolean
            ' -- Get Header Information ----------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ProdRoute", Trim(Request("txtProdRoute")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CalenderDays", Val(Request("txtCDays")), blnDirty)
            If IsBaseMaterialApplicable Then blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BaseMat", cboBase.SelectedItem.Value, blnDirty)
            Return blnDirty
            ' --------------------------------------------------------------------
        End Function
        Private Sub btnCopy_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCopy.ServerClick
            Dim strSrcRowID As String, strOrginalMode As Int16
            strSrcRowID = strpRowID : strOrginalMode = intMode
            strpRowID = "" : intMode = 1
            btnUpdate_ServerClick(sender, e)
            If lblErrorMsg.Visible Then strpRowID = strSrcRowID : intMode = strOrginalMode
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Save & Get Activity Details "
        Private Function SaveTemplateActivityDetails() As Boolean
            Dim i As Integer
            Dim strQry, strNewRowID As String

            For i = 0 To dtActivity.Rows.Count - 1
                ' If dtActivity.Rows(i).Item("recDirty") = 1 Or intMode = 1 Then
                If dtActivity.Rows(i).Item("IsSelected") > 0 Then
                    If Trim(dtActivity.Rows(i).Item("pRowID")) = "" Or intMode = 1 Then
                        strNewRowID = CommonFxn.GenerateNewID("TnAInspecRoute")
                        strQry = "Insert into TnAInspecRoute (pRowID, LocID, TnAHdrID, " & _
                            " SeqNo, ActivityID, ActivityID1, ActivityDescr, StartsAfter, NotRqdForRepeat, " & _
                            " RqdForCoordinationOrder, RqdForSalesOrder, RqdForPurchaseOrder, " & _
                            " ResponsibilityID, JointResponsibilityID, DaysReqd, recEnable, recDirty, recUser ) " & _
                            " Values( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strpRowID) & "',  " & _
                            " " & dtActivity.Rows(i).Item("SeqNo") & ", " & _
                            " " & IIf(Trim(dtActivity.Rows(i).Item("ActivityID")) = "", "Null", "'" & Trim(dtActivity.Rows(i).Item("ActivityID")) & "'") & ", " & _
                            " " & IIf(Trim(dtActivity.Rows(i).Item("ActivityID1")) = "", "Null", "'" & Trim(dtActivity.Rows(i).Item("ActivityID1")) & "'") & ", " & _
                            " '" & Replace(Trim(dtActivity.Rows(i).Item("ActivityDescr")), "'", "''") & "', " & _
                            " " & dtActivity.Rows(i).Item("StartsAfter") & ", " & _
                            " " & dtActivity.Rows(i).Item("NotRqdForRepeat") & ", " & _
                            " " & dtActivity.Rows(i).Item("RqdForCoordinationOrder") & ", " & _
                            " " & dtActivity.Rows(i).Item("RqdForSalesOrder") & ", " & _
                            " " & dtActivity.Rows(i).Item("RqdForPurchaseOrder") & ", " & _
                            " '" & dtActivity.Rows(i).Item("ResponsibilityID") & "' , " & _
                            " '" & Format(dtActivity.Rows(i).Item("JointResponsibilityID"), "00") & "' , " & _
                            " " & dtActivity.Rows(i).Item("DaysReqd") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        If Not SaveTemplateSubActivityDetails(strpRowID, strNewRowID, Trim(dtActivity.Rows(i).Item("ActivityID"))) Then Return False
                    Else
                        strNewRowID = dtActivity.Rows(i).Item("pRowID")
                        strQry = " Update TnAInspecRoute Set" & _
                            " SeqNo = " & dtActivity.Rows(i).Item("SeqNo") & ", " & _
                            " ActivityID = " & IIf(Trim(dtActivity.Rows(i).Item("ActivityID")) = "", "Null", "'" & Trim(dtActivity.Rows(i).Item("ActivityID")) & "'") & ", " & _
                            " ActivityID1 = " & IIf(Trim(dtActivity.Rows(i).Item("ActivityID1")) = "", "Null", "'" & Trim(dtActivity.Rows(i).Item("ActivityID1")) & "'") & ", " & _
                            " ActivityDescr = '" & Replace(Trim(dtActivity.Rows(i).Item("ActivityDescr")), "'", "''") & "', " & _
                            " StartsAfter = " & dtActivity.Rows(i).Item("StartsAfter") & ", " & _
                            " NotRqdForRepeat = " & dtActivity.Rows(i).Item("NotRqdForRepeat") & ", " & _
                            " RqdForCoordinationOrder = " & dtActivity.Rows(i).Item("RqdForCoordinationOrder") & ", " & _
                            " RqdForSalesOrder = " & dtActivity.Rows(i).Item("RqdForSalesOrder") & ", " & _
                            " RqdForPurchaseOrder = " & dtActivity.Rows(i).Item("RqdForPurchaseOrder") & ", " & _
                            " ResponsibilityID = '" & dtActivity.Rows(i).Item("ResponsibilityID") & "', " & _
                            " JointResponsibilityID = '" & Format(dtActivity.Rows(i).Item("JointResponsibilityID"), "00") & "', " & _
                            " DaysReqd = " & dtActivity.Rows(i).Item("DaysReqd") & ", " & _
                            " recEnable = 1, recDirty = 1, recUser = '" & CommonFxn.User.ID & "', " & _
                            " recDt = getDate() " & _
                            " Where pRowID = '" & dtActivity.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        If Not SaveTemplateSubActivityDetails(strpRowID, dtActivity.Rows(i).Item("pRowID"), _
                            Trim(dtActivity.Rows(i).Item("ActivityID"))) Then Return False
                    End If
                ElseIf dtActivity.Rows(i).Item("pRowID") <> "" And intMode <> 1 Then
                    strQry = " Delete TnAInspecRouteDtl " _
                        & " Where TnAHdrID = '" & Trim(strpRowID) & "' " _
                        & "         And TnAActRowID = '" & Trim(dtActivity.Rows(i).Item("pRowID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                    strQry = " Delete TnAInspecRoute " _
                        & " Where TnAHdrID = '" & Trim(strpRowID) & "' " _
                        & "         And pRowID = '" & Trim(dtActivity.Rows(i).Item("pRowID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
                ' End If
            Next

            Return True
        End Function
        Private Function GetTemplateActivityDetails() As Boolean
            Dim strTemp, arrTemp(), arrval() As String
            Dim dr(), Ndr As DataRow
            Dim i As Integer
            Dim blnDtlDirty As Boolean

            'Updating the DataTable
            strTemp = Trim(Request("hdTnAMaster_Activity_Save"))
            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            For i = 0 To arrTemp.Length - 1
                arrval = Split(arrTemp(i), "!~|")
                If arrval.Length < 19 Then ReDim Preserve arrval(18)
                If Trim(arrval(2)) & Trim(arrval(3)) = "" Or Trim(arrval(4)) = "" Then Continue For

                dr = dtActivity.Select("ActivityID = '" & Trim(arrval(2)) & "' And ActivityID1 = '" & Trim(arrval(3)) & "'")

                If dr.Length < 1 Then
                    Ndr = dtActivity.NewRow()
                    Ndr.Item("pRowID") = ""
                    Ndr.Item("SeqNo") = Val(arrval(0))
                    Ndr.Item("ActivityID") = Trim(arrval(2))
                    Ndr.Item("ActivityID1") = Trim(arrval(3))
                    Ndr.Item("ActivityDescr") = Trim(arrval(4))
                    Ndr.Item("IsSelected") = Val(arrval(5))
                    Ndr.Item("ActivityTypeID") = Val(arrval(6))
                    Ndr.Item("ActivityTypeDescr") = Trim(arrval(7))
                    Ndr.Item("ActivityStage") = Val(arrval(8))
                    Ndr.Item("ActivityStageDescr") = Trim(arrval(9))
                    Ndr.Item("NotRqdForRepeat") = Val(arrval(10))
                    Ndr.Item("StartsAfter") = Val(arrval(11))
                    Ndr.Item("DaysReqd") = Val(arrval(12))
                    Ndr.Item("ResponsibilityID") = Trim(arrval(13))
                    Ndr.Item("JointResponsibilityID") = Val(arrval(14))
                    Ndr.Item("RqdForCoordinationOrder") = Val(arrval(15))
                    Ndr.Item("RqdForSalesOrder") = Val(arrval(16))
                    Ndr.Item("RqdForPurchaseOrder") = Val(arrval(17))
                    Ndr.Item("recDirty") = 1
                    dtActivity.Rows.Add(Ndr)
                    blnDtlDirty = True
                Else
                    Ndr = dr(0)
                    If Val(Ndr.Item("SeqNo")) <> Val(arrval(0)) _
                            Or Val(Ndr.Item("IsSelected")) <> Val(arrval(5)) _
                            Or Val(Ndr.Item("NotRqdForRepeat")) <> Val(arrval(10)) _
                            Or Val(Ndr.Item("StartsAfter")) <> Val(arrval(11)) _
                            Or Val(Ndr.Item("DaysReqd")) <> Val(arrval(12)) _
                            Or Trim(Ndr.Item("ResponsibilityID")) <> Trim(arrval(13)) _
                            Or Val(Ndr.Item("JointResponsibilityID")) <> Val(arrval(14)) _
                            Or Val(Ndr.Item("RqdForCoordinationOrder")) <> Val(arrval(15)) _
                            Or Val(Ndr.Item("RqdForSalesOrder")) <> Val(arrval(16)) _
                            Or Val(Ndr.Item("RqdForPurchaseOrder")) <> Val(arrval(17)) Then

                        Ndr.Item("SeqNo") = Val(arrval(0))
                        Ndr.Item("IsSelected") = Val(arrval(5))
                        Ndr.Item("NotRqdForRepeat") = Val(arrval(10))
                        Ndr.Item("StartsAfter") = Val(arrval(11))
                        Ndr.Item("DaysReqd") = Val(arrval(12))
                        Ndr.Item("ResponsibilityID") = Trim(arrval(13))
                        Ndr.Item("JointResponsibilityID") = Val(arrval(14))
                        Ndr.Item("RqdForCoordinationOrder") = Val(arrval(15))
                        Ndr.Item("RqdForSalesOrder") = Val(arrval(16))
                        Ndr.Item("RqdForPurchaseOrder") = Val(arrval(17))
                        Ndr.Item("recDirty") = 1

                        blnDtlDirty = True
                    End If
                End If
                If GetTemplateSubActivityDetails(Ndr, Trim(arrval(18))) Then
                    Ndr.Item("recDirty") = 1
                    blnDtlDirty = True
                End If

            Next
            Return blnDtlDirty
        End Function
#End Region

#Region " Save & Get Sub-Activity Details "
        Private Function SaveTemplateSubActivityDetails(ByVal strTnAHdrID As String, ByVal strActRowID As String, ByVal strActID As String) As Boolean
            Dim iSa As Integer
            Dim strSaQry, strNewSaRowID As String
            Dim drSa() As DataRow
            If Trim(strActID) = "" Then Return True
            drSa = dtSubActivity.Select("ActivityID = '" & Trim(strActID) & "'")
            For iSa = 0 To drSa.Length - 1
                If drSa(iSa).Item("IsSelected") > 0 And Trim(drSa(iSa).Item("SubActivityID")) <> "" Then
                    If Trim(drSa(iSa).Item("SubActRowID")) = "" Then
                        strNewSaRowID = CommonFxn.GenerateNewID("TnAInspecRouteDtl")
                        strSaQry = "Insert into TnAInspecRouteDtl (pRowID, LocID, TnAHdrID, TnAActRowID, " & _
                            " SubActivityID, SubActivityDescr, DaysReqd, AssoTypeID, recEnable, recDirty, recUser ) " & _
                            " Values( '" & strNewSaRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strTnAHdrID) & "', '" & Trim(strActRowID) & "', " & _
                            " '" & Trim(drSa(iSa).Item("SubActivityID")) & "', " & _
                            " '" & Replace(Trim(drSa(iSa).Item("SubActivityDescr")), "'", "''") & "', " & _
                            " " & drSa(iSa).Item("DaysReqd") & ", " & _
                            " '" & Format(drSa(iSa).Item("AssoTypeID"), "00") & "' , " & _
                            " 1, 1, '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strSaQry) < 0 Then Return False
                    Else
                        strSaQry = "Update TnAInspecRouteDtl Set " & _
                            " SubActivityDescr = '" & Replace(Trim(drSa(iSa).Item("SubActivityDescr")), "'", "''") & "', " & _
                            " DaysReqd = " & drSa(iSa).Item("DaysReqd") & ", " & _
                            " AssoTypeID = '" & Format(drSa(iSa).Item("AssoTypeID"), "00") & "' , " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where TnAHdrID = '" & Trim(strTnAHdrID) & "' " & _
                            "         And TnAActRowID = '" & Trim(strActRowID) & "' " & _
                            "         And pRowID = '" & Trim(drSa(iSa).Item("SubActRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strSaQry) < 0 Then Return False
                    End If
                ElseIf Trim(drSa(iSa).Item("SubActRowID")) <> "" Then
                    strSaQry = " Delete TnAInspecRouteDtl " _
                        & " Where TnAHdrID = '" & Trim(strTnAHdrID) & "' " _
                        & "         And TnAActRowID = '" & Trim(strActRowID) & "' " _
                        & "         And pRowID = '" & Trim(drSa(iSa).Item("SubActRowID")) & "' "
                    If CommonFxn.ExecuteQuery(strSaQry) < 0 Then Return False
                End If
            Next
            Return True
        End Function
        Private Function GetTemplateSubActivityDetails(ByVal drAct As DataRow, ByVal strSubActString As String) As Boolean
            Dim arrSaTemp(), arrSaVal() As String
            Dim drSa(), nSaDr As DataRow
            Dim iSa As Integer
            Dim blnSubDtlDirty As Boolean

            If Trim(drAct.Item("ActivityID")) = "" Then Return False

            ' -- Delete If Actuvity has No Sub Activities --------------------------
            If Trim(strSubActString) = "" Then
                drSa = dtSubActivity.Select("ActivityID = '" & Trim(drAct.Item("ActivityID")) & "'")
                For iSa = 0 To drSa.Length - 1
                    drSa(iSa).Item("IsSelected") = 0
                Next
                Return True
            End If
            ' ----------------------------------------------------------------------

            arrSaTemp = Split(strSubActString, "#")

            For iSa = 0 To arrSaTemp.Length - 1
                arrSaVal = Split(arrSaTemp(iSa), "~")
                If arrSaVal.Length < 6 Then ReDim Preserve arrSaVal(5)

                If Trim(arrSaVal(2)) <> "" Then
                    drSa = dtSubActivity.Select("ActivityID = '" & Trim(drAct.Item("ActivityID")) & "' " _
                        & " And SubActivityID = '" & Trim(arrSaVal(2)) & "'")
                    If drSa.Length = 0 Then
                        nSaDr = dtSubActivity.NewRow()

                        nSaDr.Item("ActRowID") = Trim(drAct.Item("pRowID"))
                        nSaDr.Item("ActivityID") = Trim(drAct.Item("ActivityID"))
                        nSaDr.Item("ActivityTypeID") = Trim(drAct.Item("ActivityTypeID"))
                        nSaDr.Item("ActivityDescr") = Trim(drAct.Item("ActivityDescr"))

                        nSaDr.Item("SubActRowID") = ""
                        nSaDr.Item("SubActivityID") = Trim(arrSaVal(2))
                        nSaDr.Item("SubActivityDescr") = Trim(arrSaVal(3))
                        nSaDr.Item("DaysReqd") = Val(arrSaVal(4))
                        nSaDr.Item("AssoTypeID") = Val(arrSaVal(5))
                        nSaDr.Item("recDirty") = 1
                        nSaDr.Item("IsSelected") = 1
                        dtSubActivity.Rows.Add(nSaDr)
                        blnSubDtlDirty = True
                    Else
                        nSaDr = drSa(0)
                        If nSaDr.Item("SubActivityDescr") <> Trim(arrSaVal(3)) _
                                Or nSaDr.Item("DaysReqd") <> Val(arrSaVal(4)) _
                                Or nSaDr.Item("AssoTypeID") <> Val(arrSaVal(5)) Then
                            nSaDr.Item("SubActivityDescr") = Trim(arrSaVal(3))
                            nSaDr.Item("DaysReqd") = Val(arrSaVal(4))
                            nSaDr.Item("AssoTypeID") = Val(arrSaVal(5))
                            nSaDr.Item("recDirty") = 1
                            nSaDr.Item("IsSelected") = 1
                            blnSubDtlDirty = True
                        End If
                    End If
                End If
            Next
            Return blnSubDtlDirty
        End Function
#End Region

#Region " Approve Data "
        Private Sub BTnApprove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnApprove.ServerClick
            Dim strQry As String

            ' ---------------- Update Approve Status Requisition ---------------------------------
            If btnApprove.Visible = True Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                strQry = "UPDate TnAMasterRoute " & _
                        " Set Status = 3 Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("pRowID")), "TnAMasterRoute Status Updation", "Requisition Header") < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not update Item Master Status!")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intSaveSuccess = 1
            LoadData()
            'CommonFxn.getDatatoConsolidate("IN", strpRowID)
        End Sub
        Private Sub BtnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick
            Dim strQry As String

            If btnRework.Visible = True Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                strQry = "UPDate TnAMasterRoute " & _
                    " Set Status = 2 Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("pRowID")), "TnAMasterRoute Status Updation", "Requisition Header") < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not update Item Master Status!")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intSaveSuccess = 1
            LoadData()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.TnAMaster,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('TNAMASTER', TnAMaster, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append(BuildClientSideScript_Activity())
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   var oTxt;" & vbNewLine)

            sbScript.Append("   oTxt = GetObjectByID('txtProdRoute');" & vbNewLine)
            sbScript.Append("   if(oTxt != null && IsBlank(oTxt.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Activity Template Name.'); oTxt.focus(); return false; }" & vbNewLine)

            sbScript.Append("   oTxt = GetObjectByID('txtCDays');" & vbNewLine)
            sbScript.Append("   if(oTxt != null && getInteger(oTxt.value) <= 0)" & vbNewLine)
            sbScript.Append("   { alert('Please specify Calender Days.'); oTxt.focus(); return false; }" & vbNewLine)

            sbScript.Append("   if(!TnAMaster_Activity_Save()) return false;" & vbNewLine)

            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("   SetParentValueByID('hdLoadStyleID', '', '" & strpRowID & "');" & vbNewLine)
                sbScript.Append("   if(GetParentObjectByID('btnPageReload') != null) " & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnPageReload', '', 'click', '');" & vbNewLine)
                sbScript.Append("   else SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If
            If intSaveSuccess = 7 Then sbScript.Append("   CloseME();" & vbNewLine)

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight - 20, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
