Namespace BuyerEaseBH

    Partial Class POWizardPrompt
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtStartDate As New DataTable

        Public strOptionID, strEntryMode, strPOItemHdrRowID, strParamInfo, strFormCaption, strStartDate, strEndDate, strCaptionConfigPrefix, sScript, _
            sC1Win, sReturnField, sPostActionButton As String
        Public intDtFormat, intMode As Integer
        Public blnCanPlanOnHoliday As Boolean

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

#Region " Load Data "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Request("OptionID")
            strEntryMode = Trim(Request("EntryMode"))
            strPOItemHdrRowID = Trim(Request("POItemHdrRowID"))
            strParamInfo = Trim(Request("ParamInfo"))
            sC1Win = Trim(Request("__gsC1Win"))
            sReturnField = Trim(Request("ReturnField"))
            sPostActionButton = Trim(Request("PostActionButton"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0

            intMode = 2
            SetVars()
            Me.Title = strFormCaption
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            sScript = ""
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Display Data "
        Private Sub SetVars()
            Select Case Val(strEntryMode)
                Case 51, 55                 ' Generate TnA
                    strFormCaption = "Generate TnA"
                Case 56                     ' Select T n A Dates
                    strFormCaption = "Select T n A Dates"
                Case 52                     ' Revise TnA
                    strFormCaption = "Revise TnA"
                Case 71                     ' Voyage
                    strFormCaption = "Voyage Details"
                Case 92                     ' Extend Delivery
                    strFormCaption = "Extend Delivery"
                Case 50, 60                     ' Add Activity
                    strFormCaption = "Add Activity"
            End Select
        End Sub

        Public Sub DisplayData()
            Select Case Val(strEntryMode)
                Case 71                     ' Voyage
                    DisplayVoyage()
                Case 92                     ' Extend Delivery
                    DisplayExtendDelivery()
                Case 50                     ' Add Activity
                    DisplayAddActivity()
                Case 51                     ' Genrate TnA
                    DisplayGenerateTnA()
                Case 55, 56                     ' Genrate TnA in Bulk
                    DisplayGenerateTnABulk()
                Case 52                     ' Revise TnA
                    DisplayReviseTnA()
                Case 60                     ' Add New Activity
                    DisplayAddNewActivity()
            End Select
        End Sub
        Public Function BuildScript() As String
            Dim strSomeScript As String
            strSomeScript = ""
            Select Case Val(strEntryMode)
                Case 71                     ' Voyage
                    strSomeScript = BuildScript_Voyage()
                Case 92                     ' Extend Delivery
                    strSomeScript = BuildScript_ExtendDelivery()
                Case 50                     ' Add Activity
                    strSomeScript = BuildScript_AddActivity()
                Case 51                     ' Genrate TnA
                    strSomeScript = BuildScript_GenerateTnA()
                Case 55, 56                     ' Genrate TnA in Bulk
                    strSomeScript = BuildScript_GenerateTnABulk()
                Case 52                     ' Revise TnA
                    strSomeScript = BuildScript_ReviseTnA()
                Case 60                     ' Add New Activity
                    strSomeScript = BuildScript_AddNewActivity()
            End Select
            Return strSomeScript
        End Function
#End Region

#Region " 50 - Add Activity "
        Public Sub DisplayAddActivity()
            Dim iActType As Integer
            Dim strQry, strValue, arrParamInfo() As String
            Dim ds0 As DataSet

            ' ---- Load Details ---------------------------------------------------------
            arrParamInfo = Split(strParamInfo, "!~|")
            If arrParamInfo.Length < 6 Then ReDim Preserve arrParamInfo(5)
            iActType = Val(arrParamInfo(5))

            strQry = " Select ISNULL(POHdr.MRTeam,'') As MRTeamID, ISNULL(stMR.UserName,'') As MRTeam,  " & _
                " ISNULL(POHdr.LRID,'') As LRTeamID, ISNULL(stLR.UserName,'') As LRTeam, " & _
                " ISNULL(POHdr.QRID,'') As QRTeamID, ISNULL(stQR.UserName,'') As QRTeam, " & _
                " ISNULL(POHdr.QPAID,'') QPATeamID,  ISNULL(stQPA.UserName,'') As QPATeam " & _
                " From POItemHdr " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Left Join SubTeamHeader stMR on stMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader stLR on stLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader stQR on stQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader stQPA on stQPA.pRowID = POHdr.QPAID " & _
                " Where POItemHdr.pRowID = '" & Trim(strPOItemHdrRowID) & "' "
            ds0 = CommonFxn.GetData(strQry)
            ' ---------------------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='4' border='0' width='100%' align='center'>")
            Response.Write("<tr><td nowrap colspan='2' class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold XXSmall'>&nbsp;Please Specify Activity details&nbsp;</td></tr>")

            ' -- Activity via Help ------------------------------------------------------
            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                & " " & IIf(intMode <> 0, "true", "false") & ", " & Chr(34) & "img_HelpIcon_50_0" & Chr(34) & ", " & Chr(34) & "img_UndoIcon_50_0" & Chr(34) & ", ##SHOW##)"
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTopSilver questext2 XXSmall'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "045" & Chr(34) & ")'>Activity</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='90%' class='BorderLeft BorderTopSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input type='text' name='txtNewActivityDs' id='txtNewActivityDs' readonly value='" & Replace(Trim(arrParamInfo(0)), "'", "&#039;") & "' class='InputNoBorder questext2' style='width:86%' />")
            Response.Write("<input type='hidden' name='txtNewActivityDs2' id='txtNewActivityDs2' value='' />")
            Response.Write("<input type='hidden' name='hdNewActivityID' id='hdNewActivityID' value='" & Trim(arrParamInfo(1)) & "' />")
            Response.Write("<input type='hidden' name='hdNewActivityType' id='hdNewActivityType' value='" & Trim(arrParamInfo(5)) & "' />")
            Response.Write("<input type='button' id='btnNewActivitySelected' name='btnNewActivitySelected' value='' onclick='AddNewActivityFromHelp()' style='width:0px;height:0px;display:none' />")
            If intMode <> 0 Then
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif"
                Response.Write("<img id='img_HelpIcon_50_0' src='" & strValue & "' style='cursor: pointer; visibility: hidden' alt='Select Activity' onclick='OpenHelp(" & Chr(34) & "228" & Chr(34) & "," & Chr(34) & "txtNewActivityDs2" & Chr(34) & ", " & Chr(34) & "hdNewActivityID" & Chr(34) & ", " & Chr(34) & "btnNewActivitySelected" & Chr(34) & ")' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            '----------------------------------------------------------------------------

            ' -- Build Team Combo - Responsibilities ------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTop questext2 XXSmall'>")
            Response.Write("&nbsp;Responsibility&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='90%' class='BorderLeft BorderTop BorderRightSilver questext2 XXSmall'>")
            Response.Write("<select name='cboTnATeams' id='cboTnATeams' style='width:100%'>")
            If Trim(ds0.Tables(0).Rows(0).Item("MRTeamID")) <> "" Then
                Response.Write("<option " & IIf("01" & ds0.Tables(0).Rows(0).Item("MRTeamID") = Trim(arrParamInfo(2)), " selected ", " ") & " value='" & "01" & ds0.Tables(0).Rows(0).Item("MRTeamID") & "'>" & ds0.Tables(0).Rows(0).Item("MRTeam") & "</option>")
            End If
            If Trim(ds0.Tables(0).Rows(0).Item("LRTeamID")) <> "" Then
                Response.Write("<option " & IIf("02" & ds0.Tables(0).Rows(0).Item("LRTeamID") = Trim(arrParamInfo(2)), " selected ", " ") & " value='" & "02" & ds0.Tables(0).Rows(0).Item("LRTeamID") & "'>" & ds0.Tables(0).Rows(0).Item("LRTeam") & "</option>")
            End If
            If Trim(ds0.Tables(0).Rows(0).Item("QRTeamID")) <> "" Then
                Response.Write("<option " & IIf("03" & ds0.Tables(0).Rows(0).Item("QRTeamID") = Trim(arrParamInfo(2)), " selected ", " ") & " value='" & "03" & ds0.Tables(0).Rows(0).Item("QRTeamID") & "'>" & ds0.Tables(0).Rows(0).Item("QRTeam") & "</option>")
            End If
            If Trim(ds0.Tables(0).Rows(0).Item("QPATeamID")) <> "" Then
                Response.Write("<option " & IIf("04" & ds0.Tables(0).Rows(0).Item("QPATeamID") = Trim(arrParamInfo(2)), " selected ", " ") & " value='" & "04" & ds0.Tables(0).Rows(0).Item("QPATeamID") & "'>" & ds0.Tables(0).Rows(0).Item("QPATeam") & "</option>")
            End If
            Response.Write("</select>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '----------------------------------------------------------------------------

            ' -- Activity Target Date ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTop XXSmall questext2'>")
            Response.Write("&nbsp;Target Date&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='90%' class='BorderLeft BorderTop BorderRightSilver questext2 XXSmall'>")

            Response.Write("<table cellspacing='0' cellpadding='0' border='0' width='100%' align='left'>")
            Response.Write("<tr>")
            'Response.Write("<td nowrap width='1%' align='left' id='tdAddActivityStartCaption' style='display:" & IIf(iActType = 2 Or iActType = 3, "", "none") & ";'>&nbsp;" & IIf(iActType = 2, "Submission", "Start") & "&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left' id='tdAddActivityStartCaption' class='questext2'>&nbsp;Start&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left' id='tdAddActivityStartDate'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtStartNewActivityDt", "hdStartNewActivityDt", IIf(Trim(arrParamInfo(4)) = "", Trim(arrParamInfo(3)), Trim(arrParamInfo(4))), , , True))
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' align='left' id='tdAddActivityEndCaption' class='questext2'>&nbsp;&nbsp;&nbsp;End&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtNewActivityDt", "hdNewActivityDt", Trim(arrParamInfo(3)), , , True))
            Response.Write("</td>")
            Response.Write("<td width='96%'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '----------------------------------------------------------------------------

            ' -- Submit buttons ---------------------------------------------------------
            Response.Write("<tr><td nowrap colspan='2' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='2' align='center' class=''>")
            Response.Write("<input type='button' name='btnOkay' id='btnOkay' value='Add Activity' onclick='javascript:SaveAddActivity()' class='InputButtonBorder XXSmall' style='height:22px; width: 80px' />&nbsp;")
            Response.Write("<input type='button' name='btnCancel' id='btnCancel' value='Cancel' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputButtonBorder XXSmall' style='height:22px; width: 80px' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            '----------------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
        Private Function BuildScript_AddActivity() As String
            Dim strSomeScript As String
            strSomeScript = ""

            ' ---- Validate and Return ---------------------------------
            ' ----------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " 51 - Generate TnA "
        Public Sub DisplayGenerateTnA()
            Dim arrParamInfo() As String

            ' ---- Load Details ---------------------------------------------------------
            arrParamInfo = Split(strParamInfo, "!~|")
            If arrParamInfo.Length < 2 Then ReDim Preserve arrParamInfo(1)
            strStartDate = arrParamInfo(0) : strEndDate = arrParamInfo(1)
            GetTnADates()
            ' ---------------------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='2' border='0' width='100%' align='center'>")
            Response.Write("<tr><td colspan='5' class='GroupBorderLeft GroupBorderRight GroupBorderTop GroupBorderBottom silver questext2 Bold XXSmall'>")
            Response.Write("&nbsp;Please Specify TnA Period&nbsp;</td></tr>")

            ' -- Column Heading ---------------------------------------------------------
            Response.Write("<tr class='silver questext2 Bold'>")
            Response.Write("<td width='3%' class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='40%' align=center valign=middle>&nbsp;Start Date&nbsp;</td>")
            Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='40%' align=center valign=middle>&nbsp;End Date&nbsp;</td>")
            Response.Write("<td width='3%' class='GroupBorderRight'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -- Display Body -----------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='3%' class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='40%' align=center valign=Top>")
            DisplayDateSelection(0)
            Response.Write("</td>")
            Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='40%' align=center valign=Top>")
            DisplayDateSelection(1)
            Response.Write("</td>")
            Response.Write("<td width='3%' class='GroupBorderRight'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -- Start & End Date -------------------------------------------------------
            Response.Write("<tr class='silver questext2 Bold'>")
            Response.Write("<td width='3%' class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='40%' align=center valign=Top class='questext2 Bold'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtTnAStartDt", "hdTnAStartDt", strStartDate, , , True))
            Response.Write("</td>")
            Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='40%' align=center valign=Top class='questext2 Bold'>")

            Response.Write(FrontObject.GetC1DateTextHTML("txtTnAEndDt", "hdTnAEndDt", strEndDate, , , True))
            Response.Write("</td>")
            Response.Write("<td width='3%' class='GroupBorderRight'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -- Display Body -----------------------------------------------------------
            Response.Write("<tr><td nowrap colspan='5' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")

            ' -- Submit buttons ---------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='5' align='center' class=''>")
            Response.Write("<input type='button' name='btnOkay' id='btnOkay' value='Generate' onclick='javascript:SaveTnA()' class='InputButtonBorder XXSmall' style='height:22px; width: 72px' />&nbsp;")
            Response.Write("<input type='button' name='btnCancel' id='btnCancel' value='Cancel' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputButtonBorder XXSmall' style='height:22px; width: 72px' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
        Private Sub DisplayDateSelection(ByVal intDateType As Int16)
            Dim intLoop As Integer
            Dim strAncString As String
            Dim dr() As DataRow

            dr = dtStartDate.Select("DateType=" & intDateType & "", "DateSr")
            If dr.Length < 1 Then Response.Write("&nbsp;") : Exit Sub

            Response.Write("<table cellSpacing='0' cellpadding='2' width='100%' border='0'>")
            For intLoop = 0 To dr.Length - 1

                strAncString = "javascript:SelectTnADate(" & intLoop & ", " & intDateType & "," & Chr(34) & CommonFxn.DateCheck.DateToString(dr(intLoop).Item("WorkingDate")) & Chr(34) & ")"

                Response.Write("<tr>")
                Response.Write("<td width='40%' nowrap align=" & IIf(LCase(Trim(dr(intLoop).Item("DateName"))) = "or", "right", "left") & " valign=middle class='questext2'>" & dr(intLoop).Item("DateName") & "")
                Response.Write("<td nowrap width='20%' align='left' valign=middle class='questext2'>")
                Response.Write("<input type=radio name='rdDt" & intDateType & "' id='rdDt" & intDateType & "' value=" & intLoop & " " & IIf(intLoop = 0, " checked ", "") & " onclick='" & strAncString & "' " & IIf(intMode > 0, "", " disabled ") & ">")
                Response.Write("<a class='questext' href='" & strAncString & "' />")
                Response.Write("&nbsp;&nbsp;" & CommonFxn.DateCheck.DateToString(dr(intLoop).Item("DateValue")) & "&nbsp;</a>")
                Response.Write("</td>")
                Response.Write("<td width='40%' nowrap align=Left valign=middle class='questext2'>&nbsp;")
                If Trim(dr(intLoop).Item("IsHoliday")) <> "" Then
                    Response.Write("<span class='ErrorMessage XXSmall Italics'>" & dr(intLoop).Item("IsHoliday") & "</small>&nbsp;")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")
            Next
            Response.Write("</table>")

        End Sub
        Private Function GetTnADates() As Boolean
            Dim strSql As String
            Dim dr() As DataRow
            ' ------- Get PO Dates ------------------------------------------
            strSql = " Select 0 As DateType, 0 As DateSr, Space(40) as DateName, Convert(datetime,null) as DateValue, " & _
               " Space(50) as IsHoliday, Convert(datetime,null) as WorkingDate Where 1=2"
            strSql &= "     " & Chr(253) & "            " & _
               " Select POHdr.POType, MIN(POHdr.recAddDt) As MinPOEntryDt, MAX(POHdr.recAddDt) As MaxPOEntryDt, " & _
                " MIN(POHdr.ReciptDate) As MinPOReceiptDt, MAX(POHdr.ReciptDate) As MaxPOReceiptDt, " & _
                " MIN(POHdr.BuyerPODt) As MinBuyerPODt, MAX(POHdr.BuyerPODt) As MaxBuyerPODt, " & _
                " MIN(POItemHdr.DeliveryDt) As MinDeliveryDt, MAX(POItemHdr.DeliveryDt) As MaxDeliveryDt, " & _
                " MIN(POItemHdr.ConfirmDelDt) As MinConfirmDelDt, MAX(POItemHdr.ConfirmDelDt) As MaxConfirmDelDt, " & _
                " MIN(POItemHdr.ShipTargetDt) As MinShipTargetDt, MAX(POItemHdr.ShipTargetDt) As MaxShipTargetDt, " & _
                " MIN(POItemHdr.ETD) As MinETD, MAX(POItemHdr.ETD) As MaxETD, " & _
                " MIN(POItemHdr.ExFactory) As MinExFactoryDt, MAX(POItemHdr.ExFactory) As MaxExFactoryDt, " & _
                " MIN(POItemHdr.ExtendedDt) As MinExtendedDt, MAX(POItemHdr.ExtendedDt) As MaxExtendedDt, " & _
                " MIN(POItemDtl.StartDt) As MinTnAStartDt, MAX(POItemDtl.StartDt) As MaxTnAStartDt, " & _
                " MIN(POItemDtl.EndDt) As MinTnAEndDt, MAX(POItemDtl.EndDt) As MaxTnAEndDt, " & _
                " getdate() as sysDt " & _
                " From POItemHdr " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Where POItemHdr.pRowID = '" & Trim(strPOItemHdrRowID) & "' " & _
                "       And POItemHdr.Status <= 20 " & _
                " Group by POHdr.POType "

            Dataset = CommonFxn.GetData(strSql)
            dtStartDate = Dataset.Tables(0)
            '----------------------------------------------------------------------------

            ' ------- Set Date Range ----------------------------------------------------
            If Dataset.Tables(1).Rows.Count > 0 Then
                strCaptionConfigPrefix = "76~" & IIf(Val(Dataset.Tables(1).Rows(0).Item("POType")) < 50, "21", "31") & "~"
                ' Generate TnA
                ' Start Date
                AddToDateTable("PO Entry Date", Dataset.Tables(1).Rows(0).Item("MinPOEntryDt"), Dataset.Tables(1).Rows(0).Item("MaxPOEntryDt"), 0, 14)
                AddToDateTable("Receipt Date", Dataset.Tables(1).Rows(0).Item("MinPOReceiptDt"), Dataset.Tables(1).Rows(0).Item("MaxPOReceiptDt"), 0, 13)
                AddToDateTable("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date", Dataset.Tables(1).Rows(0).Item("MinBuyerPODt"), Dataset.Tables(1).Rows(0).Item("MaxBuyerPODt"), 0, 12)
                AddToDateTable("TnA Start Date", Dataset.Tables(1).Rows(0).Item("MinTnAStartDt"), Dataset.Tables(1).Rows(0).Item("MaxTnAStartDt"), 0, 11)
                AddToDateTable("System Date", Dataset.Tables(1).Rows(0).Item("sysDt"), Dataset.Tables(1).Rows(0).Item("sysDt"), 0, 15)

                ' End Date
                AddToDateTable(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")), Dataset.Tables(1).Rows(0).Item("MinDeliveryDt"), Dataset.Tables(1).Rows(0).Item("MaxDeliveryDt"), 1, 26)
                AddToDateTable(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")), Dataset.Tables(1).Rows(0).Item("MinConfirmDelDt"), Dataset.Tables(1).Rows(0).Item("MaxConfirmDelDt"), 1, 23)
                AddToDateTable(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")), Dataset.Tables(1).Rows(0).Item("MinShipTargetDt"), Dataset.Tables(1).Rows(0).Item("MaxShipTargetDt"), 1, 23)
                AddToDateTable(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")), Dataset.Tables(1).Rows(0).Item("MinETD"), Dataset.Tables(1).Rows(0).Item("MaxETD"), 1, 22)
                AddToDateTable(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")), Dataset.Tables(1).Rows(0).Item("MinExFactoryDt"), Dataset.Tables(1).Rows(0).Item("MaxExFactoryDt"), 1, 24)
                AddToDateTable("Extn. Delivery", Dataset.Tables(1).Rows(0).Item("MinExtendedDt"), Dataset.Tables(1).Rows(0).Item("MaxExtendedDt"), 1, 25)
                AddToDateTable("TnA End Date", Dataset.Tables(1).Rows(0).Item("MinTnAEndDt"), Dataset.Tables(1).Rows(0).Item("MaxTnAEndDt"), 1, 21)

                ' Set Default Dates
                If Trim(strStartDate) = "" Then
                    dr = dtStartDate.Select("DateType=0", "DateSr")
                    If dr.Length > 0 Then
                        strStartDate = CommonFxn.DateCheck.DateToString(dr(0).Item("WorkingDate"))
                    End If
                End If
                If Trim(strEndDate) = "" Then
                    dr = dtStartDate.Select("DateType=1", "DateSr")
                    If dr.Length > 0 Then
                        strEndDate = CommonFxn.DateCheck.DateToString(dr(0).Item("WorkingDate"))
                    End If
                End If
            End If
            '----------------------------------------------------------------------------

            ' ===========================================================================================================

            Return True
        End Function

        Private Sub AddToDateTable(ByVal strDateName As String, ByVal dtVal1 As Object, ByVal dtVal2 As Object, ByVal intDateType As Int16, ByVal intDateSr As Int16)
            Dim strHoliday As String
            Dim dtVal As Object
            Dim Ndr As DataRow

            If Not IsDBNull(dtVal1) Then
                dtVal = dtVal1
                strHoliday = FrontObject.IsHoliday(dtVal1)
                If Trim(strHoliday) <> "" And Not blnCanPlanOnHoliday Then dtVal = FrontObject.GetWorkingDay(dtVal1, IIf(intDateType = 1, -1, 1))

                Ndr = dtStartDate.NewRow()
                Ndr("DateType") = intDateType
                Ndr("DateSr") = intDateSr
                Ndr("DateName") = strDateName
                Ndr("DateValue") = dtVal1
                Ndr("IsHoliday") = strHoliday
                Ndr("WorkingDate") = dtVal
                dtStartDate.Rows.Add(Ndr)
            End If

            If IsDBNull(dtVal2) Then Exit Sub
            If Not IsDBNull(dtVal2) And DateDiff(DateInterval.Day, dtVal1, dtVal2) = 0 Then Exit Sub

            dtVal = dtVal2
            strHoliday = FrontObject.IsHoliday(dtVal2)
            If Trim(strHoliday) <> "" And Not blnCanPlanOnHoliday Then dtVal = FrontObject.GetWorkingDay(dtVal2, IIf(intDateType = 1, -1, 1))

            Ndr = dtStartDate.NewRow()
            Ndr("DateType") = intDateType
            Ndr("DateSr") = intDateSr
            Ndr("DateName") = IIf(IsDBNull(dtVal1), strDateName, " Or ")
            Ndr("DateValue") = dtVal2
            Ndr("IsHoliday") = strHoliday
            Ndr("WorkingDate") = dtVal
            dtStartDate.Rows.Add(Ndr)
        End Sub

        Private Function BuildScript_GenerateTnA() As String
            Dim strSomeScript As String
            strSomeScript = ""

            ' ---- Validate and Return ---------------------------------
            ' ----------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " 55 - Generate TnA in Bulk "
        Public Sub DisplayGenerateTnABulk()
            Dim strDateTypeSelection, arrParamInfo() As String

            ' ---- Load Details ---------------------------------------------------------
            strCaptionConfigPrefix = "76~" & IIf(Trim(strOptionID).StartsWith("302"), "31", "21") & "~"
            arrParamInfo = Split(strParamInfo, "!~|")
            If arrParamInfo.Length < 2 Then ReDim Preserve arrParamInfo(1)
            strStartDate = arrParamInfo(0) : strEndDate = arrParamInfo(1)

            strDateTypeSelection = Trim(CommonFxn.User.UserPreferences.Item("POTnADates"))
            If Trim(strDateTypeSelection) = "" Then strDateTypeSelection = "1~4"

            arrParamInfo = Split(strDateTypeSelection, "~")
            If arrParamInfo.Length < 2 Then ReDim Preserve arrParamInfo(1)
            ' ---------------------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='2' border='0' width='100%' align='center'>")
            Response.Write("<tr><td colspan='5' class='GroupBorderLeft GroupBorderRight GroupBorderTop GroupBorderBottom silver questext2 Bold XXSmall'>")
            Response.Write("&nbsp;Please Specify the Dates to use as TnA Period&nbsp;</td></tr>")

            ' -- Column Heading ---------------------------------------------------------
            Response.Write("<tr class='silver questext2 Bold'>")
            Response.Write("<td width='3%' class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='40%' align=center valign=middle>&nbsp;Start Date&nbsp;</td>")
            Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='40%' align=center valign=middle>&nbsp;End Date&nbsp;</td>")
            Response.Write("<td width='3%' class='GroupBorderRight'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -- Display Body -----------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='3%' class='GroupBorderLeft'>&nbsp;</td>")

            ' Start Date
            Response.Write("<td width='40%' align=center valign=Top>")
            Response.Write("<table cellSpacing='0' cellpadding='2' width='100%' border='0'>")
            Display55_DateList("PO Entry Date", 0, 0, Val(arrParamInfo(0)))
            Display55_DateList("Receipt Date", 0, 1, Val(arrParamInfo(0)))
            Display55_DateList("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date", 0, 2, Val(arrParamInfo(0)))
            Display55_DateList("System Date", 0, 3, Val(arrParamInfo(0)))
            'Display55_DateList("TnA Start Date", 0, 11, Val(arrParamInfo(0)))
            Response.Write("</table>")
            Response.Write("</td>")

            ' End Date
            Response.Write("<td width='4%' class='GroupBorderLeft'>&nbsp;</td>")
            Response.Write("<td width='40%' align=center valign=Top>")
            Response.Write("<table cellSpacing='0' cellpadding='2' width='100%' border='0'>")
            Display55_DateList(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")), 1, 0, Val(arrParamInfo(1)))
            Display55_DateList(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")), 1, 1, Val(arrParamInfo(1)))
            Display55_DateList(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")), 1, 2, Val(arrParamInfo(1)))
            Display55_DateList(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")), 1, 3, Val(arrParamInfo(1)))
            Display55_DateList(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")), 1, 4, Val(arrParamInfo(1)))
            'Display55_DateList("Extn. Delivery", 1, 25)
            'Display55_DateList("TnA End Date", 1, 21)
            Response.Write("</table>")
            Response.Write("</td>")

            Response.Write("<td width='3%' class='GroupBorderRight'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -- Display Body -----------------------------------------------------------
            Response.Write("<tr><td nowrap colspan='5' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")

            ' -- Submit buttons ---------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='5' align='center' class=''>")
            Response.Write("<input type='button' name='btnOkay' id='btnOkay' value='" & IIf(Val(strEntryMode) = 56, "Select", "Generate") & "' onclick='javascript:Save_GenerateTnABulk()' class='InputButtonBorder XXSmall' style='height:22px; width: 72px' />&nbsp;")
            Response.Write("<input type='button' name='btnCancel' id='btnCancel' value='Cancel' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputButtonBorder XXSmall' style='height:22px; width: 72px' />")
            Response.Write("<input type='hidden' name='hdDt0' id='hdDt0' value='" & Val(arrParamInfo(0)) & "' />")
            Response.Write("<input type='hidden' name='hdDt1' id='hdDt1' value='" & Val(arrParamInfo(1)) & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
        Private Sub Display55_DateList(ByVal strDateName As String, ByVal intDateType As Int16, ByVal intDateSr As Int16, ByVal intSelected As Int16)
            Response.Write("<tr>")
            Response.Write("<td nowrap width='20%' align='left' valign=middle class='questext2'>&nbsp;</td>")
            Response.Write("<td nowrap width='20%' align='left' valign=middle class='questext2'>")
            Response.Write("<input type='radio' name='rdDt" & intDateType & "' id='rdDt" & intDateType & "' value='" & intDateSr & "' " _
                            & " " & IIf(intDateSr < 1 Or intSelected = intDateSr, " checked ", "") & " " _
                            & " onclick='SetRadioValueX(this.value, document.Form1.hdDt" & intDateType & ")' />")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabel(document.Form1.rdDt" & intDateType & "[" & intDateSr & "], document.Form1.hdDt" & intDateType & ")'>" & Trim(strDateName) & "</a>")
            Response.Write("</td>")
            Response.Write("<td width='40%' nowrap align=Left valign=middle class='questext2'>&nbsp;</td>")
            Response.Write("</tr>")
        End Sub
        Private Function BuildScript_GenerateTnABulk() As String
            Dim strSomeScript As String
            strSomeScript = ""

            ' ---- Validate and Return ---------------------------------
            strSomeScript &= "function Save_GenerateTnABulk() {" & vbNewLine
            strSomeScript &= " var sSelectedValue = GetValueByID('hdDt0')+'~'+GetValueByID('hdDt1');" & vbNewLine
            strSomeScript &= " ReturnValue(sSelectedValue);" & vbNewLine
            strSomeScript &= "} " & vbNewLine
            ' ----------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " 52 - Revise TnA "
        Public Sub DisplayReviseTnA()
            strEndDate = Trim(Split(strParamInfo, "!~|")(0))

            Response.Write("<table cellspacing='0' cellpadding='4' border='0' width='100%' align='center'>")
            Response.Write("<tr><td nowrap colspan='2' class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold XXSmall'>")
            Response.Write("&nbsp;Please Specify Revised TnA End Date&nbsp;</td></tr>")

            ' -- Revised TnA End Date ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='2' align='center' class='BorderLeftSilver BorderBottomSilver BorderTopSilver BorderRightSilver'>")

            Response.Write(FrontObject.GetC1DateTextHTML("txtRevisedTnAEndDt", "hdRevisedTnAEndDt", strEndDate, , , True))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -- Submit buttons ---------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='2' align='center' class=''>")
            Response.Write("<input type='button' name='btnOkay' id='btnOkay' value='Revise' onclick='javascript:Save_ReviseTnA()' class='InputButtonBorder XXSmall' style='height:22px; width: 60px' />&nbsp;")
            Response.Write("<input type='button' name='btnCancel' id='btnCancel' value='Cancel' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputButtonBorder XXSmall' style='height:22px; width: 60px' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
        Private Function BuildScript_ReviseTnA() As String
            Dim strSomeScript As String
            strSomeScript = ""

            ' ---- Validate and Return ---------------------------------
            strSomeScript &= "function Save_ReviseTnA() {" & vbNewLine
            strSomeScript &= " var sSelectedValue = GetValueByID('txtRevisedTnAEndDt');" & vbNewLine
            strSomeScript &= " if(IsBlank(sSelectedValue)) " & vbNewLine
            strSomeScript &= " { alert('Please specify Revised TnA End Date.'); SetAttributeByID('txtRevisedTnAEndDt','','focus',''); return; } " & vbNewLine

            strSomeScript &= " ReturnValue(sSelectedValue);" & vbNewLine
            strSomeScript &= "} " & vbNewLine
            ' ----------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " 71 - Voyage Details "
        Public Sub DisplayVoyage()
            Dim intLoop As Integer
            Dim strQry, strValue, arrParamInfo() As String
            Dim ds0 As DataSet

            ' ---- Load Details ---------------------------------------------------------
            arrParamInfo = Split(strParamInfo, "!~|")
            If arrParamInfo.Length < 6 Then ReDim Preserve arrParamInfo(5)

            strQry = " Select pGenRowID, MainDescr, 1 as recType " & _
                " From GenMst Where GenID = '175' And recEnable = 1 " & _
                "             UNION           " & _
                " Select '' As pGenRowID, '[not selected]' As MainDescr, 0 as recType " & _
                " Order By recType, MainDescr "
            ds0 = CommonFxn.GetData(strQry)
            ' ---------------------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='4' border='0' width='100%' align='center'>")
            Response.Write("<tr><td nowrap colspan='2' class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold XXSmall'>&nbsp;Please Specify Voyage details&nbsp;</td></tr>")

            ' -- Ship Via Combo ---------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTopSilver questext2 XXSmall'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "175" & Chr(34) & ")'>Ship Via</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='90%' class='BorderLeft BorderTopSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<select name='cboShipvia' id='cboShipvia' style='width:100%'>")
            For intLoop = 0 To ds0.Tables(0).Rows.Count - 1
                Response.Write("<option " & IIf(ds0.Tables(0).Rows(intLoop).Item("pGenRowID") = Trim(arrParamInfo(0)), " selected ", " ") & " value='" & ds0.Tables(0).Rows(intLoop).Item("pGenRowID") & "'>" & ds0.Tables(0).Rows(intLoop).Item("MainDescr") & "</option>")
            Next
            Response.Write("</select>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -- Port of Loading via Help -----------------------------------------------
            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                & " " & IIf(intMode <> 0, "true", "false") & ", " & Chr(34) & "img_HelpIcon_71_0" & Chr(34) & ", " & Chr(34) & "img_UndoIcon_71_0" & Chr(34) & ", ##SHOW##)"
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTop questext2 XXSmall'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "177" & Chr(34) & ")'>Port of Loading</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='90%' class='BorderLeft BorderTop BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input type='text' value='" & Replace(Trim(arrParamInfo(1)), "'", "&#039;") & "' name='txtPortofLoading' id='txtPortofLoading' readonly class='InputNoBorder questext2' style='width:86%' />")
            Response.Write("<input type='hidden' value='" & arrParamInfo(2) & "' name='hdPortofLoadingID' id='hdPortofLoadingID' />")
            If intMode <> 0 Then
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif"
                Response.Write("<img id='img_HelpIcon_71_0' src='" & strValue & "' style='cursor: pointer; visibility: hidden' alt='Select Port of Loading...' onclick='OpenHelp(" & Chr(34) & "240" & Chr(34) & "," & Chr(34) & "txtPortofLoading" & Chr(34) & ", " & Chr(34) & "hdPortofLoadingID" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -- Port of Discharge via Help ---------------------------------------------
            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                & " " & IIf(intMode <> 0, "true", "false") & ", " & Chr(34) & "img_HelpIcon_71_1" & Chr(34) & ", " & Chr(34) & "img_UndoIcon_71_1" & Chr(34) & ", ##SHOW##)"
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTop XXSmall questext2'>")
            Response.Write("&nbsp;<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "177" & Chr(34) & ")'>Port of Discharge</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='90%' class='BorderLeft BorderTop BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input type='text' value='" & Replace(Trim(arrParamInfo(3)), "'", "&#039;") & "' name='txtPortofDischarge' id='txtPortofDischarge' readonly onfocus='CallDischarge()' class='InputNoBorder questext2' style='width:86%'/>")
            Response.Write("<input type='hidden' value='" & arrParamInfo(4) & "' name='hdPortofDischargeID' id='hdPortofDischargeID' />")
            If intMode <> 0 Then
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif"
                Response.Write("<img id='img_HelpIcon_71_1' src='" & strValue & "' style='cursor: pointer; visibility: hidden' alt='Select Port of Loading...' onclick='OpenHelp(" & Chr(34) & "240" & Chr(34) & "," & Chr(34) & "txtPortofDischarge" & Chr(34) & ", " & Chr(34) & "hdPortofDischargeID" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -- Final Destination ------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTop questext2 XXSmall'>")
            Response.Write("&nbsp;Destination&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='90%' class='BorderLeft BorderTop BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txtDestination' name='txtDestination' type='text' maxLength='100' value='" & Replace(Trim(arrParamInfo(5)), "'", "&#039;") & "' " & IIf(intMode > 0, " ", " readonly ") & " class='InputNoBorder questext2' style='width:90%' TabIndex='39'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -- Submit buttons ---------------------------------------------------------
            ' Response.Write("<tr><td nowrap colspan='2' class=' FourPX'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='2' align='center' class='BorderTopSilver'>")
            Response.Write("<input type='button' name='btnOkay' id='btnOkay' value='Update' onclick='javascript:Save_Voyage()' class='InputButtonBorder XXSmall' style='height:22px; width: 60px' />&nbsp;")
            Response.Write("<input type='button' name='btnCancel' id='btnCancel' value='Cancel' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputButtonBorder XXSmall' style='height:22px; width: 60px' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
        Private Function BuildScript_Voyage() As String
            Dim strSomeScript As String
            strSomeScript = ""

            ' ---- Copy Destination ------------------------------------
            strSomeScript &= "function CallDischarge() {" & vbNewLine
            strSomeScript &= " var sVal = GetValueByID('txtDestination');" & vbNewLine
            strSomeScript &= " if(!IsBlank(sVal)) return;" & vbNewLine
            strSomeScript &= " sVal = GetValueByID('txtPortofDischarge');" & vbNewLine
            strSomeScript &= " SetValueByID('txtDestination', '', sVal);" & vbNewLine
            strSomeScript &= "} " & vbNewLine
            ' ----------------------------------------------------------

            ' ---- Validate and Return ---------------------------------
            strSomeScript &= "function Save_Voyage() {" & vbNewLine
            strSomeScript &= " var jRtnVal = '', jFldSep='!~|';" & vbNewLine
            strSomeScript &= " jRtnVal = GetValueByID('cboShipvia') " _
                & " + jFldSep + GetValueByID('txtPortofLoading') " _
                & " + jFldSep + GetValueByID('hdPortofLoadingID') " _
                & " + jFldSep + GetValueByID('txtPortofDischarge') " _
                & " + jFldSep + GetValueByID('hdPortofDischargeID') " _
                & " + jFldSep + GetValueByID('txtDestination');" & vbNewLine
            strSomeScript &= " ReturnValue(jRtnVal);" & vbNewLine
            strSomeScript &= "} " & vbNewLine
            ' ----------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " 92 - Extend Delivery "
        Public Sub DisplayExtendDelivery()
            Response.Write("<table cellspacing='0' cellpadding='2' border='0' width='100%' align='center'>")
            Response.Write("<tr><td nowrap colspan='2' class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold XXSmall'>&nbsp;Please Specify Reason for Extension&nbsp;</td></tr>")

            ' -- Extention Remarks ------------------------------------------------------
            Response.Write("<tr><td nowrap colspan='2' class='BorderLeftSilver BorderBottomSilver BorderTopSilver BorderRightSilver questext2 Bold XXSmall'>")
            Response.Write("<textarea id='txtExtnRemarks' name='txtExtnRemarks' TabIndex='3' rows='8' class='inputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)'></textarea>")
            Response.Write("</td></tr>")
            ' ---------------------------------------------------------------------------

            ' -- Submit buttons ---------------------------------------------------------
            Response.Write("<tr><td nowrap colspan='2' class='FourPX'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='2' align='center' class=''>")
            Response.Write("<input type='button' name='btnOkay' id='btnOkay' value='Extend' onclick='javascript:Save_ExtendDelivery()' class='InputButtonBorder XXSmall' style='height:22px; width: 60px' />&nbsp;")
            Response.Write("<input type='button' name='btnCancel' id='btnCancel' value='Cancel' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputButtonBorder XXSmall' style='height:22px; width: 60px' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
        Private Function BuildScript_ExtendDelivery() As String
            Dim strSomeScript As String
            strSomeScript = ""

            ' ---- Validate and Return ---------------------------------
            strSomeScript &= "function Save_ExtendDelivery() {" & vbNewLine
            strSomeScript &= " var sSelectedValue = GetValueByID('txtExtnRemarks');" & vbNewLine
            strSomeScript &= " if(IsBlank(sSelectedValue)) " & vbNewLine
            strSomeScript &= " { alert('Please specify the reason for extensions.'); SetAttributeByID('txtExtnRemarks','','focus',''); return; } " & vbNewLine

            strSomeScript &= " ReturnValue(sSelectedValue);" & vbNewLine
            strSomeScript &= "} " & vbNewLine
            ' ----------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " 60 - Add New Activity "
        Public Sub DisplayAddNewActivity()
            Dim iActType, iLoop As Integer
            Dim sActID, sActDs, strDateTypes, arrParamInfo(), sResposibility As String
            Dim ds0 As DataSet
            Dim IsSubmission As Boolean

            strCaptionConfigPrefix = "76~" & IIf(Trim(strOptionID).StartsWith("302"), "31", "21") & "~"
            ' ---- Load Details ---------------------------------------------------------
            arrParamInfo = Split(strParamInfo, "|")
            If arrParamInfo.Length < 6 Then ReDim Preserve arrParamInfo(5)
            sActID = Trim(arrParamInfo(0))
            If sActID = "" Then
                Response.Write("Does not find activity information.")
                Exit Sub
            End If
            iActType = Val(arrParamInfo(2))

            strDateTypes = " SELECT MainDescr As ActivityDescr, ISNULL(chrVal1,'') As Resposibility " & _
               " From GenMst " & _
               " Where pGenRowID='" & sActID & "' "
            ds0 = CommonFxn.GetData(strDateTypes)
            If IsNothing(ds0) OrElse ds0.Tables.Count < 1 OrElse ds0.Tables(0).Rows.Count < 1 Then
                Response.Write("Count not load Information.Please try again.")
                Exit Sub
            End If
            sActDs = Trim(ds0.Tables(0).Rows(0).Item("ActivityDescr"))
            sResposibility = Trim(ds0.Tables(0).Rows(0).Item("Resposibility"))

            strDateTypes = " SELECT sys.SubID As RoleID, ISNULL(ur.SubDescr,sys.SubDescr) As RoleDs " & _
                " From SysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " Where sys.GenID='35' And sys.MainID='00' And ISNULL(ur.numVal1,sys.numVal1)=1 And ISNULL(ur.numVal2,sys.numVal2)=1 " & _
                " Order by sys.AddOnInfo, sys.SubID "
            ds0 = CommonFxn.GetData(strDateTypes)
            ' ---------------------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='4' border='0' width='100%' align='center'>")
            Response.Write("<tr><td nowrap colspan='5' class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold XXSmall'>&nbsp;Please Specify details for " & sActDs & "&nbsp;</td></tr>")

            ' -- Build Team Combo - Responsibilities ------------------------------------
            If Not IsNothing(ds0) AndAlso Not IsNothing(ds0.Tables(0)) AndAlso ds0.Tables(0).Rows.Count > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("&nbsp;Responsibility&nbsp;")
                Response.Write("</td>")
                Response.Write("<td colspan='4' nowrap align='center' valign='middle' width='90%' class='BorderRightSilver BorderTop questext2 XXSmall'>")
                Response.Write("<select id='cboResponsibility' name='cboResponsibility' class='InputNoBorder questext2 XXSmall' style='width:100%' " & IIf(ds0.Tables(0).Rows.Count < 1, "disabled", "") & " >")
                For iLoop = 0 To ds0.Tables(0).Rows.Count - 1
                    Response.Write("<option value='" & Trim(ds0.Tables(0).Rows(iLoop).Item("RoleID")) & "' " & IIf(sResposibility = Trim(ds0.Tables(0).Rows(iLoop).Item("RoleID")), "selected", "") & " >" & Trim(ds0.Tables(0).Rows(iLoop).Item("RoleDs")) & "</option>")
                Next
                Response.Write("</select>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            '----------------------------------------------------------------------------

            strDateTypes = "Fix Date~1|PO Entry Date~2|Receipt Date~3|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date~4|System Date~5" & _
                "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "~12" & _
                "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "~13" & _
                "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "~14" & _
                "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "~15" & _
                "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "~16"


            IsSubmission = (iActType = 2 OrElse iActType = 3)

            ' -- Build Target Dates -----------------------------------------------------
            Response.Write("<tr id='trTarget' name ='trTarget'>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderRight BorderTop questext2 XXSmall'>&nbsp;" & IIf(IsSubmission, "Approval ", "") & "Target Date&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='87%' class='BorderTop BorderRight questext2 XXSmall'>")
            Response.Write(FrontObject.BuildHTMLCombo(strDateTypes, "cboTarget", "", "javascript:AddActivityComboChange(" & Chr(34) & "Target" & Chr(34) & ");", 0, , "140px"))
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRight questext2 XXSmall'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtTargetDt", "hdTargetDt", ""))
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRight questext2 XXSmall'>")
            Response.Write(FrontObject.BuildHTMLRadioList("+~0|-~1", "TargetDaysType", "0"))
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtTargetDays' name='txtTargetDays' value='' onblur='javascript:checkIntegerV5(this,0);' class='InputNoBorder questext2' style='width:60px' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            '----------------------------------------------------------------------------

            ' -- Build Start Target Date ------------------------------------------------
            If IsSubmission Then
                Response.Write("<tr id='trStartTarget' name='trStartTarget'>")
                Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderRight BorderTop questext2 XXSmall'>&nbsp;Submission Target Date&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='87%' class='BorderTop BorderRight questext2 XXSmall'>")
                Response.Write(FrontObject.BuildHTMLCombo(strDateTypes & "|Approval Target Date~20", "cboStartTarget", "", "javascript:AddActivityComboChange(" & Chr(34) & "StartTarget" & Chr(34) & ");", 0, , "140px"))
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRight questext2 XXSmall'>")
                Response.Write(FrontObject.GetC1DateTextHTML("txtStartTargetDt", "hdStartTargetDt", ""))
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRight questext2 XXSmall'>")
                Response.Write(FrontObject.BuildHTMLRadioList("+~0|-~1", "StartTargetDaysType", "0"))
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtStartTargetDays' name='txtStartTargetDays' value='' onblur='javascript:checkIntegerV5(this,0);' class='InputNoBorder questext2' style='width:60px' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            '----------------------------------------------------------------------------

            '' -- Build Approval Date ----------------------------------------------------
            'Response.Write("<tr id='trApproval' name='trApproval'>")
            'Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderRight BorderTop questext2 XXSmall'>&nbsp;" & IIf(IsSubmission, "Approval ", "") & "Actual Date&nbsp;</td>")
            'Response.Write("<td nowrap align='left' valign='middle' width='87%' class='BorderTop BorderRight questext2 XXSmall'>")
            'Response.Write(FrontObject.BuildHTMLCombo(strDateTypes, "cboApproval", "", "javascript:AddActivityComboChange(" & Chr(34) & "Approval" & Chr(34) & ");", 0, , "140px"))
            'Response.Write("</td>")
            'Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRight questext2 XXSmall'>")
            'Response.Write(FrontObject.GetC1DateTextHTML("txtApprovalDt", "hdApprovalDt", ""))
            'Response.Write("</td>")
            'Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRight questext2 XXSmall'>")
            'Response.Write(FrontObject.BuildHTMLRadioList("+~0|-~1", "ApprovalDaysType", "0"))
            'Response.Write("</td>")
            'Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRightSilver questext2 XXSmall'>")
            'Response.Write("<input type='text' id='txtApprovalDays' name='txtApprovalDays' value='' onblur='javascript:checkIntegerV5(this,0);' class='InputNoBorder questext2' style='width:60px' />")
            'Response.Write("</td>")
            'Response.Write("</tr>")
            ''----------------------------------------------------------------------------

            '' -- Build Start Approval Date ----------------------------------------------
            'If IsSubmission Then
            '    Response.Write("<tr id='trStartApproval' name='trStartApproval'>")
            '    Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderRight BorderTop questext2 XXSmall'>&nbsp;Submission Actual Date&nbsp;</td>")
            '    Response.Write("<td nowrap align='left' valign='middle' width='87%' class='BorderTop BorderRight questext2 XXSmall'>")
            '    Response.Write(FrontObject.BuildHTMLCombo(strDateTypes, "cboStartApproval", "", "javascript:AddActivityComboChange(" & Chr(34) & "StartApproval" & Chr(34) & ");", 0, , "140px"))
            '    Response.Write("</td>")
            '    Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRight questext2 XXSmall'>")
            '    Response.Write(FrontObject.GetC1DateTextHTML("txtStartApprovalDt", "hdStartApprovalDt", ""))
            '    Response.Write("</td>")
            '    Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRight questext2 XXSmall'>")
            '    Response.Write(FrontObject.BuildHTMLRadioList("+~0|-~1", "StartApprovalDaysType", "0"))
            '    Response.Write("</td>")
            '    Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderTop BorderRightSilver questext2 XXSmall'>")
            '    Response.Write("<input type='text' id='txtStartApprovalDays' name='txtStartApprovalDays' value='' onblur='javascript:checkIntegerV5(this,0);' class='InputNoBorder questext2' style='width:60px' />")
            '    Response.Write("</td>")
            '    Response.Write("</tr>")
            'End If
            ''----------------------------------------------------------------------------

            ' -- Submit buttons ---------------------------------------------------------
            Response.Write("<tr><td nowrap colspan='5' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='5' align='center' >")
            Response.Write("<input type='button' name='btnOkay' id='btnOkay' value='Add Activity' onclick='javascript:SaveActivityDetails()' class='InputButtonBorder XXSmall' style='height:22px; width: 80px' />&nbsp;")
            Response.Write("<input type='button' name='btnCancel' id='btnCancel' value='Cancel' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputButtonBorder XXSmall' style='height:22px; width: 80px' />")
            Response.Write("<input type='hidden' name='hdActivityID' id='hdActivityID' value='" & sActID & "' />")
            Response.Write("<input type='hidden' name='hdActivityType' id='hdActivityType' value='" & iActType & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            '----------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub

        Private Function BuildScript_AddNewActivity() As String
            Dim strSomeScript As String
            strSomeScript = ""

            ' ---- Change Combo Value ----------------------------------
            strSomeScript &= " function AddActivityComboChange(sDt){ " & vbNewLine
            strSomeScript &= "  var iVal, sRbl; " & vbNewLine
            strSomeScript &= "  iVal = getInteger(GetValueByID('cbo' + sDt,'vcbo')); " & vbNewLine
            strSomeScript &= "  if(iVal < 1)  return; " & vbNewLine
            strSomeScript &= "  sRbl = ((iVal < 3) ||(iVal > 19));" & vbNewLine

            strSomeScript &= "  SetRadioLabelByID('rd' + sDt + 'DaysType', 'hd'+ sDt + 'DaysType', ((iVal < 6)? 0 : 1));" & vbNewLine
            strSomeScript &= "  SetAttributeByID('rd' + sDt + 'DaysType_0', '', 'disabled', sRbl);" & vbNewLine
            strSomeScript &= "  SetAttributeByID('rd' + sDt + 'DaysType_1', '', 'disabled', sRbl);" & vbNewLine
            strSomeScript &= "  SetAttributeByID('anc' + sDt + 'DaysType_0', '', 'disabled', sRbl);" & vbNewLine
            strSomeScript &= "  SetAttributeByID('anc' + sDt + 'DaysType_1', '', 'disabled', sRbl);" & vbNewLine
            ' strSomeScript &= "  SetAttributeByID('tbl' + sDt + 'DaysType', '', 'disabled', sRbl);" & vbNewLine
            strSomeScript &= "  SetAttributeByID('txt' + sDt + 'Days', '', 'disabled', (iVal == 1));" & vbNewLine

            strSomeScript &= "  if(iVal > 1){ " & vbNewLine
            strSomeScript &= "      SetValueByID('txt' + sDt + 'Dt', '', '');" & vbNewLine
            strSomeScript &= "      SetValueByID('hd' + sDt + 'Dt', '', '');" & vbNewLine
            strSomeScript &= "  }" & vbNewLine
            strSomeScript &= "  SetAttributeByID('txt' + sDt + 'Dt', '', 'disabled', (iVal > 1));" & vbNewLine
            strSomeScript &= "  SetAttributeByID('img_txt' + sDt + 'Dt', '', 'disabled', (iVal > 1));" & vbNewLine
            strSomeScript &= "  SetAttributeByID('img_txt' + sDt + 'Dt', '', 'src', '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "' + ((iVal > 1)? '/sysImages/blank.gif' : '/images/CalendarIcon.gif'));" & vbNewLine
            strSomeScript &= "} " & vbNewLine
            ' ----------------------------------------------------------

            ' ---- Validate and Return ---------------------------------
            strSomeScript &= " function SaveActivityDetails() { " & vbNewLine
            strSomeScript &= "    var iActID, iActType, sRtnVal = '', sFldSep='!~|'; " & vbNewLine
            strSomeScript &= "    iActID = GetValueByID('hdActivityID'); " & vbNewLine
            strSomeScript &= "    iActType = getNumeric(GetValueByID('hdActivityType')); " & vbNewLine

            strSomeScript &= "    if(IsBlank(iActID)) return false;" & vbNewLine
            strSomeScript &= "    if((iActType == 2 || iActType == 3) && (getInteger(GetValueByID('cboStartTarget', 'vcbo')) == 1) && IsBlank(GetValueByID('txtStartTargetDt'))) { " & vbNewLine
            strSomeScript &= "      alert('Please specify the Activity Target Date');" & vbNewLine
            strSomeScript &= "      SetAttributeByID('txtStartTargetDt','','focus','');" & vbNewLine
            strSomeScript &= "      return false;" & vbNewLine
            strSomeScript &= "    } " & vbNewLine

            strSomeScript &= "    if((getInteger(GetValueByID('cboTarget', 'vcbo')) == 1) && IsBlank(GetValueByID('txtTargetDt'))) { " & vbNewLine
            strSomeScript &= "      alert('Please specify the Activity Target Date'); " & vbNewLine
            strSomeScript &= "      SetAttributeByID('txtTargetDt','','focus',''); " & vbNewLine
            strSomeScript &= "      return false; " & vbNewLine
            strSomeScript &= "    } " & vbNewLine

            strSomeScript &= "    sRtnVal = iActID + sFldSep + iActType" & vbNewLine
            strSomeScript &= "          + sFldSep + GetValueByID('cboResponsibility', 'vcbo') " & vbNewLine
            strSomeScript &= "          + sFldSep + sFldSep; " & vbNewLine

            strSomeScript &= "    sRtnVal += sFldSep + getInteger(GetValueByID('cboTarget', 'vcbo'))" & vbNewLine
            strSomeScript &= "          + sFldSep + GetValueByID('txtTargetDt', '')" & vbNewLine
            strSomeScript &= "          + sFldSep + GetValueByID('hdTargetDaysType', '')" & vbNewLine
            strSomeScript &= "          + sFldSep + getInteger(GetValueByID('txtTargetDays', '')) " & vbNewLine
            strSomeScript &= "          + sFldSep;" & vbNewLine

            strSomeScript &= "    sRtnVal += sFldSep + getInteger(GetValueByID('cboApproval', 'vcbo'))" & vbNewLine
            strSomeScript &= "          + sFldSep + GetValueByID('txtApprovalDt', '')" & vbNewLine
            strSomeScript &= "          + sFldSep + GetValueByID('hdApprovalDaysType', '')" & vbNewLine
            strSomeScript &= "          + sFldSep + getInteger(GetValueByID('txtApprovalDays', '')) " & vbNewLine
            strSomeScript &= "          + sFldSep;" & vbNewLine

            strSomeScript &= "    sRtnVal += sFldSep + getInteger(GetValueByID('cboStartTarget', 'vcbo'))" & vbNewLine
            strSomeScript &= "          + sFldSep + GetValueByID('txtStartTargetDt', '')" & vbNewLine
            strSomeScript &= "          + sFldSep + GetValueByID('hdStartTargetDaysType', '')" & vbNewLine
            strSomeScript &= "          + sFldSep + getInteger(GetValueByID('txtStartTargetDays', '')) " & vbNewLine
            strSomeScript &= "          + sFldSep;" & vbNewLine

            strSomeScript &= "    sRtnVal += sFldSep + getInteger(GetValueByID('cboStartApproval', 'vcbo'))" & vbNewLine
            strSomeScript &= "          + sFldSep + GetValueByID('txtStartApprovalDt', '')" & vbNewLine
            strSomeScript &= "          + sFldSep + GetValueByID('hdStartApprovalDaysType', '')" & vbNewLine
            strSomeScript &= "          + sFldSep + getInteger(GetValueByID('txtStartApprovalDays', '')) " & vbNewLine
            strSomeScript &= "          + sFldSep;" & vbNewLine

            strSomeScript &= "    ReturnValue(sRtnVal);" & vbNewLine
            strSomeScript &= " } " & vbNewLine

            strSomeScript &= " AddActivityComboChange('Target'); " & vbNewLine
            strSomeScript &= " AddActivityComboChange('Approval'); " & vbNewLine
            strSomeScript &= " AddActivityComboChange('StartTarget'); " & vbNewLine
            strSomeScript &= " AddActivityComboChange('StartApproval'); " & vbNewLine
            ' ----------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- Build Script ---------------------------------------------------
            sbScript.Append(BuildScript())
            '' ----------------------------------------------------------------------

            ' ---- Validate and Return ---------------------------------
            sbScript.Append("function ReturnValue(sVal) {" & vbNewLine)
            If Trim(sC1Win) <> "" Then
                If Trim(sReturnField) <> "" Then sbScript.Append("SetParentWindowValueByID('" & Trim(sReturnField) & "','',sVal);" & vbNewLine)
                If Trim(sPostActionButton) <> "" Then sbScript.Append(" SetParentWindowAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            Else
                If Trim(sReturnField) <> "" Then sbScript.Append("SetParentValueByID('" & Trim(sReturnField) & "','',sVal);" & vbNewLine)
                If Trim(sPostActionButton) <> "" Then sbScript.Append("SetParentAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            End If
            sbScript.Append("  jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------

            '' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {")
            If strEntryMode = "50" Then sbScript.Append(" SetNewActivityFrom();")
            sbScript.Append("}")
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
