Namespace BuyerEaseBH

    Partial Class TnATranx
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtContextInfo, dtStartDate As New DataTable

        Public strOptionID, strPOItemRowID, strPOTypeID, strPOTypeDescr, strCaptionConfigPrefix, strContextString, strStartDate, strEndDate, strImageFileName, strValue As String
        Public intMode, intTnAStatus, intDtFormat, intParentID As Integer
        Public blnShowCompany, blnShowCustomer, blnShowVendor, IsPOApprovalEnabled, blnCanPlanOnHoliday, blnShowImage As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(TnATranx))

            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strPOItemRowID = Trim(Request("POItemRowID"))
            intParentID = Val(Request("ParentID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0

            If Not VerifyTnA() Then Response.Redirect(CommonFxn.GErrorPage)
            If intTnAStatus = 0 Then Response.Redirect(TnAEntryURL())
            ErrorCode2Msg("")

            Me.Title = "Activity Calendar" & IIf(Trim(strContextString) = "", "", " - " & Trim(strContextString))
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function

        Private Function VerifyTnA() As Boolean
            Dim strSql As String
            If CommonFxn.User.ContactType > 0 Then Return False

            strSql = "Select 0 As DateType, Space(40) as DateName, Space(10) as DateValue, " & _
                " Space(50) as IsHoliday, Space(10) as WorkingDate Where 1=2"

            ' Get Product Type & Buyer ID
            strSql &= "         " & Chr(253) & "            " & _
                " Select POHdr.POType, POHdr.pRowID As POID,  " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo,  " & _
                " POHdr.BuyerPODt, POHdr.IIPONo, " & _
                " POHdr.ReciptDate, POHdr.recAddDt, getdate() as SysDt, " & _
                " Convert(int,POHdr.Status) As POStatus, POItemHdr.Status As POItemStatus, " & _
                " Status = dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                " POHdr.OrderType, POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(POHdr.QRID,'') As QRID, " & _
                " ISNULL(POHdr.QPAID,'') As QPAID, ISNULL(POHdr.LRID,'') As LRID, " & _
                " POItemHdr.pRowID As ItemHdrRowID, ISNULL(POItemHdr.ItemID,'') As SetItemID, POItemHdr.Qty As SetQty, " & _
                " ISNULL(POItemHdr.ItemSet,'') As ItemSet, ISNULL(itmSet.ItemNo,'') As SetItemNo, " & _
                " POItemHdr.CustomerItemRef, POItemHdr.VendorItemRef,POItemHdr.BarCodeCaption+' '+ POItemHdr.UPCNo as UPCNo," & _
                " POItemHdr.CustomerItemDescr, POItemHdr.HotStatus, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ShipTargetDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " Itm.ItemNo, Itm.ItemDescr, ISNULL(Itm.ImageName,'') as ImageName, POItemDtl.ItemID, POItemDtl.QtySet, " & _
                " ISNULL(POItemHdr.ColorID,''), ISNULL(gdHdrClr.MainDescr,'') As SetColorDescr, " & _
                " ISNULL(POItemDtl.ColorID,''), ISNULL(gdDtlClr.MainDescr,'') As ItemColorDescr, " & _
                " ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) As TnAID, " & _
                "   ISNULL(TnAMst.ProdRoute,'') As TnADescr, ISNULL(TnAMst.CalenderDays,0) As TnADays, " & _
                " " & _
                " ISNULL(POItemHdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID, " & _
                " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate, " & _
                " " & _
                " ISNULL((Select Count(pRowID) From POTnA Where POTnA.POItemDtlRowID = POItemDtl.pRowID),0) As POTnACount, " & _
                " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, " & _
                " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode " & _
                " From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID " & _
                " Left Join ItemMst itmSet on itmSet.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                " Left Join GenMst gdProd On gdProd.pGenRowID = itm.ProdID And gdProd.GenID ='035' " & _
                " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2)) " & _
                " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = POItemHdr.SOItemDtlID " & _
                " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                " Where POItemDtl.pRowID = '" & strPOItemRowID & "' "
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            Dataset = CommonFxn.GetData(strSql)
            dtStartDate = Dataset.Tables(0)
            dtContextInfo = Dataset.Tables(1)
            If dtContextInfo.Rows.Count < 1 Then Return False
            If dtContextInfo.Rows(0).Item("TeamMode") + dtContextInfo.Rows(0).Item("IsTnAOwner") < 1 Then Return False
            '------------------------------------------------------------------

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtContextInfo.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            '------------------------------------------------------------------

            '----- Parse PO Status --------------------------------------------
            If Val(dtContextInfo.Rows(0).Item("POStatus")) <> IIf(IsPOApprovalEnabled, 70, 0) _
                    Or Val(dtContextInfo.Rows(0).Item("POItemStatus")) <> 0 Then
                Return False
            End If
            '------------------------------------------------------------------

            If dtContextInfo.Rows(0).Item("POTnACount") > 0 Then
                intTnAStatus = 0
            ElseIf Trim(dtContextInfo.Rows(0).Item("TnAID")) = "" Then
                intTnAStatus = -1
            Else
                intTnAStatus = 1
                ' Start Date
                AddToDateTable("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date", CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("BuyerPODt")))
                AddToDateTable("Receipt Date", CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ReciptDate")))
                AddToDateTable("PO Entry Date", CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("recAddDt")))
                AddToDateTable("System Date", CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("sysDt")))

                ' End Date
                AddToDateTable(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")), CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ExFactory")), 1)
                AddToDateTable(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")), CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ShipTargetDt")), 1)
                AddToDateTable(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")), CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ConfirmDelDt")), 1)
                AddToDateTable(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")), CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("DeliveryDt")), 1)
                AddToDateTable("Extn. Delivery", CommonFxn.DateCheck.DateToString(dtContextInfo.Rows(0).Item("ExtendedDt")), 1)
            End If
            strContextString = strPOTypeDescr & " "
            If Trim(dtContextInfo.Rows(0).Item("BuyerPONo")) <> "" And blnShowCustomer Then
                strContextString &= "No. " & Trim(dtContextInfo.Rows(0).Item("BuyerPONo"))
            Else
                strContextString &= "No. " & Trim(dtContextInfo.Rows(0).Item("IIPONo"))
            End If
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                strContextString &= " / Item No. " & Trim(dtContextInfo.Rows(0).Item("ItemNo"))
            Else
                strContextString &= " / Item No. " & Trim(FrontObject.removeZeros(dtContextInfo.Rows(0).Item("ItemNo"), 2))
            End If

            If dtContextInfo.Rows(0).Item("IsTnAOwner") > 0 Then
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            Else
                intMode = 0
            End If

            Dim strFileName, strFilePath As String
            strFileName = Trim(dtContextInfo.Rows(0).Item("ImageName"))
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
             & "Images\" & strFileName
            If Trim(strFileName) <> "" And UCase(Dir(strFilePath)) = UCase(strFileName) Then
                strImageFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                 & "Images/" & strFileName
            End If

            If Trim(strImageFileName) <> "" AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then : blnShowImage = True
            Else : blnShowImage = False
            End If

            Return True
        End Function

        Private Sub AddToDateTable(ByVal strDateName As String, ByVal strDateValue As String, Optional ByVal intDateType As Int16 = 0)
            If Trim(strDateValue) = "" Then Exit Sub

            Dim strHoliday, strWorkingDate As String

            strHoliday = "" : strWorkingDate = strDateValue
            strHoliday = FrontObject.IsHoliday(strDateValue, 0)
            If Trim(strHoliday) <> "" And Not blnCanPlanOnHoliday Then
                strWorkingDate = FrontObject.GetWorkingDay(strDateValue, , IIf(intDateType = 1, -1, 1))
            End If

            Dim Ndr As DataRow
            Ndr = dtStartDate.NewRow()
            Ndr("DateType") = intDateType
            Ndr("DateName") = strDateName
            Ndr("DateValue") = strDateValue
            Ndr("IsHoliday") = strHoliday
            Ndr("WorkingDate") = strWorkingDate
            dtStartDate.Rows.Add(Ndr)
        End Sub

        Private Function TnAEntryURL() As String
            TnAEntryURL = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                & "/TnA/TnACalendar.aspx?OptionID=" & strOptionID & "&POItemRowID=" & strPOItemRowID
        End Function

        Public Sub PutDateSelection(ByVal intDateType As Int16)
            Dim intLoop As Integer
            Dim strAnchor As String
            Dim dr() As DataRow

            dr = dtStartDate.Select("DateType=" & intDateType)
            If dr.Length < 1 Then Response.Write("&nbsp;") : Exit Sub

            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            For intLoop = 0 To dr.Length - 1
                strAnchor = "selectDate(" & intDateType & ", " & Chr(34) & dr(intLoop).Item("WorkingDate") & Chr(34) & ", " & intLoop & ")"
                Response.Write("<tr>")
                Response.Write("<td width='40%' nowrap align=Left valign=middle class='questext2'>" & dr(intLoop).Item("DateName") & "")
                Response.Write("<td nowrap width='20%' align='left' valign=middle class='questext2'>")
                Response.Write("<input type=radio name='rdDt" & intDateType & "' id='rdDt" & intDateType & "' value=" & intLoop & " " _
                    & " " & IIf(intLoop = 0, " checked ", "") & " onclick='" & strAnchor & "' " _
                    & " " & IIf(intMode > 0, "", " disabled ") & " />")
                Response.Write("&nbsp;&nbsp;<a class='questions' href='javascript:" & strAnchor & "'>" & dr(intLoop).Item("DateValue") & "</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("<td width='40%' nowrap align=Left valign=middle class='questext2'>&nbsp;")
                If Trim(dr(intLoop).Item("IsHoliday")) <> "" Then
                    Response.Write("<span class='ErrorMessage XXSmall Italics'>" & dr(intLoop).Item("IsHoliday") & "</small>&nbsp;")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")
            Next
            Response.Write("</TABLE>")

        End Sub
#End Region

#Region " Generate TnA "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim intDaysDifference, intError As Integer
            Dim strView As String
            Dim dtStartDt, dtEndDt As Object

            strStartDate = Trim(Request("txtStartDt"))
            strEndDate = Trim(Request("txtEndDt"))
            intDaysDifference = CommonFxn.DateCheck.GetStringDatesDifference(strStartDate, strEndDate)

            ' -- Server side Validation ------------------------------------------
            ' Start Date
            strView = FrontObject.IsHoliday(strStartDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strStartDate = FrontObject.GetWorkingDay(strStartDate, , 1)
                ErrorCode2Msg("Cannot Start T & A on " & strView & ", use " & strStartDate & " instead")
                Exit Sub
            End If

            ' Delivery Target
            strView = FrontObject.IsHoliday(strEndDate, 0)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strEndDate = FrontObject.GetWorkingDay(strEndDate, , -1)
                ErrorCode2Msg("Cannot target delivery on " & strView & ", use " & strEndDate & " instead")
                Exit Sub
            End If

            ' Day Difference
            If intDaysDifference < 0 Then
                ErrorCode2Msg("Incorrect date range.")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            intError = 0 : dtStartDt = DBNull.Value : dtEndDt = DBNull.Value
            Try
                dtStartDt = CommonFxn.DateCheck.GetStringToDate(strStartDate)
                dtEndDt = CommonFxn.DateCheck.GetStringToDate(strEndDate)
            Catch ex As Exception
                intError = 1
            End Try

            If intError < 1 Then If IsDBNull(dtStartDt) Or IsDBNull(dtEndDt) Then intError = 1
            If intError < 1 Then If CommonFxn.DateCheck.GetDatesDifference(dtStartDt, dtEndDt) < 1 Then intError = 1
            If intError > 0 Then
                ErrorCode2Msg("The TnA Start / End Date is invalid.  Could not generate TnA.")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' ---- Generate TnA --------------------------------------------------
            If Not POFxn.GeneratePOTnA(strPOItemRowID, dtStartDt, dtEndDt) Then
                ErrorCode2Msg("Could not generate TnA for some of the Items")
                Exit Sub
            End If
            ' --------------------------------------------------------------------
            ErrorCode2Msg("")
            Response.Redirect(TnAEntryURL())
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.TnATranx,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('TNATRANX', TnATranx, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region

    End Class

End Namespace
