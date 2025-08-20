Namespace BuyerEaseBH

    Partial Class POItemDlyExtn
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtItemHdr, dtDlyExtnLog As New DataTable

        Public strOptionID, strPOSetRowID, strPOTypeID, strPOTypeDescr, strCaptionConfigPrefix, strExtensionCaption, strShipTargetDtCaption As String
        Public intMode, intCloseMe As Integer
        Public blnShowCommercialInfo, blnShowCompany, blnShowCustomer, blnShowVendor, IsPOApprovalEnabled As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(POItemDlyExtn))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strPOSetRowID = Trim(Request("POSetRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg("")

            Me.Title = strPOTypeDescr & " - Delivery " & strExtensionCaption
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function

        Private Function LoadData() As Boolean
            Dim strSql As String
            ' ------ Load PO Details ------------------------------------------------
            strSql = " Select POHdr.pRowID As POID, POHdr.POType, POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.IIPONo, POHdr.ReciptDate, " & _
                " POHdr.OrderType, POHdr.Status, POItemHdr.Status As ItemStatus, POItemHdr.HotStatus, " & _
                " POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(POHdr.QRID,'') As QRID, " & _
                " ISNULL(POHdr.LRID,'') As LRID, ISNULL(POHdr.QPAID,'') As QPAID, " & _
                " ISNULL(shpVia.MainDescr,'') As ShipModeDescr, ISNULL(shp.NumVal1, 0) as ShiptTermDays, POHdr.PaddingDays, " & _
                " POItemHdr.pRowID As ItemHdrRowID, ISNULL(POItemHdr.ItemID,'') As SetItemID, POItemHdr.Qty As SetQty, POItemHdr.QCQty, " & _
                " ISNULL(POItemHdr.ItemSet,'') As ItemSet, ISNULL(itmSet.ItemNo,'') As ItemNo, " & _
                " ISNULL(POItemHdr.ColorID,'') As ColorID, ISNULL(gdHdrClr.MainDescr,'') As SetColorDescr, " & _
                " ISNULL(POItemHdr.SizeGroupID,'') As SizeGroupID, " & _
                " POItemHdr.CustomerItemRef, POItemHdr.VendorItemRef,POItemHdr.BarCodeCaption+' '+ POItemHdr.UPCNo as UPCNo," & _
                " POItemHdr.CustomerItemDescr, POItemHdr.HotStatus, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt) As ShipTargetDt, " & _
                " POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " " & _
                " ISNULL(POItemHdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID, " & _
                " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate, " & _
                " "

            strSql &= " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode, "

            strSql &= " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = POItemHdr.pRowID) As MinConfirmDelDt " & _
                " From POItemHdr " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID " & _
                " Left Join ItemMst itmSet on itmSet.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                " Left Join GenMst shpVia On shpVia.pGenRowID = POItemHdr.ShipModeID " & _
                " Left Join GenMst shp On shp.pGenRowID = POHdr.ShipmentTerms " & _
                " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = POItemHdr.SOItemDtlID " & _
                " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                " Where POItemHdr.pRowID = '" & strPOSetRowID & "' "
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            '------------------------------------------------------------------
            '-------- Load PO Delivery Extension Log -------------------------
            strSql &= "             " & Chr(253) & "                " & _
                " Select DlyEx.pRowID, DlyEx.ExtendedDt, DlyEx.ExFactory, DlyEx.ExtnRemarks, " & _
                " ISNULL(um.UserName,'') As recUserName, DlyEx.recDt " & _
                " From POItemHdrDeliveryExtension DlyEx " & _
                " Left Join UserMaster um On um.pUserID= DlyEx.recUser " & _
                " Where DlyEx.POItemHdrID = '" & strPOSetRowID & "' " & _
                " Order by DlyEx.pRowID "
            '------------------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            dtItemHdr = Dataset.Tables(0)
            dtDlyExtnLog = Dataset.Tables(1)

            If dtItemHdr.Rows.Count < 1 Then Return False

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtItemHdr.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40

            blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(strPOTypeID) > 50, "302015", "301015") & "011") _
                Or Not CommonFxn.GetOption(IIf(Val(strPOTypeID) > 50, "302015", "301015") & "044")
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) > 50, "31", "21") & "~"
            strExtensionCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28"))
            strShipTargetDtCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23"))
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            '------------------------------------------------------------------

            intMode = 0
            If dtItemHdr.Rows(0).Item("TeamMode") > 0 _
                    And (Val(dtItemHdr.Rows(0).Item("Status")) = 20 Or Val(dtItemHdr.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0)) _
                    And dtItemHdr.Rows(0).Item("ItemStatus") < 50 Then
                If CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "032") Then
                    intMode = 2
                ElseIf IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031") Then
                    intMode = 2
                End If
            End If

            Return True
        End Function
#End Region

#Region " Save Data - Extend Delivery "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strDlyExtRowID As String
            Dim strNewExtendedDt, strNewExFactoryDt, strNewShipTargetDt, strExtnRemarks As String
            Dim intExtnDays As Integer
            Dim dtDate As Date

            ' -- Get Form Values --------------------------------------------------------------
            strNewExtendedDt = Trim(Request("txtNowExtendedDt"))
            strNewExFactoryDt = Trim(Request("txtNowExFactory"))
            strNewShipTargetDt = Trim(Request("txtNowShipTargetDt"))
            strExtnRemarks = Trim(Request("txtExtnRemarks"))
            ' ---------------------------------------------------------------------------------

            ' -- Server side Validation -------------------------------------------------------
            dtDate = CommonFxn.DateCheck.GetStringToDate(strNewExtendedDt)
            If Not IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
                intExtnDays = DateDiff(DateInterval.Day, dtItemHdr.Rows(0).Item("ExtendedDt"), dtDate)
            Else
                intExtnDays = DateDiff(DateInterval.Day, dtItemHdr.Rows(0).Item("ConfirmDelDt"), dtDate)
            End If
            'If intExtnDays < 1 Then
            dtDate = CommonFxn.DateCheck.GetStringToDate(strNewExFactoryDt)
            'If DateDiff(DateInterval.Day, dtItemHdr.Rows(0).Item("ExFactory"), dtDate) < 1 Then
            intExtnDays = DateDiff(DateInterval.Day, dtItemHdr.Rows(0).Item("ExFactory"), dtDate)

            '    ErrorCode2Msg("Revise at least one of the dates - Delivery Date or Ex Factory!!!")
            '    Exit Sub
            'End If
            'End If

            If intExtnDays < 1 Then
                dtDate = CommonFxn.DateCheck.GetStringToDate(strNewShipTargetDt)
                If DateDiff(DateInterval.Day, dtItemHdr.Rows(0).Item("ShipTargetDt"), dtDate) < 1 Then
                    ErrorCode2Msg("Revise at least one of the dates - Delivery Date, Ex Factory or " & strShipTargetDtCaption & "!!!")
                    Exit Sub
                End If
            End If
            ' ---------------------------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' -- Save Extended Delivery Date --------------------------------------------------
            strDlyExtRowID = CommonFxn.GenerateNewID("POItemHdrDeliveryExtension")
            strQry = " Insert into POItemHdrDeliveryExtension (pRowID, LocID, POItemHdrID, " & _
                " ExtendedDt, ExFactory, ShipTargetDt, ExtnRemarks, " & _
                " recDirty, recEnable, recUser) " & _
                " values( '" & strDlyExtRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strPOSetRowID & "', " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(strNewExtendedDt) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(strNewExFactoryDt) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(strNewShipTargetDt) & ", " & _
                " '" & Replace(strExtnRemarks, "'", "''") & "', " & _
                " 1, 1, '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not Insert Delivery Extension!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' ---------------------------------------------------------------------------------

            ' -- Update PO Item Header --------------------------------------------------------
            strQry = "Update POItemHdr Set " & _
                " " & IIf(intExtnDays > 0, " ExtendedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(strNewExtendedDt) & ", ", "") & " " & _
                " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(strNewExFactoryDt) & ", " & _
                " ShipTargetDt = " & CommonFxn.DateCheck.GetStr2DateToSave(strNewShipTargetDt) & ", " & _
                " recDt = getDate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strPOSetRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strPOSetRowID, "PO Item Delivery Extension", "POItemHdr") < 0 Then
                ErrorCode2Msg("Could not Update Item's Header Information !!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' ---------------------------------------------------------------------------------

            ' -- Update Mod Log Table ---------------------------------------------------------
            POFxn.InsertModLog("041", strPOSetRowID, "POItemHdr", "Delivery date is extended to " & CommonFxn.DateCheck.DateToString(dtDate) & "")
            ' ---------------------------------------------------------------------------------

            ' Update Test Report ActualDt in TnA, Added by Mohit on 27 Jul 2015 for Indian Inc
            If CommonFxn.GetValidationValue(22) > 0 Then
                POFxn.ValidateTestReport(strPOSetRowID)
            End If

            CommonFxn.ExecuteQuery("Commit Tran")

            ErrorCode2Msg("")
            LoadData()
            intCloseMe = 1
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Delete Last Extension Date "
        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strQry As String
            Dim dtDate, dtExDate As Date

            ' -- Server side Validation -------------------------------------------------------
            If dtDlyExtnLog.Rows.Count > 1 Then
                dtDate = dtDlyExtnLog.Rows(dtDlyExtnLog.Rows.Count - 2).Item("ExtendedDt")
                dtExDate = dtDlyExtnLog.Rows(dtDlyExtnLog.Rows.Count - 2).Item("ExFactory")
            Else
                dtDate = dtItemHdr.Rows(0).Item("ConfirmDelDt")
                dtExDate = dtItemHdr.Rows(0).Item("ExFactory")
            End If
            If DateDiff(DateInterval.Day, dtItemHdr.Rows(0).Item("MinConfirmDelDt"), dtDate) < 0 Then
                ErrorCode2Msg("The now applicable latest delivery target is earlier than the maximum TnA End Date!")
                Exit Sub
            End If
            ' ---------------------------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' -- Delete Extended Delivery Date ------------------------------------------------
            strQry = " Delete POItemHdrDeliveryExtension " & _
                " Where pRowID = '" & dtDlyExtnLog.Rows(dtDlyExtnLog.Rows.Count - 1).Item("pRowID") & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not remove the last Extension!!")
                Exit Sub
            End If
            ' ---------------------------------------------------------------------------------

            ' -- Update PO Item Header --------------------------------------------------------
            strQry = "Update POItemHdr Set " & _
                " ExtendedDt = " & IIf(dtDlyExtnLog.Rows.Count > 1, "'" & Format(dtDate, "dd-MMM-yyyy") & "'", "null") & ", " & _
                " ExFactory = '" & Format(dtExDate, "dd-MMM-yyyy") & "', " & _
                " recDt = getDate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strPOSetRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strPOSetRowID, "PO Item Delivery Extension", "POItemHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Item's Header Information !!")
                Exit Sub
            End If
            ' ---------------------------------------------------------------------------------

            ' -- Update Mod Log Table ---------------------------------------------------------
            POFxn.InsertModLog("041", strPOSetRowID, "POItemHdr", "Delivery date is preponed to " & CommonFxn.DateCheck.DateToString(dtDate) & "")
            ' ---------------------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")

            ErrorCode2Msg("")
            LoadData()
            intCloseMe = 1
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POItemDlyExtn,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('POITEMDLYEXTN', POItemDlyExtn, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
