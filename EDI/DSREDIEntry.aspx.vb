Imports System.DataType
Namespace BuyerEaseBH

    Partial Class DSREDIEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public EDIFxn As EDIImport
        Public POFxn As POClass

        Public DataSet, Dstemp As DataSet
        Public dtEDIHdr, dtEDIDtl, dtInvHdr, dtPODtl, dt_PaymentMode, dtPack, dtContainerType As DataTable

        Public strOptionID, strpRowID, strAuditLog, strQry, strShipTermDays As String
        Public intDtFormat, intMode, intCloseMe, intRefresh, iWorkType, iComboCount As Integer
        Public blnProcess, blnProcessTeam, blnMap, blnLinkAnyPO, blnIsTnA, blnIsInspection, blnIsInvoice, blnAttribute, IsPackingApplicable, blnShowPackDetails, _
            blnItemRelation As Boolean

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub
        ' Protected WithEvents btnUpdate As System.Web.UI.HtmlControls.HtmlInputButton


        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(DSREDIEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            EDIFxn = New EDIImport(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            intDtFormat = 0
            blnAttribute = CommonFxn.GetValidationValue(101) > 0 ' For FlatWorld
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)

            IsPackingApplicable = False  'Val(CommonFxn.GetValidationValue(75)) > 0  ' For Indian Inc
            blnShowPackDetails = True ' Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~51")) < 1
            blnItemRelation = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "085")

            btnUpdate.Attributes.Add("onclick", "return callSubmit(0)")
            btnProcess.Attributes.Add("onclick", "return callSubmit(1)")

            Me.Title = "EDI DSR"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Function LoadCommonObject() As Boolean
            If Not IsPostBack Then

                FrontObject.FillGenDef(cboContainer, "325", "", "", "[Custom]")
                strQry = "AddrType = 23"
                strQry = "ContType <= '30'"
            End If

            Return True
        End Function

        Private Function LoadDataTables() As Boolean
            Dim intExistingPOClosed As Int16

            ' ======== Load Header ==========================================================================
            strQry = " Select d0.pRowID, d0.EDIFileID, d0.IsMapped, d0.IsMapped0, d0.IsMapped1, " & _
                " ISNULL(d0.InvID,'') As InvID, ISNULL(d0.Master_Container,'') As Master_Container, ISNULL(d0.Container,'') As Container, " & _
                " d0.InvNo AS InvNo, ISNULL(d0.Master_InvNo,d0.InvNo) As Master_InvNo, " & _
                " ISNULL(d0.Master_ETD, d0.ETD) As Master_ETD, d0.ETD, ISNULL(d0.Master_ETA, d0.ETA) As Master_ETA, d0.ETA, " & _
                " ISNULL(d0.Master_VesselName,d0.VesselName) As Master_VesselName, d0.VesselName, " & _
                " ISNULL(d0.Master_AWBDate, d0.AWBDate) As Master_AWBDate, d0.AWBDate, ISNULL(d0.Master_AWBNo, d0.AWBNo) As Master_AWBNo, d0.AWBNo, " & _
                " ISNULL(d0.Master_MBL, d0.MBL) As Master_MBL, d0.MBL, d0.VendorName, " & _
                " d0.MappingString, ISNULL(cType.MainDescr,ISNULL(d0.ContainerType,'')) As ContainerType, " & _
                " ISNULL(d0.Master_ContainerType, ISNULL(d0.ContainerType,'')) As Master_ContainerType, " & _
                " ISNULL(d0.ContainerTypeID,'') ContainerTypeID, " & _
                " " & _
                " pl.EDIType, sys.MainDescr as EDITypeDs, " & _
                " ISNULL(fl.EDIProfileID,'') As EDIProfileID, pl.ProfileName, " & _
                " fl.pRowID as FileLogID, ISNull(fl.EDIFileName,'') As EDIFileName, " & _
                " fl.ImportDt, fl.EDIFileCreationDate, fl.EDIFileModificationDate, fl.EDIFileSize, fl.EDIFileExtn, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(fl.EDIFileExtn)),'') As FileIcon, " & _
                " d0.recSkipDt, d0.recProcessDt, d0.recAddDt, d0.recUser, d0.recDt, ISNULL(um.UserName,'') As recUserName,Isnull(pl.WorkType,0) As WorkType " & _
                " " & _
                " From EDI_DSR0 d0 " & _
                " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
                " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
                " Inner Join sysData22 sys on sys.GenID = '61' And sys.MainID = pl.EDIType " & _
                " Left Join GenMst cType On cType.pGenRowID = d0.ContainerTypeID And cType.GenID = '325' " & _
                " " & _
                " Left Join UserMaster um on um.pUserID = d0.recUser " & _
                " Where d0.pRowID = '" & strpRowID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtEDIHdr = DataSet.Tables(0)
            If dtEDIHdr.Rows.Count < 1 Then Return False
            ' ===============================================================================================
            iWorkType = Val(dtEDIHdr.Rows(0).Item("WorkType"))
            LoadCommonObject()

            ' ======== Load Addiional Data ==================================================================
            ' -- Load Existing Invoice Details ---------------------------------------------
            strQry = "Select d0.pRowID, d0.InvNo, ISNULL(awb.AWBNo,'') As AWBNo, ISNULL(awb.HAWBNo,'') As MBL, awb.AWBDate,   " & _
                " ISNULL(vsl.VesselDescr,'') As VesselName, " & _
                " ISNULL(d0.VendorID,'') As VendorID, ISNULL(vend.DisplayName,'') as VendorName, " & _
                " " & _
                " d0.recAddDt, d0.recUser, d0.recDt, ISNULL(um.UserName,'') As recUserName, " & _
                " " & _
                " d0.BoxDimnUnit, d0.TotalCBM, d0.TotalNoCarton, d0.TotalGrossWt, d0.TotaNetWt, " & _
                " d0.CartonSeries, d0.CartonSeriesPrefix, d0.CartonSeriesSuffix " & _
                " " & _
                " From InvoiceHdr d0 " & _
                " Left Join VesselAWBDtl awb On awb.pRowID = d0.AWBNo" & _
                " Left Join VesselHeader vsl On vsl.pRowID = awb.VesselHdrID " & _
                " Left Join AssoHeader Vend On Vend.pRowID = d0.VendorID " & _
                " " & _
                " Left Join UserMaster um on um.pUserID = d0.recUser " & _
                " Where d0.pRowID = '" & dtEDIHdr.Rows(0).Item("InvID") & "' "
            ' -------------------------------------------------------------------------

            ' -- Load EDI Invoice Item Details ---------------------------------------------
            strQry &= "          " & Chr(253) & "                " & _
                " Select d1.pRowID, ISNULL(d1.InvoicePODtlID,'') As InvoicePODtlID,  " & _
                " d1.IsMapped, ISNULL(it.ProdID,'') As ProductID, ISNULL(gdProd.numVal2,0) As IsColor, " & _
                " ISNULL(d1.ItemID,'') As ItemID, ISNULL(d1.ItemNo,'') As ItemNo, ISNULL(d1.Master_ItemNo, d1.ItemNo) As Master_ItemNo, " & _
                " ISNULL(it.ItemDescr,'') As ItemDescr, ISNULL(it.SizeGroupID,'') As SizeGroupID, " & _
                " d1.BuyerPONo As BuyerPONo, ISNULL(d1.Master_BuyerPONo, d1.BuyerPONo) As Master_BuyerPONo, d1.POID As BuyerPOID, " & _
                " ISNULL(d1.Master_Container, ISNULL(d1.Container,'')) As Master_Container, ISNULL(d1.Container,'') As Container, ISNULL(d1.InvQty,0) As InvQty, " & _
                " d1.Qty, ISNULL(d1.Master_Qty,d1.Qty) As Master_Qty, ISNULL(d1.Master_Price, ISNULL(d1.Price,0)) As Master_Price, ISNULL(d1.Price,0) As Price, " & _
                " d1.MappingString, 0 as recDirty, ISNULL(cType.MainDescr,ISNULL(d1.ContainerType,'')) As ContainerType, " & _
                " ISNULL(d1.Master_ContainerType, ISNULL(d1.ContainerType,'')) As Master_ContainerType, " & _
                " ISNULL(d1.ContainerTypeID,'') ContainerTypeID " & _
                " From EDI_DSR1 d1 " & _
                " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
                " Left Join GenMst gdProd on gdProd.GenID = '035' And gdProd.pGenRowID = it.ProdID " & _
                " Left Join GenMst cType On cType.pGenRowID = d1.ContainerTypeID And cType.GenID = '325' " & _
                " Where d1.EDIData0ID = '" & dtEDIHdr.Rows(0).Item("pRowID") & "' " & _
                " Order by pRowID "

            ' -------------------------------------------------------------------------
            ' -- Load Existing PO Item Details ----------------------------------------
            strQry &= "          " & Chr(253) & "                " & _
                " Select d1.pRowID, d1.POID, ISNULL(gdProd.numVal2,0) As IsColor, " & _
                " ISNULL(d1.ItemID,'') As ItemID, ISNULL(it.ItemNo,'') As ItemNo, ISNULL(it.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(d1.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorName, " & _
                " d1.CustomerItemRef, d1.CustomerItemDescr, d1.VendorItemRef, d1.UPCNo As Barcode, " & _
                " UnitName = (Case ISNULL(gdUnitID.Abbrv,'') When '' Then ISNULL(gdUnitID.MainDescr,'') Else ISNULL(gdUnitID.Abbrv,'') End), " & _
                " d1.Qty, ISNULL(d1.ShippedQty,0) As ShippedQty, d1.Price, " & _
                " POHdr.BuyerPONo, POHdr.pRowID As BuyerPOID, " & _
                " d1.Status, 0 As IsMapped " & _
                " From POItemHdr d1 " & _
                " Inner Join POHdr On POHdr.pRowID = d1.POID " & _
                " Inner Join InvoicePODtl iDtl ON iDtl.POItemHdrID = d1.pRowID " & _
                " Inner Join InvoiceHdr iHdr On iHdr.pRowID = iDtl.InvHdrID " & _
                " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
                " Left Join GenMst gdProd on gdProd.GenID = '035' And gdProd.pGenRowID = it.ProdID " & _
                " Left Join GenMst gdColor On gdColor.pGenRowID = d1.ColorID " & _
                " Left join GenMst gdUnitID On gdUnitID.pGenRowID = d1.UnitID " & _
                " Where d1.POID = '" & dtEDIHdr.Rows(0).Item("InvID") & "' " & _
                " Order by CustomerItemRef, ColorID "
            ' -------------------------------------------------------------------------

            '----- Packaging Details ------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select pRowID,isnull(POItemDtlID,'')POItemDtlID,dbo.GetProductStyleDescr(poitemdtlid)POItemDtlIDDesc,isnull(ItemSizeID,'')ItemSizeID,dbo.GetSizeDescr(itemsizeid)ItemSizeIDDesc, SeqNo, CarDemLength, CarDemWidth, CarDemheight, " & _
                " NoOfCarton, CBMPerCarton, GrossWtPerCarton, NetWtPerCarton, " & _
                " (convert(money,NoOfCarton) * convert(money,CBMPerCarton)) As TotalCBM, " & _
                " (convert(money,NoOfCarton) * convert(money,GrossWtPerCarton)) As TotalGrossWt, " & _
                " (convert(money,NoOfCarton) * convert(money,NetWtPerCarton)) As TotalNetWt,  " & _
                " PerCartonSeries, PerCartonSeries1, PerCartonSeries2, ISNULL(InvP.EDI_Container,'') As Container, " & _
                " 0 as RemoveFlag, 0 as recDirty " & _
                " From InvoicePack InvP" & _
                " Where InvHdrID = '" & dtEDIHdr.Rows(0).Item("InvID") & "' " & _
                " Order By SeqNo, pRowID "

            '----- Container Type ------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select '[Not Selected]' As MainDescr, '' As pGenRowID UNION Select MainDescr, pGenRowID From GenMst Where GenID = '325' And recEnable = 1 Order By MainDescr "
            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtInvHdr = DataSet.Tables(0)
            dtEDIDtl = DataSet.Tables(1)
            dtPODtl = DataSet.Tables(2)
            dtPack = DataSet.Tables(3)
            dtContainerType = DataSet.Tables(4)



            ' ===============================================================================================

            '----- Load User Rights ---------------------------------------------------
            blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
            blnProcessTeam = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
            blnMap = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnLinkAnyPO = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014")
            ' -------------------------------------------------------------------------

            '----- Audit Log ----------------------------------------------------------
            strAuditLog = "Created on " & Format(dtEDIHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            If dtEDIHdr.Rows(0).Item("recAddDt") < dtEDIHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtEDIHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strAuditLog &= " by " & Trim(dtEDIHdr.Rows(0).Item("recUserName"))
            ' -------------------------------------------------------------------------

            If Not Page.IsPostBack Then

            End If

            ' Shipment Terms
            LoadShipTerm()

            ' ------------------- Set Mode --------------------------------------------
            If blnMap And IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) _
                    And IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then
                intMode = 2
            Else
                intMode = 0
            End If

            btnUpdate.Visible = intMode > 0
            btnProcess.Visible = (blnProcess Or (blnProcessTeam)) _
                    And dtEDIHdr.Rows(0).Item("IsMapped") = 1 _
                    And IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) _
                    And IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt"))
            btnProcess.Disabled = intExistingPOClosed > 0
            btnProcess.Value = IIf(Trim(dtEDIHdr.Rows(0).Item("InvID")) = "", "Insert", "Update") & " DSR"
            ' -------------------------------------------------------------------------

            If intExistingPOClosed > 0 And Trim(lblErrorMsg.Text) = "" Then ErrorCode2Msg("Mark the PO as OPEN before it can be Updated!")
            Return True
        End Function

#Region " Fill Combo "
        Public Sub LoadShipTerm()
            Dim intLoop As Integer
            Dim strQry As String

            strQry = " Select pGenRowID, MainDescr, numVal1 " & _
                " From GenMst Where GenID = '160' And recEnable = 1 " & _
                "             UNION           " & _
                " Select '' As pGenRowID, '[Not Selected]' As MainDescr, 0 As numVal1 " & _
                " Order By MainDescr "
            DataSet = CommonFxn.GetData(strQry)


        End Sub

        Private Function LoadMR(ByVal strCustomerID As String, ByVal strDeptID As String, ByVal strDeptName As String) As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select distinct sh.pRowID As recID, sh.UserName As recDs, 1 as recType  " & _
                " From TeamAssociate ta " & _
                " Inner join SubTeamHeader sh on sh.pRowID = ta.SubTeamID " & _
                " Where ta.AssoID='" & Trim(strCustomerID) & "' "
            If Trim(strDeptName) <> "" Then strQry &= " And ta.DeptID='" & Trim(strDeptID) & "' "
            If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002") Then
                strQry &= " And sh.pRowID in " & _
                    "           ( Select sd.SubTeamHdrID From SubTeamDtl sd " & _
                    "                       Where sd.SubTeamHdrID = sh.pRowID And sd.UserID = '" & CommonFxn.User.ID & "' " & _
                    "           ) "
            End If

            strQry &= " Order by recDs "
            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function

        Public Function LoadTeam(ByVal strTeamType As String, ByVal strParam1 As String, Optional ByVal strNoneItem As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet
            Select Case strTeamType
                Case "98"                   ' Asso Contact
                    strQry = " Select pRowID as recID, DisplayName as recDs, 1 as recType " & _
                        " From AssoContact " & _
                        " Where AssoMainID = '02' And AssoID  = '" & Trim(strParam1) & "' And recEnable=1 "
                    If Trim(strNoneItem) <> "" Then
                        strQry &= " UNION Select '' As recID, '" & Trim(strNoneItem) & "' As recDs, 0 as recType "
                    End If
                    strQry &= " Order By recType, recDs "

                Case "99"                   ' Team
                    strQry = " Select th.pRowID As recID, th.TeamDescr As recDs, 1 as recType  " & _
                        " From TeamDtl td  " & _
                        " Inner Join TeamHdr th on th.pRowID = td.TeamHdrID  " & _
                        " Where td.UserType = '01' And td.SubTeamID = '" & Trim(strParam1) & "' "
                    If Trim(strNoneItem) <> "" Then
                        strQry &= " UNION Select '' As recID, '" & Trim(strNoneItem) & "' As recDs, 0 as recType "
                    End If
                    strQry &= " Order By recType, recDs "

                Case Else                   ' Sub Team
                    strQry = " Select sh.pRowID As recID, sh.UserName As recDs, 1 as recType  " & _
                        " From SubTeamHeader sh  " & _
                        " Inner Join TeamDtl td On td.SubTeamID = sh.pRowID And td.TeamHdrID = '" & Trim(strParam1) & "'  " & _
                        " Where sh.UserType in ('" & Trim(strTeamType) & "')  "
                    If Trim(strNoneItem) <> "" Then
                        strQry &= " UNION Select '' As recID, '" & Trim(strNoneItem) & "' As recDs, 0 as recType "
                    End If
                    strQry &= " Order By recType, recDs "
            End Select
            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetComboValue(ByVal strComboType As String, ByVal strParam1 As String, ByVal strParam2 As String, ByVal strParam3 As String, Optional ByVal strNoneItem As String = "") As String
            Dim strReturnString As String
            Dim i As Integer
            Dim dt As DataTable

            CommonFxn = HttpContext.Current.Session("CommonFxn")

            Select Case strComboType
                Case "01"
                    dt = LoadMR(strParam1, strParam2, strParam3)
                Case Else
                    dt = LoadTeam(strComboType, strParam1, strNoneItem)
            End Select
            If dt.Rows.Count < 1 Then Return ""

            strReturnString = ""
            For i = 0 To dt.Rows.Count - 1
                strReturnString &= IIf(Trim(strReturnString) <> "", "|", "") _
                    & Trim(dt.Rows(i).Item("recDs")) & "~" & Trim(dt.Rows(i).Item("recID"))
            Next
            Return strReturnString
        End Function
#End Region

#Region " Display Item "
        Public Sub DiplayItemGrid()
            If IsNothing(dtEDIDtl) Then Exit Sub
            If dtEDIDtl.Rows.Count < 1 Then Exit Sub

            ' ------ Format Table Header -------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' style='height:22'>")
            Response.Write("<td colspan='" & IIf(iWorkType > 2, "14", IIf(iWorkType > 0, "13", "11")) & "' class='BorderLeftSilver BorderTopSilver BorderBottomWhite'>")
            Response.Write("<a id='Items' name='Items' class='questions Bold SmallCaps'>&nbsp;PO & Item Details</a>")
            Response.Write("</td>")
            Response.Write("<td align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderBottomWhite'>&nbsp;&nbsp;<a href='#Top' class='AncHomePage XXSmall'></a>&nbsp;</td>")
            Response.Write("</tr>")
            ' ----------------------------------------------------------------------------

            ' ------ Format Column Headings ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questions Bold XXSmall'>&nbsp;</td>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Buyer PO No</td>")
            Response.Write("<td colspan='" & 2 + IIf(blnAttribute, 1, 0) & "' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Item Particulars</td>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Color</td>")
            Response.Write("<td colspan='3' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Qty</td>")
            Response.Write("<td colspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Price</td>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Container</td>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Container Type</td>")
            'Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questions Bold XXSmall'>Action</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Customer<br />Item Ref</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'><a href='javascript:CallForm(" & Chr(34) & "ITEM" & Chr(34) & ")' class='AncHomePage XXSmall'>" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~11~11")), " ", "<br />") & "†</a></td>")
            'Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Vendor<br />Item Ref</td>")
            'Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Barcode</td>")
            If blnAttribute Then Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Attribute</td>")

            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Unit</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Order</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Shipped</td>")

            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Price</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Retail<br />Price</td>")

            Response.Write("</tr>")
            ' ----------------------------------------------------------------------------

            ' ------ Format Item Table ---------------------------------------------------
            Dim intLoop, intLoop2, intSrNo, intMasterStatus, iComboCount As Integer
            Dim strValue, strUserAction, strNewPOItemAnchor, strTooltip As String
            Dim drPO() As DataRow

            intSrNo = 0
            For intLoop = 0 To dtEDIDtl.Rows.Count - 1

                '' ------ Map to Existing PO --------------------------------------------------
                'drPO = dtPODtl.Select("CustomerItemRef = '" & Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) & "' " & _
                '    " And ColorID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) & "' ", "pRowID")
                '' ----------------------------------------------------------------------------

                ' ------ Set Variables -------------------------------------------------------
                ' If PO is processed, Build Anchor string to open PO Item Emtry
                strNewPOItemAnchor = ""
                'If Trim(dtEDIHdr.Rows(0).Item("NewPOID")) <> "" And Trim(dtEDIDtl.Rows(intLoop).Item("NewPOItemHdrID")) <> "" Then
                '    strNewPOItemAnchor = "javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("NewPOID")) & Chr(34) & "," & Chr(34) & Trim(dtEDIDtl.Rows(intLoop).Item("NewPOItemHdrID")) & Chr(34) & ")"
                'End If

                '' Set / Initalize Item Status
                'If (dtEDIDtl.Rows(intLoop).Item("MasterStatus") >= 50) _
                '        Or (dtEDIDtl.Rows(intLoop).Item("MasterStatus") = 0 And Val(dtEDIDtl.Rows(intLoop).Item("Status")) = 50) Then
                '    intMasterStatus = 50                ' Add Item with Status 'Cancelled'
                'Else
                '    intMasterStatus = 20                ' Add Item with Status 'Open'
                'End If

                ' Set / Initalize User Action
                'If dtEDIDtl.Rows(intLoop).Item("UserAction") < 0 Then
                '    strUserAction = "SKIP"
                'Else
                '    If drPO.Length > 0 Then
                '        strUserAction = dtEDIDtl.Rows(intLoop).Item("POItemHdrID")
                '        If Trim(strUserAction) = "" Then strUserAction = drPO(drPO.Length - 1).Item("pRowID")
                '    Else
                '        strUserAction = "ADD"
                '        If dtEDIDtl.Rows(intLoop).Item("UserAction") = 0 And Val(dtEDIDtl.Rows(intLoop).Item("Status")) = 50 Then
                '            strUserAction = "SKIP"
                '        End If
                '    End If
                'End If
                ' ----------------------------------------------------------------------------

                ' ------- Build Tooltip ------------------------------------------------------
                strTooltip = ""
                If IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) And IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) _
                        And Val(dtEDIDtl.Rows(intLoop).Item("IsMapped")) < 1 And Trim(dtEDIDtl.Rows(intLoop).Item("MappingString")) <> "" Then
                    strTooltip = "title='header=[Not Mapped] body=[" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("MappingString")), "'", "&#039;") & "]'"
                End If
                ' ----------------------------------------------------------------------------

                ' ------ Row 1 ---------------------------------------------------------------
                Response.Write("<tr>")

                ' Sr No.
                intSrNo += 1
                Response.Write("<td width='1%' " & strTooltip & " rowspan='" & (2) & "' align='right' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver XXSmall'>&nbsp;" & Format(intSrNo, "0") & ".&nbsp;</td>")


                ' Buyer PO No
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtBuyerPONo' name='txtBuyerPONo' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("BuyerPONo")), "'", "&#39;") & "' class='InputNoBorder' style='width:75px" & "" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("<input type='hidden' name='hdPOID' id='hdPOID' value='" & dtEDIDtl.Rows(intLoop).Item("BuyerPOID") & "' />")
                If Trim(dtEDIDtl.Rows(intLoop).Item("Master_BuyerPONo")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("Master_BuyerPONo") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Customer Item Reference
                Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='hidden' name='hdEDIDtlRowID' id='hdEDIDtlRowID' value='" & dtEDIDtl.Rows(intLoop).Item("pRowID") & "' />")
                Response.Write("<input type='text' id='txtCustomerItemRef' name='txtCustomerItemRef' maxlength='50' class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("ItemNo")), "'", "&#39;") & "' style='width: 80px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='2' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("</td>")

                ' Item Code
                Response.Write("<td width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtItemNo' name='txtItemNo' value='" & Replace(FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo"), 2), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='cursor: pointer; width:75px' onclick='javascript:OpenItemEntry(" & intLoop & ")' />")
                Response.Write("<input type='hidden' name='hdItemID' id='hdItemID' value='" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "' />")
                'Response.Write("<input type='hidden' name='hdIsColor' id='hdIsColor' value='" & dtEDIDtl.Rows(intLoop).Item("IsColor") & "' />")
                Response.Write("<input type='text' id='txtItemNo2' name='txtItemNo2' value='' readonly style='width:0px;height:0px' onfocus='javascript:ItemSelected(" & intLoop & ")' />")
                Response.Write("<input type='hidden' name='hdProdID' id='hdProdID' value='' />")
                Response.Write("<input type='text' id='txtProdDescr' name='txtProdDescr' value='' readonly style='width:0px;height:0px' onfocus='javascript:ProductSelected(" & intLoop & ")' />")
                If intMode > 0 Then
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "ITHELP" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdItemID" & Chr(34) & ", " & Chr(34) & "txtItemNo2" & Chr(34) & ")' alt='Select Item' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5' />")
                    Response.Write("<span class='FourPX'>&nbsp;</span>")
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "256" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdProdID" & Chr(34) & ", " & Chr(34) & "txtProdDescr" & Chr(34) & ")' alt='Add an Item' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/add.gif' name='imgHelp' TabIndex='5' />")
                End If
                Response.Write("</td>")

                '' Vendor Item Reference
                'Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                'Response.Write("<input type='text' id='txtVendorItemRef' name='txtVendorItemRef' maxlength='50' class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("VendorItemRef")), "'", "&#39;") & "' style='width: 80px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='2' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                'Response.Write("</td>")

                '' Barcode
                'Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                'Response.Write("<input type='text' id='txtBarcode' name='txtBarcode' maxlength='50' class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("Barcode")), "'", "&#39;") & "' style='width: 80px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='2' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                'Response.Write("</td>")

                If blnAttribute Then
                    ' Attribute
                    Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                    Response.Write("<input type='text' id='txtAttribute' name='txtAttribute' maxlength='100' class='InputNoBorder' readonly value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("Attribute")), "'", "&#39;") & "' style='width: 90px;' TabIndex='2' />")
                    Response.Write("</td>")
                End If

                ' Color
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                'Response.Write("<input type='text' id='txtColorName' name='txtColorName' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("MasterColorName")), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:75px" & IIf(dtEDIDtl.Rows(intLoop).Item("IsColor") = 1, "", ";visibility:hidden") & "" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                'Response.Write("<input type='hidden' name='hdColorID' id='hdColorID' value='" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "' />")
                'If intMode > 0 Then
                '    Response.Write("<img onclick='OpenItemHelp(" & Chr(34) & "252" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdColorID" & Chr(34) & ", " & Chr(34) & "txtColorName" & Chr(34) & ")' alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgColorHelp' TabIndex='5' style='CURSOR: pointer" & IIf(dtEDIDtl.Rows(intLoop).Item("IsColor") = 1, "", ";visibility:hidden") & "' />")
                'End If
                'If Trim(dtEDIDtl.Rows(intLoop).Item("ColorName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("ColorName") & "&nbsp;</span>")
                Response.Write("</td>")

                'Unit
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                'Response.Write("<input type='text' id='txtUnitName' name='txtUnitName' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("MasterUnitName")), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:50px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                'Response.Write("<input type='hidden' name='hdUnitID' id='hdUnitID' value='" & dtEDIDtl.Rows(intLoop).Item("UnitID") & "' />")
                'If intMode > 0 Then
                '    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "269" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdUnitID" & Chr(34) & ", " & Chr(34) & "txtUnitName" & Chr(34) & ")' alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5' />")
                'End If
                'If Trim(dtEDIDtl.Rows(intLoop).Item("UnitName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("UnitName") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Order Qty
                Response.Write("<td rowspan='2' width='2%' " & IIf(iWorkType > 0, " title='SizeWise Breakup' style='cursor:pointer;' id='TDQTY_" & intLoop & "' name='TDQTY_" & intLoop & "'  onclick=javascript:toggleTable(" & intLoop & "); ", "") & "  noWrap align='right' valign='top' class='BorderRight BorderTopSilver XXSmall' >")

                Response.Write("<input type='text' id='txtQty' name='txtQty' value='" & Format(dtEDIDtl.Rows(intLoop).Item("Qty"), "0") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")

                If dtEDIDtl.Rows(intLoop).Item("Master_Qty") <> 0 Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("Master_Qty"), "0") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Shipped Qty
                Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>&nbsp;")
                Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("InvQty"), "0") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Price
                Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtPrice' name='txtPrice' value='" & Format(Converts.ToDouble(dtEDIDtl.Rows(intLoop).Item("Price")), "0.00##") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(Converts.ToDouble(dtEDIDtl.Rows(intLoop).Item("Master_Price")), "##,##0.00##") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Retail Price
                Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                'Response.Write("<input type='text' id='txtLDP' name='txtLDP' value='" & Format(IIf(dtEDIDtl.Rows(intLoop).Item("MasterLDP") <> 0, dtEDIDtl.Rows(intLoop).Item("MasterLDP"), dtEDIDtl.Rows(intLoop).Item("LDP")), "0.00##") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                'If dtEDIDtl.Rows(intLoop).Item("LDP") <> 0 Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("LDP"), "##,##0.00##") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Container
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtContainer' name='txtContainer' class='InputBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Trim(dtEDIDtl.Rows(intLoop).Item("Container")) & "' style='width: 100%' TabIndex='2' />")
                If Trim(dtEDIDtl.Rows(intLoop).Item("Master_Container")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("Master_Container") & "&nbsp;</span>")

                Response.Write("</td>")


                ' Containe Type
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                'Response.Write("<input type='hidden' name='hdStatus" & intLoop & "' id='hdStatus" & intLoop & "' value='" & intMasterStatus & "' />")
                'strValue = "javascript:SelectStatusRadio(" & intLoop & ", " & Chr(34) & "20" & Chr(34) & ")"
                'Response.Write("&nbsp;<input type=radio name='rdStatus" & intLoop & "' id='rdStatus" & intLoop & "' value='20' " & IIf(intMasterStatus < 50, " checked ", "") & " onclick='" & strValue & "' " & IIf(intMode > 0, "", " disabled ") & " />")
                'Response.Write("<a class='questext Italic' href='" & strValue & "' />Open</a><br />")
                'strValue = "javascript:SelectStatusRadio(" & intLoop & ", " & Chr(34) & "50" & Chr(34) & ")"
                'Response.Write("&nbsp;<input type=radio name='rdStatus" & intLoop & "' id='rdStatus" & intLoop & "' value='50' " & IIf(intMasterStatus >= 50, " checked ", "") & " onclick='" & strValue & "' " & IIf(intMode > 0, "", " disabled ") & " />")
                'Response.Write("<a class='questext Italic' href='" & strValue & "' />Cancel</a>")
                Response.Write(FrontObject.BuildHTMLCombo(dtContainerType, "cboContType", Trim(dtEDIDtl.Rows(intLoop).Item("ContainerTypeID")), "", iComboCount))
                If Trim(dtEDIDtl.Rows(intLoop).Item("Master_ContainerType")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIDtl.Rows(intLoop).Item("Master_ContainerType")) & "&nbsp;</span>")
                Response.Write("</td>")

                '' Action
                'Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRightSilver BorderTopSilver questions XXSmall'>")
                'Response.Write("<input type='hidden' name='hdAction" & intLoop & "' id='hdAction" & intLoop & "' value='" & strUserAction & "' />")
                ''If drPO.Length < 1 Then
                ''    strValue = "javascript:SelectActionRadio(" & intLoop & ", " & Chr(34) & "ADD" & Chr(34) & ")"
                ''    Response.Write("&nbsp;<input type=radio name='rdAction" & intLoop & "' id='rdAction" & intLoop & "' value='ADD' " & IIf(strUserAction <> "SKIP", " checked ", "") & " onclick='" & strValue & "' " & IIf(intMode > 0, "", " disabled ") & " />")
                ''    Response.Write("<a class='questext Italic' href='" & strValue & "' />Add</a><br />")
                ''End If
                'strValue = "javascript:SelectActionRadio(" & intLoop & ", " & Chr(34) & "SKIP" & Chr(34) & ")"
                'Response.Write("&nbsp;<input type=radio name='rdAction" & intLoop & "' id='rdAction" & intLoop & "' value='SKIP' " & IIf(strUserAction = "SKIP", " checked ", "") & " onclick='" & strValue & "' " & IIf(intMode > 0, "", " disabled ") & " />")
                'Response.Write("<a class='questext Italic' href='" & strValue & "' />Skip</a>")
                'Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
                ' ----------------------------------------------------------------------------

                ' ------ Row 2 ---------------------------------------------------------------
                Response.Write("<tr>")
                'Item Description
                Response.Write("<td colspan='" & 4 + IIf(blnAttribute, 1, 0) & "' align='left' valign='top' class='BorderRight BorderTop questions XXSmall'>")
                'Response.Write("<input type='text' id='txtItemDescr' name='txtItemDescr' class='InputNoBorder' readonly value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("ItemDescr")), "'", "&#39;") & "' style='width: 100%' TabIndex='2' />")
                'Response.Write("<input type='hidden' id='hdCustomerItemDescr' name='hdCustomerItemDescr' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("ItemNo")), "'", "&#39;") & "' />")
                If Trim(dtEDIDtl.Rows(intLoop).Item("Master_ItemNo")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("Master_ItemNo") & "&nbsp;</span>")
                Response.Write("</td>")

                Response.Write("</tr>")
                ' ----------------------------------------------------------------------------

                '' ------ Existing PO ---------------------------------------------------------
                'For intLoop2 = 0 To drPO.Length - 1
                '    DisplayPOItem(drPO(intLoop2), 0, strUserAction, intLoop)
                '    drPO(intLoop2).Item("IsMapped") = 1
                'Next
                '' ----------------------------------------------------------------------------               
            Next

            '' ------ Existing PO ---------------------------------------------------------
            'drPO = dtPODtl.Select("IsMapped=0")
            'If drPO.Length > 0 Then
            '    Response.Write("<tr><td colspan='14' class='questions Bold SmallCaps Bold BorderTopSilver BorderLeftSilver BorderRightSilver yellow'>&nbsp;Item(s) in Purchase Order, but not in EDI Data&nbsp;</td></tr>")
            'End If
            'For intLoop2 = 0 To drPO.Length - 1
            '    DisplayPOItem(drPO(intLoop2), intLoop2 + 1)
            'Next
            '' ----------------------------------------------------------------------------

            ' ------ Format Footer -------------------------------------------------------
            Response.Write("<tr><td colspan='" & 12 + IIf(blnAttribute, 1, 0) & "' class='NinePX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
            ' ----------------------------------------------------------------------------

        End Sub

        Private Sub DisplayPOItem(ByRef drPO As DataRow, ByVal intAction As Int16, Optional ByVal strPOItemHdrID As String = "", Optional ByVal intLoop As Int16 = 0)
            Dim strPOAnchor, strValue As String

            strPOAnchor = "<a class='Green' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(drPO.Item("POID")) & Chr(34) & "," & Chr(34) & Trim(drPO.Item("pRowID")) & Chr(34) & ")'>"
            ' ------ Row 1 ---------------------------------------------------------------
            Response.Write("<tr>")

            ' Sr No.
            If intAction > 0 Then
                Response.Write("<td width='1%' rowspan='2' align='right' valign='top' class='BorderLeftSilver BorderRight BorderTop XXSmall'>&nbsp;" & Format(intAction, "0") & ".&nbsp;</td>")
            End If

            ' Customer Item Reference
            Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & Trim(drPO.Item("CustomerItemRef")) & "</a>&nbsp;</td>")

            ' Item Code
            Response.Write("<td width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & FrontObject.removeZeros(drPO.Item("ItemNo")) & "</a>&nbsp;</td>")

            ' Vendor Item Reference
            Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & strPOAnchor & "" & Trim(drPO.Item("VendorItemRef")) & "</a>&nbsp;</td>")

            ' Barcode
            Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & Trim(drPO.Item("Barcode")) & "</a>&nbsp;</td>")

            ' Color
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & strPOAnchor & "" & Trim(drPO.Item("ColorName")) & "</a>&nbsp;</td>")

            ' Unit
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & drPO.Item("UnitName") & "</a>&nbsp;</td>")

            ' Order Qty
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            If drPO.Item("Qty") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("Qty"), "0") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Shipped Qty
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>&nbsp;")
            If drPO.Item("ShippedQty") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("ShippedQty"), "0") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Price
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            If drPO.Item("Price") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("Price"), "##,##0.00##") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Retail Price
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            If drPO.Item("LDP") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("LDP"), "##,##0.00##") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Inner Pack Qty
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            If drPO.Item("IPQty") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("IPQty"), "0") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Masper Pack Qty
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            If drPO.Item("OPQty") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("OPQty"), "0") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Delivery Date
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & CommonFxn.DateCheck.DateToString(drPO.Item("DeliveryDt"), intDtFormat, True, True) & "</a>&nbsp;</td>")

            ' Confirmed Delivery Date
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "")
            If Not IsDBNull(drPO.Item("ExtendedDt")) Then
                Response.Write("" & FrontObject.ConvertInt2String(drPO.Item("NoOfExtension")) & ":&nbsp;")
                Response.Write(CommonFxn.DateCheck.DateToString(drPO.Item("ExtendedDt"), intDtFormat, True, True))
            Else
                Response.Write(CommonFxn.DateCheck.DateToString(drPO.Item("ConfirmDelDt"), intDtFormat, True, True))
            End If
            Response.Write("</a>&nbsp;</td>")

            ' Ex-Factory Date
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & CommonFxn.DateCheck.DateToString(drPO.Item("ExFactory"), intDtFormat, True, True) & "</a>&nbsp;</td>")


            ' Ship Via
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & drPO.Item("ShipModeName") & "</a>&nbsp;</td>")

            ' Port of Loading
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & drPO.Item("PortofLoadingName") & "</a>&nbsp;</td>")

            ' Port of Discharge
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & drPO.Item("PortofDischargeName") & "</a>&nbsp;</td>")

            ' Final Destination
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & Trim(drPO.Item("Destination")) & "</a>&nbsp;</td>")

            ' Status
            strValue = IIf(drPO.Item("Status") = "65", "Closed", IIf(drPO.Item("Status") = "50", "Cancel", IIf(drPO.Item("Status") = "20", "On Hold", "Open")))
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & Trim(strValue) & "</a>&nbsp;</td>")

            ' Action
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRightSilver BorderTop'>")
            If intAction > 0 Then
                Response.Write("&nbsp;<span class='questions Italic'>Skip</span>")
            Else
                strValue = "javascript:SelectActionRadio(" & intLoop & ", " & Chr(34) & drPO.Item("pRowID") & Chr(34) & ")"
                Response.Write("&nbsp;<input type=radio name='rdAction" & intLoop & "' id='rdAction" & intLoop & "' value='" & drPO.Item("pRowID") & "' " & IIf(drPO.Item("pRowID") = strPOItemHdrID, " checked ", "") & " onclick='" & strValue & "' " & IIf(intMode > 0, "", " disabled ") & " />")
                Response.Write("<a class='questext Italic' href='" & strValue & "' />Update</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("</tr>")
            ' ----------------------------------------------------------------------------

            ' ------ Row 2 ---------------------------------------------------------------
            Response.Write("<tr>")
            'Item Description
            Response.Write("<td colspan='4' align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & Trim(drPO.Item("CustomerItemDescr")) & "</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' ----------------------------------------------------------------------------
        End Sub
#End Region

#Region " Display Packing "
        Public Sub DisplayPacking()

            ' ------ Build Container String ----------------------------------------------
            Dim cboString = "[Not Selected]~"
            Dim dtCont As DataTable
            Dim iLoop = 0
            dtCont = dtEDIDtl.DefaultView.ToTable(True, "Container")
            For iLoop = 0 To dtCont.Rows.Count - 1
                cboString &= IIf(Not String.IsNullOrEmpty(cboString), "|", "") & Converts.ToString(dtCont.Rows(iLoop)("Container")) & "~" & Converts.ToString(dtCont.Rows(iLoop)("Container"))
            Next
            ' ----------------------------------------------------------------------------

            ' ------ Format Table Header -------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' style='height:22'>")
            Response.Write("<td colspan='7' class='BorderLeftSilver BorderTopSilver BorderBottomWhite questions Bold SmallCaps'>")
            Response.Write("&nbsp;Packing Details&nbsp;")
            Response.Write("</td>")
            Response.Write("<td align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderBottomWhite'>&nbsp;&nbsp;<a href='#Top' class='AncHomePage XXSmall'></a>&nbsp;</td>")
            Response.Write("</tr>")
            ' ----------------------------------------------------------------------------

            ' ------ Format Column Headings ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Sr.</td>")
            Response.Write("<td width='20%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Dimensions</br>(L * W * H)</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>No. of Carton</td>")
            Response.Write("<td width='20%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Carton Series</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>CBM</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Gross Weight</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Net Weight</td>")
            Response.Write("<td width='20%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Container</td>")
            Response.Write("</tr>")

            ' ------ Bind Data -----------------------------------------------------------
            iLoop = 0
            For iLoop = 0 To dtPack.Rows.Count - 1
                Response.Write("<tr>")

                ' Sr.
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTopSilver questions XXSmall'>" & (iLoop + 1))
                Response.Write("<input type='hidden' id='hdInvPackID' value='" & dtPack.Rows(iLoop)("pRowID") & "'>")
                Response.Write("</td>")

                ' Dimensions
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write(Format(Val(dtPack.Rows(iLoop).Item("CarDemLength")), "0.##") & "  x  ")
                Response.Write(Format(Val(dtPack.Rows(iLoop).Item("CarDemWidth")), "0.##") & "  x  ")
                Response.Write(Format(Val(dtPack.Rows(iLoop).Item("CarDemHeight")), "0.##"))
                Response.Write("</td>")

                ' No. of Carton
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write(Format(Val(dtPack.Rows(iLoop).Item("NoofCarton")), "0"))
                Response.Write("</td>")

                ' Carton Series
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write(Replace(Trim(dtPack.Rows(iLoop).Item("PerCartonSeries")), "'", "&#39;"))
                Response.Write("</td>")

                ' CBM
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write(Format(Val(dtPack.Rows(iLoop).Item("CBMPerCarton")), "0.###"))
                Response.Write("</td>")

                ' Gross Weight
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write(Format(Val(dtPack.Rows(iLoop).Item("GrossWtPerCarton")), "0.###"))
                Response.Write("</td>")

                ' Net Weight
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write(Format(Val(dtPack.Rows(iLoop).Item("NetWtPerCarton")), "0.###"))
                Response.Write("</td>")

                ' Container
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTopSilver questions XXSmall'>")
                'Response.Write(FrontObject.BuildHTMLCombo(cboString, "cboContainer", dtPack.Rows(iLoop).Item("Container"), "", iComboCount))
                Response.Write("<input type='text' id='txtInvPackContainer' value='" & Trim(dtPack.Rows(iLoop)("Container")) & "'/>")
                Response.Write("</td>")

                Response.Write("</tr>")
            Next
            ' ----------------------------------------------------------------------------
        End Sub
#End Region

#Region " Display Pack Details "
        Public Sub DisplayPackDetails()
            If dtInvHdr.Rows.Count < 1 Then Exit Sub

            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontCommon.FormContentShow.Expand 'FrontObject.GetFormConfig(dtFormConfig, "PackagingDetails")
            ' == Put Table Title ======================================================================================
            Response.Write("<table name='exHdrPackagingDetails' id='exHdrPackagingDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "PackagingDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPackagingDetails' id='exImgPackagingDetails' />")
            Response.Write("&nbsp;<a id='PackagingDetails' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "PackagingDetails" & Chr(34) & ")'>")
            Response.Write("Packing Details")
            If dtPack.Rows.Count > 0 Then Response.Write(" [" & Format(dtPack.Rows.Count, "##,##0") & "]")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' colspan='1' align='left' valign='middle' class='BorderTopSilver Bold SmallCap'></td>")
            Response.Write("<td id='exPackagingDetails' name='exPackagingDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightWhite questions'>")
            'If intMode <> 0 And cboLR.Items.Count > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:callSubmit(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ",0)'/>")
            If intMode <> 0 And blnShowPackDetails Then
                Response.Write("<input name='btnAddPack' id='btnAddPack' class='InputButton AncHomePage XXSmall' type='button' value='Add' onclick='javascript:InvoicePackDetails_AddRow(" & Chr(34) & blnItemRelation.ToString() & Chr(34) & ", 2)' style='width: 40px; height:20px' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'></a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "PackagingDetails" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'> </td>")
            Response.Write("</tr>")
            ' =========================================================================================================
            Response.Write("<tr id='exPackagingDetails' name='exPackagingDetails' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            If blnShowPackDetails Then
                ' -- HTC ----------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td " & IIf(IsPackingApplicable And intMode > 0, "width='98%' colspan='8'", "width='100%' colspan='9'") & "' valign='top' class='BorderLeftSilver BorderRightSilver silver '>")
                Response.Write("<table id='InvoicePackDetails_Table' name='InvoicePackDetails_Table' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver'></table>")
                Response.Write("</td>")
                If IsPackingApplicable And intMode > 0 Then
                    Response.Write("<td width='2%' valign='top' align='center' class='BorderTopSilver'>")
                    Response.Write("<input type='button' disabled id='btnInvoicePackDetails_Shuffle_Top' name='btnInvoicePackDetails_Shuffle_Top' onclick='InvoicePackDetails_ShuffleRow('" + blnItemRelation.ToString + "',-100)' value='Top' class='InputButtonBorder XXSmall' style='width:60px;margin-left:2px;margin-right:2px' />")
                    Response.Write("<span class='FourPX'><br /><br /></span>")
                    Response.Write("<input type='button' disabled id='btnInvoicePackDetails_Shuffle_Up' name='btnInvoicePackDetails_Shuffle_Up' onclick='InvoicePackDetails_ShuffleRow('" + blnItemRelation.ToString + "',-1)' value='Up' class='InputButtonBorder XXSmall' style='width:60px;margin-left:2px;margin-right:2px' />")
                    Response.Write("<span class='FourPX'><br /><br /></span>")
                    Response.Write("<input type='button' disabled id='btnInvoicePackDetails_Shuffle_Dn' name='btnInvoicePackDetails_Shuffle_Dn' onclick='InvoicePackDetails_ShuffleRow('" + blnItemRelation.ToString + "',1)' value='Down' class='InputButtonBorder XXSmall' style='width:60px;margin-left:2px;margin-right:2px' />")
                    Response.Write("<span class='FourPX'><br /><br /></span>")
                    Response.Write("<input type='button' disabled id='btnInvoicePackDetails_Shuffle_Last' name='btnInvoicePackDetails_Shuffle_Last' onclick='InvoicePackDetails_ShuffleRow('" + blnItemRelation.ToString + "',100)' value='Last' class='InputButtonBorder XXSmall' style='width:60px;margin-left:2px;margin-right:2px' />")
                    Response.Write("<span class='FourPX'><br /><br /></span>")
                    Response.Write("<input type='button' disabled id='btnInvoicePackDetails_Shuffle_MoveTo' name='btnInvoicePackDetails_Shuffle_MoveTo' onclick='InvoicePackDetails_ShuffleRow('" + blnItemRelation.ToString + "',0)' value='Move To...' class='InputButtonBorder XXSmall' style='width:60px;margin-left:2px;margin-right:2px' />")

                    Response.Write("</td>")
                End If
                Response.Write("</tr>")
            End If

            Dim dblTCBM, dblTGrossWt, dblTNetWt, dblValue As Double
            Dim intDirty, dblTCarton As Integer

            dblTCarton = FrontObject.ComputeDataTable(dtPack, "SUM(NoOfCarton)", "1=1")
            dblTCBM = FrontObject.ComputeDataTable(dtPack, "SUM(TotalCBM)", "1=1")
            dblTGrossWt = FrontObject.ComputeDataTable(dtPack, "SUM(TotalGrossWt)", "1=1")
            dblTNetWt = FrontObject.ComputeDataTable(dtPack, "SUM(TotalNetWt)", "1=1")

            ' -- Carton Dimension & Carton Series ------------------------------------------------------
            Response.Write("<tr>")
            If blnShowPackDetails Then
                Response.Write("<td nowrap align='left'  valign='middle' width='1%' nowrap class='BorderLeftSilver BorderTop BorderRight '>")
                Response.Write("&nbsp;Carton Dimensions† are in&nbsp;&nbsp;</td>")
                Response.Write("<td nowrap align='left' colspan='3' valign='middle' width='47%' nowrap class='BorderTop BorderRight '>")
                Response.Write(FrontObject.BuildHTMLRadioList("cms~0|inches~1", "BoxDimnUnit", Val(dtInvHdr.Rows(0).Item("BoxDimnUnit")), intMode > 0, "", "javascript:InvoicePackDetails_OnDimensionUnitChanged(##VALUE##)", True))
                Response.Write("</td>")

                Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderRight BorderTop '>&nbsp;Carton Series&nbsp;</td>")
                If IsPackingApplicable Then
                    'Response.Write("<td nowrap align='left' colspan='2' valign='middle' width='47%' class='BorderTop'>")
                    'Response.Write("<span class='NinePX'>&nbsp;Prefix&nbsp;</span>")
                    'Response.Write("<input type='text' id='txtCartonSeriesPrefix' name='txtCartonSeriesPrefix' value='" & Trim(dtHdr.Rows(0).Item("CartonSeriesPrefix")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder NinePX' style='width:60px;' />")
                    'Response.Write("<span class='NinePX'>&nbsp;&nbsp;&nbsp;Suffix&nbsp;</span>")
                    'Response.Write("<input type='text' id='txtCartonSeriesSuffix' name='txtCartonSeriesSuffix' value='" & Trim(dtHdr.Rows(0).Item("CartonSeriesSuffix")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder NinePX' style='width:60px;' />")
                    'Response.Write("</td>")
                    'Response.Write("<td width='2%' valign='top' align='right' class='BorderRightSilver BorderTop'>")
                    'If IsPackingApplicable And intMode > 0 Then
                    '    Response.Write("<input type='button' id='btnGenerateCartonSeries' name='btnGenerateCartonSeries' onclick='javascript:InvoicePackDetails_GenerateCartonSeries()' value='Generate' class='InputButtonBorder XXSmall' style='width:60px; margin: 2px 2px 2px 2px' />")
                    'End If
                    'Response.Write("</td>")
                Else
                    Response.Write("<td nowrap align='left' colspan='4' valign='middle' width='51%' class='BorderRightSilver BorderTop'>")
                    Response.Write("<input type='text' id='txtCartonSeries' name='txtCartonSeries' value='" & Trim(dtInvHdr.Rows(0).Item("CartonSeries")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputNoBorder ' style='width:100%;' />")
                    Response.Write("</td>")
                End If
                If IsPackingApplicable And intMode > 0 Then
                    Response.Write("<td width='2%' valign='top' align='center' class=''>&nbsp;</td>")
                End If
            Else
                Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderLeftSilver BorderRight BorderTop '>&nbsp;Carton Series&nbsp;</td>")
                Response.Write("<td nowrap align='left' colspan='7' valign='middle' width='51%' class='BorderRightSilver BorderTop'>")
                Response.Write("<input type='text' id='txtCartonSeries' name='txtCartonSeries' value='" & Trim(dtInvHdr.Rows(0).Item("CartonSeries")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputNoBorder questext2' style='width:100%;' />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            ' -- No. of Cartons, CBM, Gross Weight, & Net Weight ---------------------------------------
            Response.Write("<tr>")
            dblValue = IIf(dtInvHdr.Rows(0).Item("TotalNoCarton") > 0, dtInvHdr.Rows(0).Item("TotalNoCarton"), dblTCarton)
            intDirty = IIf(dtInvHdr.Rows(0).Item("TotalNoCarton") > 0 And dblTCarton > 0 And dtInvHdr.Rows(0).Item("TotalNoCarton") <> dblTCarton, 1, 0)
            Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderLeftSilver BorderTop BorderRight '>&nbsp;Total No. of Cartons&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='23%' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' id='txtTotCarton' name='txtTotCarton' value='" & Format(dblValue, "0") & "' " & _
                " " & IIf(intMode > 0, "onblur='javascript:InvoicePackDetails_OnTotalValueFed(" & Chr(34) & "txtTotCarton" & Chr(34) & ")'", "readonly") & " " & _
                " class='InputNoBorder questext2' style='width:80px;text-align:right; " & IIf(intDirty > 0, "Font-Weight:Bold;", "") & "' />")
            Response.Write("<input type='hidden' id='txtTotCartonOld' name='txtTotCartonOld' value='" & Format(dblTCarton, "0") & "' />")
            Response.Write("<input type='hidden' id='txtTotCartonDirty' name='txtTotCartonDirty' value='" & Format(intDirty, "0") & "' />")
            Response.Write("</td>")

            dblValue = IIf(dtInvHdr.Rows(0).Item("TotalCBM") > 0, dtInvHdr.Rows(0).Item("TotalCBM"), dblTCBM)
            intDirty = IIf(dtInvHdr.Rows(0).Item("TotalCBM") > 0 And dblTCBM > 0 And dtInvHdr.Rows(0).Item("TotalCBM") <> dblTCBM, 1, 0)
            Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderRight BorderTop '>&nbsp;CBM&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='23%' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' id='txtTotCBM' name='txtTotCBM' value='" & Format(dblValue, "0.###") & "' " & _
                " " & IIf(intMode > 0, "onblur='javascript:InvoicePackDetails_OnTotalValueFed(" & Chr(34) & "txtTotCBM" & Chr(34) & ")'", "readonly") & " " & _
                " class='InputNoBorder questext2' style='width:80px;text-align:right; " & IIf(intDirty > 0, "Font-Weight:Bold;", "") & "' />")
            Response.Write("<input type='hidden' id='txtTotCBMOld' name='txtTotCBMOld' value='" & Format(dblTCBM, "0.###") & "' />")
            Response.Write("<input type='hidden' id='txtTotCBMDirty' name='txtTotCBMDirty' value='" & Format(intDirty, "0") & "' />")
            Response.Write("</td>")

            dblValue = IIf(dtInvHdr.Rows(0).Item("TotalGrossWt") > 0, dtInvHdr.Rows(0).Item("TotalGrossWt"), dblTGrossWt)
            intDirty = IIf(dtInvHdr.Rows(0).Item("TotalGrossWt") > 0 And dblTGrossWt > 0 And dtInvHdr.Rows(0).Item("TotalGrossWt") <> dblTGrossWt, 1, 0)
            Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderRight BorderTop '>&nbsp;Gross Weight&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='24%' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' id='txtTotGWt' name='txtTotGWt' value='" & Format(dblValue, "0.###") & "' " & _
                " " & IIf(intMode > 0, "onblur='javascript:InvoicePackDetails_OnTotalValueFed(" & Chr(34) & "txtTotGWt" & Chr(34) & ")'", "readonly") & " " & _
                " class='InputNoBorder questext2' style='width:80px;text-align:right; " & IIf(intDirty > 0, "Font-Weight:Bold;", "") & "' />")
            Response.Write("<input type='hidden' id='txtTotGWtOld' name='txtTotGWtOld' value='" & Format(dblTGrossWt, "0.###") & "' />")
            Response.Write("<input type='hidden' id='txtTotGWtDirty' name='txtTotGWtDirty' value='" & Format(intDirty, "0") & "' />")
            Response.Write("</td>")

            dblValue = IIf(dtInvHdr.Rows(0).Item("TotaNetWt") > 0, dtInvHdr.Rows(0).Item("TotaNetWt"), dblTNetWt)
            intDirty = IIf(dtInvHdr.Rows(0).Item("TotaNetWt") > 0 And dblTNetWt > 0 And dtInvHdr.Rows(0).Item("TotaNetWt") <> dblTNetWt, 1, 0)
            Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderRight BorderTop '>&nbsp;Net Weight&nbsp;</td>")
            Response.Write("<td nowrap " & IIf(IsPackingApplicable And intMode > 0, "width='24%' colspan='1'", "width='26%' colspan='2'") & "' align='left' valign='middle' class='BorderRightSilver BorderTop'>")
            Response.Write("<input type='text' id='txtTotNWt' name='txtTotNWt' value='" & Format(dblValue, "0.###") & "' " & _
                " " & IIf(intMode > 0, "onblur='javascript:InvoicePackDetails_OnTotalValueFed(" & Chr(34) & "txtTotNWt" & Chr(34) & ")'", "readonly") & " " & _
                " class='InputNoBorder questext2' style='width:80px;text-align:right; " & IIf(intDirty > 0, "Font-Weight:Bold;", "") & "' />")
            Response.Write("<input type='hidden' id='txtTotNWtOld' name='txtTotNWtOld' value='" & Format(dblTNetWt, "0.###") & "' />")
            Response.Write("<input type='hidden' id='txtTotNWtDirty' name='txtTotNWtDirty' value='" & Format(intDirty, "0") & "' />")
            Response.Write("</td>")
            If blnShowPackDetails And IsPackingApplicable And intMode > 0 Then
                Response.Write("<td width='2%' valign='top' align='center' class=''>&nbsp;</td>")
            End If
            Response.Write("</tr>")

            '' -- Purchase Order CBM & Weight -----------------------------------------------------------
            'If dtPODtl.Rows.Count > 0 Then
            '    Response.Write("<tr>")
            '    Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderLeftSilver BorderTop BorderRight '>&nbsp;Purchase Order CBM&nbsp;</td>")
            '    Response.Write("<td nowrap align='left' valign='middle' colspan='3' width='47%' class='BorderRight BorderTop'>")
            '    Response.Write("<input type='text' id='txtPOCBM' name='txtPOCBM' value='" & Format(Val(dtInvHdr.Rows(0).Item("CBM")), "##,##0.####") & "' readonly class='InputNoBorder questext2' style='width:80px;text-align:right' />")
            '    Response.Write("</td>")

            '    Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderRight BorderTop '>&nbsp;Weight&nbsp;</td>")
            '    Response.Write("<td nowrap align='left' valign='middle' " & IIf(IsPackingApplicable And intMode > 0, "width='49%' colspan='3'", "width='51%' colspan='4'") & "' class='BorderRightSilver BorderTop'>")
            '    Response.Write("<input type='text' id='txtPOCBM' name='txtPOWt' value='" & Format(Val(dtInvHdr.Rows(0).Item("Weight")), "##,##0.####") & "' readonly class='InputNoBorder questext2' style='width:80px;text-align:right' />")
            '    Response.Write("</td>")

            '    If blnShowPackDetails And IsPackingApplicable And intMode > 0 Then
            '        Response.Write("<td width='2%' valign='top' align='center' class=''>&nbsp;</td>")
            '    End If
            '    Response.Write("</tr>")
            'End If
            '' -------------------------------------------------------------------
            Response.Write("</table></td></tr>")
            Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Protected Function BuildClientSideScript_InvoicePackDetails() As String
            If Not blnShowPackDetails Then Return ""

            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "InvoicePackDetails_setVars('" + blnItemRelation.ToString + "',2, " & CommonFxn.User.ScreenType & "," & IIf(IsPackingApplicable, 1, 0) & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtPack.Rows.Count - 1
                strSomeScript &= "InvoicePackDetails_addItem( " _
                    & " '" & blnItemRelation.ToString & "', " _
                    & " '" & Trim(dtPack.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Trim(dtPack.Rows(iLoop).Item("POItemDtlID")) & "', " _
                    & "'" & Trim(dtPack.Rows(iLoop).Item("POItemDtlIDDesc")) & "', " _
                    & " '" & Trim(dtPack.Rows(iLoop).Item("ItemSizeID")) & "', " _
                    & " '" & Trim(dtPack.Rows(iLoop).Item("ItemSizeIDDesc")) & "', " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("CarDemLength")), "0.##") & ", " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("CarDemWidth")), "0.##") & ", " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("CarDemHeight")), "0.##") & ", " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("NoofCarton")), "0") & ", " _
                    & " '" & Replace(Trim(dtPack.Rows(iLoop).Item("PerCartonSeries")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtPack.Rows(iLoop).Item("PerCartonSeries1")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtPack.Rows(iLoop).Item("PerCartonSeries2")), "'", "&#39;") & "', " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("CBMPerCarton")), "0.###") & ", " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("GrossWtPerCarton")), "0.###") & ", " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("NetWtPerCarton")), "0.###") & ", " _
                    & " " & Val(dtPack.Rows(iLoop).Item("RemoveFlag")) & ", " _
                    & " '" & Trim(dtPack.Rows(iLoop).Item("Container")) & "'" _
                    & ");" & vbNewLine
            Next
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            If dtPack.Rows.Count < 1 And intMode > 0 Then strSomeScript &= "InvoicePackDetails_AddRow('" + blnItemRelation.ToString + "',0);" & vbNewLine
            strSomeScript &= "InvoicePackDetails_SetIndex(InvoicePackDetails_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
#End Region

#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            If Not SaveEDIDetails() Then Exit Sub

            LoadDataTables()
            intCloseMe = 0 : intRefresh = 1
        End Sub

        Private Function SaveEDIDetails() As Boolean
            Dim blnHdrDirty, blnItemDirty, blnInvPackDirty As Boolean

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = GetInvHeader()
            blnItemDirty = GetItemDetails()
            blnInvPackDirty = GetPackDetails()    'GetInvPackDetails()
            ' -------------------------------------------------------------------------

            ' -- Server-side Validation -----------------------------------------------
            '       - None -
            ' -------------------------------------------------------------------------

            ' == Save Data ==========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Return False
            End If

            ' -- Save EDI Header ------------------------------------------------------
            If blnHdrDirty Then
                strQry = " Update EDI_DSR0 Set " & _
                    " Master_InvNo = " & IIf(Trim(dtEDIHdr.Rows(0).Item("Master_InvNo")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("Master_InvNo") & "'") & ", " & _
                    " InvNo = " & IIf(Trim(dtEDIHdr.Rows(0).Item("InvNo")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("InvNo") & "'") & ", " & _
                    " " & _
                    " Master_MBL = " & IIf(Trim(dtEDIHdr.Rows(0).Item("Master_MBL")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("Master_MBL") & "'") & ", " & _
                    " MBL = " & IIf(Trim(dtEDIHdr.Rows(0).Item("MBL")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("MBL") & "'") & ", " & _
                    " " & _
                    " Master_VesselName = " & IIf(Trim(dtEDIHdr.Rows(0).Item("Master_VesselName")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("Master_VesselName") & "'") & ", " & _
                    " VesselName = " & IIf(Trim(dtEDIHdr.Rows(0).Item("VesselName")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VesselName") & "'") & ", " & _
                    " " & _
                    " Master_Container = " & IIf(Trim(dtEDIHdr.Rows(0).Item("Master_Container")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("Master_Container") & "'") & ", " & _
                    " Container = " & IIf(Trim(dtEDIHdr.Rows(0).Item("Container")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("Container") & "'") & ", " & _
                    " " & _
                    " Master_ContainerType = " & IIf(Trim(dtEDIHdr.Rows(0).Item("Master_ContainerType")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("Master_ContainerType") & "'") & ", " & _
                    " ContainerType = " & IIf(Trim(dtEDIHdr.Rows(0).Item("ContainerType")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ContainerType") & "'") & ", " & _
                    " ContainerTypeID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("ContainerTypeID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ContainerTypeID") & "'") & ", " & _
                    " " & _
                    " Master_ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("Master_ETD"), intDtFormat), intDtFormat) & ", " & _
                    " ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("ETD"), intDtFormat), intDtFormat) & ", " & _
                    " " & _
                    " Master_ETA = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("Master_ETA"), intDtFormat), intDtFormat) & ", " & _
                    " ETA = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("ETA"), intDtFormat), intDtFormat) & ", " & _
                    " " & _
                    " Master_AWBDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("Master_AWBDate"), intDtFormat), intDtFormat) & ", " & _
                    " AWBDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("AWBDate"), intDtFormat), intDtFormat) & ", " & _
                    " " & _
                    " IsMapped = 0, IsMapped0 = 0, " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Header Information !!")
                    Return False
                End If
            End If
            ' -------------------------------------------------------------------------

            ' -- Save EDI Details -----------------------------------------------------
            If blnItemDirty Then
                If Not SaveItemDetails() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return False
                End If
            End If

            ' -------------------------------------------------------------------------

            ' -- Save EDI Invoice Pack Details ----------------------------------------
            If blnInvPackDirty AndAlso dtInvHdr.Rows.Count > 0 Then
                'If Not SaveInvPack() Then
                If Not SavePackDetails() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Invoice Packing Information !!")
                    Return False
                End If

                ' Update Existing Invoice
                strQry = " Update InvoiceHdr Set " & _
                    " BoxDimnUnit = " & Val(dtInvHdr.Rows(0).Item("BoxDimnUnit")) & ", " & _
                    " TotalNoCarton = " & dtInvHdr.Rows(0).Item("TotalNoCarton") & ", " & _
                    " TotalCBM = " & dtInvHdr.Rows(0).Item("TotalCBM") & ", " & _
                    " TotalGrossWt = " & dtInvHdr.Rows(0).Item("TotalGrossWt") & ", " & _
                    " TotaNetWt = " & dtInvHdr.Rows(0).Item("TotaNetWt") & ", " & _
                    " CartonSeries = '" & Replace(Trim(dtInvHdr.Rows(0).Item("CartonSeries")), "'", "''") & "', " & _
                    " CartonSeriesPrefix = '" & Replace(Trim(dtInvHdr.Rows(0).Item("CartonSeriesPrefix")), "'", "''") & "', " & _
                    " CartonSeriesSuffix = '" & Replace(Trim(dtInvHdr.Rows(0).Item("CartonSeriesSuffix")), "'", "''") & "', " & _
                    " " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & Trim(dtInvHdr.Rows(0).Item("pRowID")) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Invoice Information !!")
                    Return False
                End If
            End If

            ' -------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ' =======================================================================================
            ErrorCode2Msg("")

            ' -- Try to Map -----------------------------------------------------------
            EDIFxn.MapEDIData(Trim(dtEDIHdr.Rows(0).Item("EDIType")), strpRowID, "")
            ' -------------------------------------------------------------------------

            Return True
        End Function

        Public Function SaveItemDetails() As Boolean
            Dim j As Integer
            For j = 0 To dtEDIDtl.Rows.Count - 1
                If dtEDIDtl.Rows(j).Item("recDirty") = 1 Then
                    strQry = " Update EDI_DSR1 set " & _
                        " Master_BuyerPONo = '" & Replace(dtEDIDtl.Rows(j).Item("Master_BuyerPONo"), "'", "''") & "', " & _
                        " BuyerPONo = '" & Replace(dtEDIDtl.Rows(j).Item("BuyerPONo"), "'", "''") & "', " & _
                        " Master_Container = " & IIf(Trim(dtEDIDtl.Rows(j).Item("Master_Container")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("Master_Container") & "'") & ", " & _
                        " Container = " & IIf(Trim(dtEDIDtl.Rows(j).Item("Container")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("Container") & "'") & ", " & _
                        " " & _
                        " Master_ContainerType = " & IIf(Trim(dtEDIDtl.Rows(j).Item("Master_ContainerType")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("Master_ContainerType") & "'") & ", " & _
                        " ContainerType = " & IIf(Trim(dtEDIDtl.Rows(j).Item("ContainerType")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("ContainerType") & "'") & ", " & _
                        " ContainerTypeID = " & IIf(Trim(dtEDIDtl.Rows(j).Item("ContainerTypeID")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("ContainerTypeID") & "'") & ", " & _
                        " " & _
                        " Master_ItemNo = '" & Replace(dtEDIDtl.Rows(j).Item("Master_ItemNo"), "'", "''") & "', " & _
                        " ItemNo = '" & Replace(dtEDIDtl.Rows(j).Item("ItemNo"), "'", "''") & "', " & _
                        " ItemID = " & IIf(Trim(dtEDIDtl.Rows(j).Item("ItemID")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("ItemID") & "'") & ", " & _
                        " Master_Qty = " & dtEDIDtl.Rows(j).Item("Master_Qty") & ", " & _
                        " Qty = " & dtEDIDtl.Rows(j).Item("Qty") & ", " & _
                        " Master_Price = " & dtEDIDtl.Rows(j).Item("Master_Price") & ", " & _
                        " Price = " & dtEDIDtl.Rows(j).Item("Price") & ", " & _
                        " InvoicePODtlID = NULL, " & _
                        " recUser='" & CommonFxn.User.ID & "', recDt=getDate() " & _
                        " Where pRowID = '" & Trim(dtEDIDtl.Rows(j).Item("pRowID")) & "' "

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            Return True
        End Function

        Public Function SaveInvPack_Old() As Boolean
            Dim j As Integer
            For j = 0 To dtPack.Rows.Count - 1
                If dtPack.Rows(j).Item("recDirty") = 1 Then
                    strQry = " Update InvoicePack Set " & _
                        " EDI_Container = '" & Replace(dtPack.Rows(j).Item("Container"), "'", "''") & "' " & _
                        " Where pRowID = '" & Trim(dtPack.Rows(j).Item("pRowID")) & "' "

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            Return True
        End Function

#Region " Get & Save Packing Details "
        Private Function SavePackDetails() As Boolean
            Dim i As Integer
            Dim Qry, strNewID, strNewID1 As String

            For i = 0 To dtPack.Rows.Count - 1
                If Trim(dtPack.Rows(i).Item("pRowID")) = "" Then
                    If Val(dtPack.Rows(i).Item("RemoveFlag")) = 0 Then
                        strNewID = CommonFxn.GenerateNewID("InvoicePack")
                        Qry = "Insert into InvoicePack (pRowID, LocID, InvHdrID, " & _
                            " SeqNo, CarDemLength, CarDemWidth, CarDemheight, NoofCarton, " & _
                            " PerCartonSeries, PerCartonSeries1, PerCartonSeries2, " & _
                            " CBMPerCarton, GrossWtPerCarton, NetWtPerCarton, " & _
                            " recDirty, recEnable, recUser, recAddUser,POItemDtlID,ItemSizeID, EDI_Container) " & _
                            " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & dtInvHdr.Rows(0)("pRowID") & "', " & _
                            " " & dtPack.Rows(i).Item("SeqNo") & ", " & _
                            " " & dtPack.Rows(i).Item("CarDemLength") & ", " & _
                            " " & dtPack.Rows(i).Item("CarDemWidth") & ", " & _
                            " " & dtPack.Rows(i).Item("CarDemheight") & ", " & _
                            " " & dtPack.Rows(i).Item("NoofCarton") & ", " & _
                            " '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries1")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries2")), "'", "''") & "', " & _
                            " " & dtPack.Rows(i).Item("CBMPerCarton") & ", " & _
                            " " & dtPack.Rows(i).Item("GrossWtPerCarton") & ", " & _
                            " " & dtPack.Rows(i).Item("NetWtPerCarton") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "'," & _
                            " '" & dtPack.Rows(i).Item("POItemDtlID") & "'," & _
                            " '" & dtPack.Rows(i).Item("ItemSizeID") & "', " & _
                            " '" & dtPack.Rows(i).Item("Container") & "'" & _
                            ")"

                        If CommonFxn.ExecuteQuery(Qry, strNewID, "Insertion", "Invoice Pack") < 0 Then
                            ErrorCode2Msg("Could not Insert Packing Record!")
                            Return False
                        End If

                        '' ===== Copy InvoicePackPOItemDtl From Asso Invoice ===================
                        'If Trim(strAssiInvID) <> "" Then
                        '    Dim dsTemp1 As DataSet
                        '    Dim dr(), dr1() As DataRow

                        '    ' ----- Check if there is any data that needs to be copied -------                           
                        '    If dtPackPOItemDtl Is Nothing OrElse dtPackPOItemDtl.Rows.Count < 1 Then Continue For
                        '    ' ----------------------------------------------------------------

                        '    Qry = " Select dtl.pRowID As InvdtlID, dtl.InvHdrID, dtl.POItemHdrID, ISNULL(sz.pRowID,'') As SizeDtlID, ISNULL(sz.SizeID,'') As SizeID " & _
                        '        " From InvoicePoDtl dtl" & _
                        '        " Left Join InvoicePOSizeDtl sz On sz.InvPODtlID = dtl.pRowID " & _
                        '        " Where dtl.InvHdrID = '" & strpRowID & "' "
                        '    dsTemp1 = CommonFxn.GetData(Qry)
                        '    If dsTemp1 Is Nothing OrElse dsTemp1.Tables.Count < 1 OrElse dsTemp1.Tables(0).Rows.Count < 1 Then Continue For

                        '    dr = dtPackPOItemDtl.Select("PackID = '" & Trim(dtPackAsso.Rows(i).Item("pRowID")) & "'")
                        '    If dr Is Nothing OrElse dr.Length < 1 Then Continue For

                        '    For j = 0 To dr.Length - 1

                        '        dr1 = dsTemp1.Tables(0).Select("POItemHdrID = '" & Trim(dr(j).Item("POItemHdrID")) & "' And SizeID = '" & Trim(dr(j).Item("SizeID")) & "'")
                        '        If dr1 Is Nothing OrElse dr1.Length < 1 Then Continue For

                        '        strNewID1 = CommonFxn.GenerateNewID("InvoicePackPOItemDtl")
                        '        strQry = " Insert into InvoicePackPOItemDtl ( pRowID, LocID, InvPackHdrID, InvPOItemDtlID, InvPOSizeDtlID, QtyPerCarton, NetWeight, " & _
                        '            " recAdduser, recUser, ColorID, recEnable) " & _
                        '            " Values ( '" & strNewID1 & "', " & _
                        '            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        '            " '" & strNewID & "', " & _
                        '            " '" & Trim(dr1(0).Item("InvdtlID")) & "', " & _
                        '            " " & IIf(Trim(dr1(0).Item("SizeDtlID")) = "", "null", "'" & Trim(dr1(0).Item("SizeDtlID")) & "'") & ", " & _
                        '            " " & Val(dr(j).Item("QtyPerCarton")) & ", " & _
                        '            " " & Val(dr(j).Item("NetWeight")) & " , " & _
                        '            " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                        '            " '" & Trim(dr(j).Item("ColorId")) & "'," & _
                        '            " " & Val(dr(j).Item("recEnable")) & _
                        '            " ) "

                        '        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        '            ErrorCode2Msg("Could not insert the Packing record ")
                        '            Return False
                        '        End If
                        '    Next
                        'End If
                        '' =====================================================================

                    End If
                Else
                    If Val(dtPack.Rows(i).Item("RemoveFlag")) = 0 Then
                        Qry = "Update InvoicePack Set SeqNo = " & dtPack.Rows(i).Item("SeqNo") & ", " & _
                            " POItemDtlID = '" & dtPack.Rows(i).Item("POItemDtlID") & "', " & _
                            " ItemSizeID = '" & dtPack.Rows(i).Item("ItemSizeID") & "', " & _
                            " CarDemLength = " & dtPack.Rows(i).Item("CarDemLength") & ", " & _
                            " CarDemWidth = " & dtPack.Rows(i).Item("CarDemWidth") & ", " & _
                            " CarDemheight = " & dtPack.Rows(i).Item("CarDemheight") & ", " & _
                            " NoofCarton = " & dtPack.Rows(i).Item("NoofCarton") & ", " & _
                            " PerCartonSeries = '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries")), "'", "''") & "', " & _
                            " PerCartonSeries1 = '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries1")), "'", "''") & "', " & _
                            " PerCartonSeries2 = '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries2")), "'", "''") & "', " & _
                            " CBMPerCarton = " & dtPack.Rows(i).Item("CBMPerCarton") & ", " & _
                            " GrossWtPerCarton = " & dtPack.Rows(i).Item("GrossWtPerCarton") & ", " & _
                            " NetWtPerCarton = " & dtPack.Rows(i).Item("NetWtPerCarton") & ", " & _
                            " EDI_Container = '" & dtPack.Rows(i).Item("Container") & "', " & _
                            " recEnable = 1, recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & dtPack.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtPack.Rows(i).Item("pRowID"), "Updation of Packing", "Invoice Pack") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update Packing record!")
                            Return False
                        End If
                    Else
                        Qry = "Delete InvoicePack " & _
                            " Where pRowID='" & dtPack.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtPack.Rows(i).Item("pRowID"), "Deletion of Packing", "Invoice Pack") < 0 Then
                            ErrorCode2Msg("Could not Delete Packing record!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function

        Private Function GetPackDetails() As Boolean
            Dim drPackDetail(), drPackNew As DataRow
            Dim arrPack(), arrRowPack() As String
            Dim intCount As Integer
            Dim blnDirty As Boolean

            If Trim(Request("hdInvoicePackDetails_Save")) = "" Then Return False
            arrRowPack = Split(Trim(Request("hdInvoicePackDetails_Save")), "|~!")
            If IsNothing(arrRowPack) Then Return False
            'If blnGMaxModification And Trim(strAssiInvID) <> "" Then dtPack.Rows.Clear()
            For intCount = 0 To arrRowPack.Length - 1
                arrPack = Split(arrRowPack(intCount), "!~|")
                If arrPack.Length < 13 Then ReDim Preserve arrRowPack(12)

                drPackDetail = dtPack.Select("pRowID='" & Trim(arrPack(0)) & "'")
                If blnItemRelation Then
                    If drPackDetail.Length = 0 Then
                        drPackNew = dtPack.NewRow()
                        drPackNew.Item("pRowID") = ""
                        drPackNew.Item("POItemDtlID") = Trim(arrPack(1))
                        drPackNew.Item("ItemSizeID") = Trim(arrPack(2))
                        drPackNew.Item("CarDemLength") = Val(arrPack(3))
                        drPackNew.Item("CarDemWidth") = Val(arrPack(4))
                        drPackNew.Item("CarDemheight") = Val(arrPack(5))
                        drPackNew.Item("NoofCarton") = Val(arrPack(6))
                        drPackNew.Item("PerCartonSeries") = Trim(arrPack(7))
                        drPackNew.Item("PerCartonSeries1") = Trim(arrPack(8))
                        drPackNew.Item("PerCartonSeries2") = Trim(arrPack(9))
                        drPackNew.Item("CBMPerCarton") = Val(arrPack(10))
                        drPackNew.Item("GrossWtPerCarton") = Val(arrPack(11))
                        drPackNew.Item("NetWtPerCarton") = Val(arrPack(12))
                        drPackNew.Item("SeqNo") = Val(arrPack(13))
                        drPackNew.Item("RemoveFlag") = Val(arrPack(14))
                        drPackNew.Item("Container") = Trim(arrPack(15))

                        dtPack.Rows.Add(drPackNew)
                        blnDirty = True
                    Else
                        If drPackDetail(0).Item("POItemDtlID") <> Trim(arrPack(1)) _
                                Or drPackDetail(0).Item("ItemSizeID") <> Trim(arrPack(2)) _
                                Or drPackDetail(0).Item("CarDemLength") <> Val(arrPack(3)) _
                               Or drPackDetail(0).Item("CarDemWidth") <> Val(arrPack(4)) _
                                Or drPackDetail(0).Item("CarDemheight") <> Val(arrPack(5)) _
                                Or drPackDetail(0).Item("NoofCarton") <> Val(arrPack(6)) _
                                Or drPackDetail(0).Item("PerCartonSeries") <> Trim(arrPack(7)) _
                                Or drPackDetail(0).Item("PerCartonSeries1") <> Trim(arrPack(8)) _
                                Or drPackDetail(0).Item("PerCartonSeries2") <> Trim(arrPack(9)) _
                                Or drPackDetail(0).Item("CBMPerCarton") <> Val(arrPack(10)) _
                                Or drPackDetail(0).Item("GrossWtPerCarton") <> Val(arrPack(11)) _
                                Or drPackDetail(0).Item("NetWtPerCarton") <> Val(arrPack(12)) _
                                Or drPackDetail(0).Item("SeqNo") <> Val(arrPack(13)) _
                                Or drPackDetail(0).Item("RemoveFlag") <> Val(arrPack(14)) _
                                Or drPackDetail(0).Item("Container") <> Trim(arrPack(15)) Then

                            drPackDetail(0).Item("POItemDtlID") = Trim(arrPack(1))
                            drPackDetail(0).Item("ItemSizeID") = Trim(arrPack(2))
                            drPackDetail(0).Item("CarDemLength") = Val(arrPack(3))
                            drPackDetail(0).Item("CarDemWidth") = Val(arrPack(4))
                            drPackDetail(0).Item("CarDemheight") = Val(arrPack(5))
                            drPackDetail(0).Item("NoofCarton") = Val(arrPack(6))
                            drPackDetail(0).Item("PerCartonSeries") = Trim(arrPack(7))
                            drPackDetail(0).Item("PerCartonSeries1") = Trim(arrPack(8))
                            drPackDetail(0).Item("PerCartonSeries2") = Trim(arrPack(9))
                            drPackDetail(0).Item("CBMPerCarton") = Val(arrPack(10))
                            drPackDetail(0).Item("GrossWtPerCarton") = Val(arrPack(11))
                            drPackDetail(0).Item("NetWtPerCarton") = Val(arrPack(12))
                            drPackDetail(0).Item("SeqNo") = Val(arrPack(13))
                            drPackDetail(0).Item("RemoveFlag") = Val(arrPack(14))
                            drPackDetail(0).Item("Container") = Trim(arrPack(15))
                            blnDirty = True
                        End If
                    End If
                Else
                    If drPackDetail.Length = 0 Then
                        drPackNew = dtPack.NewRow()
                        drPackNew.Item("pRowID") = ""
                        drPackNew.Item("CarDemLength") = Val(arrPack(1))
                        drPackNew.Item("CarDemWidth") = Val(arrPack(2))
                        drPackNew.Item("CarDemheight") = Val(arrPack(3))
                        drPackNew.Item("NoofCarton") = Val(arrPack(4))
                        drPackNew.Item("PerCartonSeries") = Trim(arrPack(5))
                        drPackNew.Item("PerCartonSeries1") = Trim(arrPack(6))
                        drPackNew.Item("PerCartonSeries2") = Trim(arrPack(7))
                        drPackNew.Item("CBMPerCarton") = Val(arrPack(8))
                        drPackNew.Item("GrossWtPerCarton") = Val(arrPack(9))
                        drPackNew.Item("NetWtPerCarton") = Val(arrPack(10))
                        drPackNew.Item("SeqNo") = Val(arrPack(11))
                        drPackNew.Item("RemoveFlag") = Val(arrPack(12))
                        drPackNew.Item("Container") = Trim(arrPack(13))
                        dtPack.Rows.Add(drPackNew)
                        blnDirty = True
                    Else
                        If drPackDetail(0).Item("CarDemLength") <> Val(arrPack(1)) _
                                Or drPackDetail(0).Item("CarDemWidth") <> Val(arrPack(2)) _
                                Or drPackDetail(0).Item("CarDemheight") <> Val(arrPack(3)) _
                                Or drPackDetail(0).Item("NoofCarton") <> Val(arrPack(4)) _
                                Or drPackDetail(0).Item("PerCartonSeries") <> Trim(arrPack(5)) _
                                Or drPackDetail(0).Item("PerCartonSeries1") <> Trim(arrPack(6)) _
                                Or drPackDetail(0).Item("PerCartonSeries2") <> Trim(arrPack(7)) _
                                Or drPackDetail(0).Item("CBMPerCarton") <> Val(arrPack(8)) _
                                Or drPackDetail(0).Item("GrossWtPerCarton") <> Val(arrPack(9)) _
                                Or drPackDetail(0).Item("NetWtPerCarton") <> Val(arrPack(10)) _
                                Or drPackDetail(0).Item("SeqNo") <> Val(arrPack(11)) _
                                Or drPackDetail(0).Item("RemoveFlag") <> Val(arrPack(12)) _
                                Or drPackDetail(0).Item("Container") <> Trim(arrPack(13)) Then
                            drPackDetail(0).Item("CarDemLength") = Val(arrPack(1))
                            drPackDetail(0).Item("CarDemWidth") = Val(arrPack(2))
                            drPackDetail(0).Item("CarDemheight") = Trim(arrPack(3))
                            drPackDetail(0).Item("NoofCarton") = Val(arrPack(4))
                            drPackDetail(0).Item("PerCartonSeries") = Trim(arrPack(5))
                            drPackDetail(0).Item("PerCartonSeries1") = Trim(arrPack(6))
                            drPackDetail(0).Item("PerCartonSeries2") = Trim(arrPack(7))
                            drPackDetail(0).Item("CBMPerCarton") = Val(arrPack(8))
                            drPackDetail(0).Item("GrossWtPerCarton") = Val(arrPack(9))
                            drPackDetail(0).Item("NetWtPerCarton") = Val(arrPack(10))
                            drPackDetail(0).Item("SeqNo") = Val(arrPack(11))
                            drPackDetail(0).Item("RemoveFlag") = Val(arrPack(12))
                            drPackDetail(0).Item("Container") = Trim(arrPack(13))
                            blnDirty = True
                        End If
                    End If
                End If
            Next
            Return blnDirty
        End Function

        Private Function AutoSavePackDetails() As Boolean
            Dim i, iVal As Integer
            Dim Qry, strNewID As String

            If Request("txtTotCarton") = 0 And Request("txtTotCBM") = 0 And Request("txtTotGWt") = 0 And Request("txtTotNWt") = 0 Then Return True

            ' -- Clear Packing Details ------------------------------------------------------
            Qry = "Delete InvoicePackPOItemDtl " & _
                " Where InvPackHdrID in (Select InvoicePack.pRowID From InvoicePack " & _
                "                               Where InvoicePack.pRowID = InvoicePackPOItemDtl.InvPackHdrID " & _
                "                                   And InvoicePack.InvHdrID ='" & strpRowID & "' )"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                ErrorCode2Msg("Could not Clear Packing details!")
                Return False
            End If
            Qry = "Delete VesselContainerCartonsDtl " & _
                " Where InvoicePackRowID in (Select InvoicePack.pRowID From InvoicePack " & _
                "                               Where InvoicePack.pRowID = VesselContainerCartonsDtl.InvoicePackRowID " & _
                "                                   And InvoicePack.InvHdrID ='" & strpRowID & "' )"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                ErrorCode2Msg("Could not Clear Packing details!")
                Return False
            End If
            Qry = "Delete InvoicePack " & _
                " Where InvHdrID='" & strpRowID & "'"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                ErrorCode2Msg("Could not Clear Packing details!")
                Return False
            End If
            ' -------------------------------------------------------------------------------

            ' -- Generate Packing Details ---------------------------------------------------
            strNewID = CommonFxn.GenerateNewID("InvoicePack")
            iVal = Val(dtInvHdr.Rows(0).Item("TotalNoCarton"))
            Qry = "Insert into InvoicePack (pRowID, LocID, InvHdrID, " & _
                " SeqNo, CarDemLength, CarDemWidth, CarDemheight, NoofCarton, " & _
                " PerCartonSeries, PerCartonSeries1, PerCartonSeries2, " & _
                " CBMPerCarton, GrossWtPerCarton, NetWtPerCarton, " & _
                " recDirty, recEnable, recUser, recAddUser) " & _
                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strpRowID & "', " & _
                " 1, 0, 0, 0, " & _
                " " & dtInvHdr.Rows(0).Item("TotalNoCarton") & ", " & _
                " '" & Replace(Trim(dtInvHdr.Rows(0).Item("CartonSeries")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtInvHdr.Rows(0).Item("CartonSeriesPrefix")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtInvHdr.Rows(0).Item("CartonSeriesSuffix")), "'", "''") & "', " & _
                " " & IIf(iVal > 0, dtInvHdr.Rows(0).Item("TotalCBM") / IIf(iVal > 0, iVal, 1), 0) & ", " & _
                " " & IIf(iVal > 0, dtInvHdr.Rows(0).Item("TotalGrossWt") / IIf(iVal > 0, iVal, 1), 0) & ", " & _
                " " & IIf(iVal > 0, dtInvHdr.Rows(0).Item("TotaNetWt") / IIf(iVal > 0, iVal, 1), 0) & ", " & _
                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                ErrorCode2Msg("Could not Generate Packing Record!")
                Return False
            End If
            ' -------------------------------------------------------------------------------

            Return True
        End Function
#End Region

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Get Data "
        Private Function GetInvHeader() As Boolean
            Dim blnDirty As Boolean
            Dim strValue As String

            strValue = ""

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "InvID", Trim(Request("hdInvID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "InvNo", Trim(Request("txtInvNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "AWBDate", Trim(Request("txtAWBDt")), blnDirty, "D", intDtFormat)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "AWBNo", Trim(Request("txtAWBNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MBL", Trim(Request("txtMBL")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "Container", Trim(Request("txtContainerHdr")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ETD", Trim(Request("txtETD")), blnDirty, "D", intDtFormat)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ETA", Trim(Request("txtETA")), blnDirty, "D", intDtFormat)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "VesselName", Trim(Request("txtVesselName")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ContainerTypeID", Trim(Request("cboContainerType")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "VendorID", Trim(Request("hdVendorID")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "VendorName", Trim(Request("txtVendor")), blnDirty)

            ' ------ Packaging ------------------------
            If dtInvHdr.Rows.Count > 0 Then
                blnDirty = FrontObject.SetValueToDataRow(dtInvHdr.Rows(0), "BoxDimnUnit", Val(Request("hdBoxDimnUnit")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtInvHdr.Rows(0), "TotalNoCarton", Val(Request("txtTotCarton")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtInvHdr.Rows(0), "TotalCBM", Val(Request("txtTotCBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtInvHdr.Rows(0), "TotalGrossWt", Val(Request("txtTotGWt")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtInvHdr.Rows(0), "TotaNetWt", Val(Request("txtTotNWt")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtInvHdr.Rows(0), "CartonSeries", Trim(Request("txtCartonSeries")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtInvHdr.Rows(0), "CartonSeriesPrefix", Trim(Request("txtCartonSeriesPrefix")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtInvHdr.Rows(0), "CartonSeriesSuffix", Trim(Request("txtCartonSeriesSuffix")), blnDirty)
            End If
            Return blnDirty
        End Function

        Private Function GetItemDetails() As Boolean
            Dim strTemp, arrTemp(), arr() As String
            Dim i As Integer
            Dim dr() As DataRow
            Dim blnItemDirty As Boolean

            strTemp = Trim(Request("hdSaveItemDtl"))
            arrTemp = Split(strTemp, "|~!")

            If Trim(strTemp) = "" Or IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                If Trim(arrTemp(i)) <> "" Then
                    arr = Split(arrTemp(i), "!~|")
                    If arr.Length < 10 Then ReDim Preserve arr(9)

                    dr = dtEDIDtl.Select("pRowID='" & Trim(arr(0)) & "'")
                    If dr.Length > 0 Then
                        'intUserAction = IIf(Trim(arr(6)) = "SKIP", -2, IIf(Trim(arr(6)) = "ADD", 2, 1))

                        dr(0).Item("ItemNo") = Trim(arr(1))
                        dr(0).Item("ItemID") = Split(Trim(arr(2)), "|")(0)
                        dr(0).Item("Qty") = Val(arr(3))
                        dr(0).Item("Price") = Val(arr(4))
                        dr(0).Item("Container") = arr(5)
                        dr(0).Item("BuyerPONo") = arr(6)
                        dr(0).Item("ContainerTypeID") = arr(7)
                        dr(0).Item("recDirty") = 1
                        blnItemDirty = True

                    End If
                End If
            Next
            Return blnItemDirty
        End Function

        Private Function GetInvPackDetails_Old() As Boolean
            Dim strTemp, arrTemp(), arr() As String
            Dim i As Integer
            Dim dr() As DataRow
            Dim blnItemDirty As Boolean

            strTemp = Trim(Request("hdSaveInvPack"))
            arrTemp = Split(strTemp, "|~!")

            If Trim(strTemp) = "" Or IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                If Trim(arrTemp(i)) <> "" Then
                    arr = Split(arrTemp(i), "!~|")
                    If arr.Length < 10 Then ReDim Preserve arr(9)

                    dr = dtPack.Select("pRowID='" & Trim(arr(0)) & "'")
                    If dr.Length > 0 Then
                        dr(0).Item("Container") = Trim(arr(1))
                        dr(0).Item("recDirty") = 1
                        blnItemDirty = True

                    End If
                End If
            Next
            Return blnItemDirty
        End Function
#End Region

#Region " Process - Update Purchase Order "
        Private Sub btnProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick
            If Not SaveEDIDetails() Then Exit Sub
            'If Not UpdatePurchaseOrder() Then Exit Sub

            Dim EDIProc As New EDIUpdatePO(CommonFxn, strOptionID)
            ' ----- Process EDI Data ---------------------------------------------
            If Not EDIProc.ProcessEDIData(dtEDIHdr.Rows(0).Item("EDIType"), strpRowID, "", iWType:=iWorkType) Then
                ErrorCode2Msg(EDIProc.ErrorMessage)
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            LoadDataTables()
            intCloseMe = 0 : intRefresh = 1
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.DSREDIEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("EDIJSJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/EDI/EDIJS.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('DSREDIENTRY', DSREDIEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- Packing Details -------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("InvoicePackDetailsJS", "scripts/InvoicePackDetails.js")
            sbScript.Append(BuildClientSideScript_InvoicePackDetails())
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
