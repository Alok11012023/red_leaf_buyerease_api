Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH
    Partial Class StockReconciliation
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Dim ds As DataSet
        Public dtHdr, dtInItem, dtOutItem As DataTable
        Public strOptionID, strTrxTypeID, strChallanHdrID, strChallanDtlID, strQry, strAuditLog, strVendor, strActivity, strOrderType, strVal1(), strVal2(), strVal11, strVal12, VPOID, strChallanNo As String
        Public intDtFormat, iLoop, SelectPOMesz As Integer
        Public blnFound, blnSaved As Boolean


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

#Region " Load Form "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(StockReconciliation))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            VPOID = Trim(Request("hdPOID"))
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strVendor = Request("hdVendorID")
            strActivity = Request("hdActivityID")
            strOptionID = Trim(Request("OptionID"))
            If Trim(Request("hdChallanHdrID")) <> "" Then strChallanHdrID = Trim(Request("hdChallanHdrID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = 0

            If (IsPostBack) Then
                If Not LoadData() Then
                    ErrorCode2Msg("No Pending Record Found for selected criteria.")
                Else : ErrorCode2Msg()
                End If
            End If

            blnSaved = False
            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")

            Me.Title = "Stock Reconciliation"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean

            Dim strJoin As String
            If (Trim(strVendor) <> "" AndAlso Trim(strActivity) <> "") Then
                strVal1 = strVendor.Split("|")
                strVal2 = strActivity.Split("|")

                If ((Trim(strVal1(1)) = "17" AndAlso Trim(strVal2(1)) = "3") OrElse Trim((strVal1(1)) = "18" AndAlso Trim(strVal2(1)) = "8")) Then
                    blnFound = False
                    Return blnFound
                End If
                strOrderType = IIf(Trim(strVal1(1)) = "17", "PRO", "JWO")
            Else
                blnFound = False
                Return blnFound
            End If

            If (strOrderType = "PRO") Then
                'strJoin = " Join VPOItemDtl VPOItmDtl On VPOItmDtl.VPOHdrID = VPOHdr.pRowID" & _
                '" Join ChallanPODtl poDtl On poDtl.VPOItemDtlID = VPOItmDtl.pRowID ##Where##" & _
                '" Join VPOItemProcess vpoItmPro On vpoItmPro.VPOItemDtlID = VPOItmDtl.VPOItemDtlID"
                strJoin = "  Join VpoItemDtl vMRef on  vMref.VPoHdrId=VPOHdr.pRowID" & _
                    " Join VPOItemProcess vpoItmPro On vpoItmPro.VPOItemDtlID = vMRef.pRowID" & _
                    "  Join VPoRawMaterial VPOItmDtl on  vMref.pRowID=VPOItmDtl.VpoItemDtlId " & _
                   "   Join ChallanPODtl poDtl on poDtl.vpoInputItemDtlID =VPOItmDtl.pRowID  "
            Else
                strJoin = " Join VPOInputMaterialDtl VPOItmDtl On VPOItmDtl.VPOHdrID = VPOHdr.pRowID" & _
                " Join ChallanPODtl poDtl On poDtl.VPOInputItemDtlID = VPOItmDtl.pRowID ##Where##"
            End If
            strJoin = Replace(strJoin, "##Where##", "And poDtl.ChallanDtlID Not In (Select chDtl.pRowID " & _
                  " From ChallanDtl chDtl " & _
                  " Join ChallanHdr chHdr On chHdr.pRowID = chDtl.ChallanHdrID And chHdr.TrxType = '" & IIf(strOrderType = "PRO", "13", "14") & "'" & _
                  " Where chDtl.pRowID = poDtl.ChallanDtlID)")
            ' -- Load Header -----------------------------------------
            If VPOID = "" Then
                strQry = "Select top 1"
            Else
                strQry = "select"
            End If
            strQry += " VPOHdr.pRowID As VPOID,VPOItmDtl.pRowID as VPOItemID ,VPOHdr.VPOTypeID, ISNULL(VPOHdr.IIVPONo,'') As VPONo, VPOHdr.VPODate, VPOHdr.DelvDate, VPOHdr.CompanyID," & _
                " ISNULL(gdCompany.DisplayName,'') As CompanyDescr, VPOHdr.DelvPlace, ISNULL(gdDelvPlace.MainDescr,'') As Del_Place, Convert(DateTime,Null) As TrxDt," & _
                " Convert(DateTime,Null) As StockDt, '' As recType, '' As TrxType, chHdr.ChallanNo As ChallanRefNo, chHdr.pRowID As ChallanRefID," & _
                " chHdr.StockDt As ChallanRefDt, VPOHdr.VendorID, '' As ChallanNo  " & _
                " From VPOHdr VPOHdr" & _
                " " & strJoin & _
                " Join ChallanDtl chDtl On chDtl.pRowID = poDtl.ChallanDtlID" & _
                " Left Join Assoheader gdCompany on gdCompany.pRowID = VPOHdr.CompanyID" & _
                " Left Join GenMst gdDelvPlace On gdDelvPlace.pGenRowID = VPOHdr.DelvPlace And gdDelvPlace.GenID = '445' " & _
                " Join ChallanHdr chHdr On chHdr.pRowID = chDtl.ChallanHdrID And chHdr.TrxType = " & IIf(strOrderType = "PRO", "23", "24") & _
                " /*And chHdr.pRowID not in ( Select ChallanRefID From ChallanHdr Where ChallanRefID = chHdr.pRowID And TrxType = '" & IIf(strOrderType = "PRO", "13", "14") & "')*/ " & _
                " Where VPOHdr.VPOTypeID = " & IIf(strOrderType = "PRO", "11", "31") & " And VPOHdr.VendorID = '" & Trim(strVal1(0)) & "'" & _
                " And " & IIf(strOrderType = "PRO", "vpoItmPro.ProcessID ", " PActivity") & " = '" & Trim(strVal2(0)) & "' " & _
                " And VPOHdr.Status Not In ('50','65')"

            If (strOrderType = "PRO") Then
                strQry &= " And ISNULL(vMRef.OrderQty,0) > (Select ISNULL(Sum(AcceptedQty),0) from challanPoDtl where VpoItemDtlId= vMRef.pRowID) "
            End If

            If VPOID <> "" Then
                strQry += " And VPOHdr.pRowID= '" & VPOID & "'"
            End If

            strQry += " Order By VPOHdr.DelvDate, VPOHdr.VPODate, VPOHdr.pRowID"
            ds = CommonFxn.GetData(strQry)

            strVal11 = Trim(strVal1(0))
            strVal12 = Trim(strVal2(0))

            dtHdr = ds.Tables(0)
            If dtHdr.Rows.Count < 1 Then
                blnFound = False
                Return False
            End If

            If VPOID <> "" Then
                SelectPOMesz = 0
            Else
                SelectPOMesz = dtHdr.Rows.Count()
            End If



            '----- Load Combo (Store) -------------------------------------------------
            strQry = " pGenRowID in (Select ur.ExtraParam From UserRight ur " & _
                " Where ur.ExtraParam = GenMst.pGenRowID And ur.UserID = '" & CommonFxn.User.ID & "' " & _
                " And ur.OptionID = '" & Trim(Mid(strOptionID, 1, 6)) & "001" & "') And "
            'FrontObject.FillGenDef(cboStores, "445", "", strQry & IIf(dtHdr.Rows(0).Item("VPOTypeID") = "11", "numVal1=1", "numVal1=0"))
            FrontObject.FillGenDef(cboStores, "445")

            ''----- Load Item Details ------------------------------------------
            blnFound = LoadItemDetails()

            Return blnFound
        End Function

        Private Function LoadItemDetails() As Boolean
            Dim strVal, strvaldata As String


            If (dtHdr.Rows(0).Item("VPOTypeID") = "31") Then
                '----- Load Input Item List for Job Work Order -----------------
                strQry = "Select t.* From (Select /*chDtl.pRowID As ChallanDtlID,*/ inp.MaterialID As ItemID, ISNULL(inp.UnitID, (Case inp.numVal1 When 0 Then ISNULL(mm.PurchUnitID2, mm.PurchUnitID) Else ISNULL(itm.UnitID,'') End)) As UnitID, " & _
                    " Max(chDtl.StockDt) As IssuedDt, inp.numVal1,InItemDescr = (Case inp.numVal1 When 0 Then ISNULL(mm.ItemDescr,'') Else ISNULL(itm.ItemDescr,'') End), " & _
                    " " & _
                    " UnitDescr = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then" & _
                    " lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else " & _
                    " (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End), " & _
                    " " & _
                    " Isnull((Select Sum(Isnull(CPDTL.Qty,0)) As IssuedQty from ChallanPODTL CPDTL" & _
                    "       Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'')" & _
                    "       Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') And CHdr.TrxType = '24' " & _
                    "       Where Isnull(CPDTL.VPOInputItemDTLID,'') = inp.pRowID),0) As IssuedQty " & _
                    " From VPOInputMaterialDtl inp" & _
                    " Left Join VPOMRPRef On VPOMRPRef.pRowID = inp.VPOMRPRefID" & _
                    " Left Join ChallanPODtl chPODtl On chPODtl.VPOInputItemDtlID = inp.pRowID" & _
                    " Left Join ChallanDtl chDtl On chDtl.pRowID = chPODtl.ChallanDtlID" & _
                    " Left Join ChallanHdr hdr On hdr.pRowID = chDtl.ChallanHdrID And hdr.TrxType = '24' " & _
                    " Left Join ItemMst itm On itm.pRowID = inp.MaterialID" & _
                    " Left Join vwMaterialMst mm On mm.pRowID = inp.MaterialID" & _
                    " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = inp.UnitID" & _
                    " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = Case When inp.numVal1=0 Then ISNULL(mm.PurchUnitID2, mm.PurchUnitID) Else ISNULL(itm.UnitID,'') End" & _
                    " Where VPOMRPRefID in (Select pRowID From VPOMRPRef Where VPOHdrID = '" & Trim(VPOID) & "')" & _
                    " Group By inp.pRowID,inp.MaterialID, inp.UnitID,inp.numVal1,mm.PurchUnitID2, mm.PurchUnitID,itm.UnitID, " & _
                    " inp.numVal1, mm.ItemDescr, itm.ItemDescr, gdUnit.pGenRowID, gdUnit.Abbrv, gdUnit.MainDescr " & _
                    " ,gdItmUnit.Abbrv,gdItmUnit.MainDescr ) t Where t.IssuedQty > 0 "
                strQry &= "       " & Chr(253) & "            "

                '------ Load Output Item List for Job Work Order ---------------
                strQry &= " Select out.pRowID As VPOItemDtlID, out.MaterialID As ItemID, " & _
                    " out.Qty - ISNULL((Select Isnull(Sum(chPO.AcceptedQty),0) from challanPoDtl chPO Inner Join ChallanDtl chDtl On chDtl.pRowID = chPO.ChallanDtlID Inner Join ChallanHdr hdr On hdr.pRowID = chDtl.ChallanHdrID And hdr.TrxType = '14' where chPO.VPOInputItemDtlId=out.pRowID),0) As RecQty, ISNULL(out.UnitID, ISNULL(itm.UnitID,'')) As UnitID, out.numVal1," & _
                    " ISNULL(itm.ItemDescr,'') As OutItemDescr, ISNULL(out.ColorID,'') As ColorID, " & _
                    " (Select Top 1 pRowID As SizeID From GenSizeGroupMst Where GenRowID = out.SizeID Order by SeqNo ) As SizeID, " & _
                    " " & _
                    " UnitDescr = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then" & _
                    " lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else " & _
                    " (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End) " & _
                    " " & _
                    " From VPOOutputMaterialDtl out" & _
                    " Left Join VPOMRPRef On VPOMRPRef.pRowID = out.VPOMRPRefID" & _
                    " Left Join ItemMst itm On itm.pRowID = out.MaterialID" & _
                    " Left Join vwMaterialMst mm On mm.pRowID = out.MaterialID" & _
                    " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = out.UnitID" & _
                    " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = Case When out.numVal1=0 Then ISNULL(mm.PurchUnitID2, mm.PurchUnitID) Else ISNULL(itm.UnitID,'') End" & _
                    " Where out.VPOMRPRefID in (Select pRowID From VPOMRPRef Where VPOHdrID = '" & Trim(VPOID) & "') " & _
                    "  And out.Qty - ISNULL((Select Isnull(Sum(chPO.AcceptedQty),0) from challanPoDtl chPO " & _
                    "                       Inner Join ChallanDtl chDtl On chDtl.pRowID = chPO.ChallanDtlID " & _
                    "                       Inner Join ChallanHdr hdr On hdr.pRowID = chDtl.ChallanHdrID And hdr.TrxType = '14' " & _
                    "                       Where chPO.VPOInputItemDtlId=out.pRowID),0) > 0 " & _
                    " Group By out.pRowID,out.MaterialID,out.Qty,out.UnitID,itm.UnitID,out.numVal1,mm.ItemDescr,itm.ItemDescr, " & _
                    " out.ColorID, out.SizeID, gdUnit.pGenRowID, gdUnit.Abbrv, gdUnit.MainDescr, gdItmUnit.Abbrv, gdItmUnit.MainDescr "


            Else
                If (dtHdr.Rows(0).Item("VPOTypeID") = "11") Then
                    '----- Load Input Item List for Process Order ------------------
                    strQry = "Select chDtl.pRowID As ChallanDtlID, vMRef.ItemID, chDtl.Qty As IssuedQty, chDtl.StockDt As IssuedDt, vMRef.ProwID As OutItemID, " & _
                        " ISNULL(vMRef.PurUnit, ISNULL(mm.PurchUnitID2, mm.PurchUnitID)) AS UnitID, ISNULL(mm.ItemDescr,'') As InItemDescr," & _
                        " " & _
                        " UnitDescr = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then" & _
                        " lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else " & _
                        " (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End) " & _
                        " " & _
                        " From VPOItemDtl vMRef" & _
                        " Join VPOItemProcess vpoItmPro On vpoItmPro.VPOItemDtlID = vMRef.prowID   " & _
                        " Join VPoRawMaterial VPORMAt on  VPORMAt.VpoItemDtlId= vMref.pRowID " & _
                        " Join ChallanPODtl chPODtl On chPODtl.vpoInputItemDtlID =VPORMAt.pRowID " & _
                        " Join ChallanDtl chDtl On chDtl.pRowID = chPODtl.ChallanDtlID" & _
                        " Left Join vwMaterialMst mm On mm.pRowID = VPORMAt.RMaterialID" & _
                        " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = vMref.PurUnit" & _
                        " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = ISNULL(mm.PurchUnitID2, mm.PurchUnitID) " & _
                        " Where vMRef.VPOHdrID  = '" & Trim(VPOID) & "' "
                    strQry &= "       " & Chr(253) & "            "
                Else
                    '----- Load Input Item List for Process Order ------------------
                    strQry = "Select chDtl.pRowID As ChallanDtlID, vpoDtl.ItemID, chDtl.Qty As IssuedQty, chDtl.StockDt As IssuedDt, vpoDtl.VPOItemDtlID As OutItemID, " & _
                        " ISNULL(vpoDtl.PurUnit, ISNULL(mm.PurchUnitID2, mm.PurchUnitID)) AS UnitID, ISNULL(mm.ItemDescr,'') As InItemDescr," & _
                        " " & _
                        " UnitDescr = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then" & _
                        " lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else " & _
                        " (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End) " & _
                        " " & _
                        " From VPOItemDtl vpoDtl" & _
                        " Join ChallanPODtl chPODtl On chPODtl.VPOItemDtlID = vpoDtl.pRowID" & _
                        " Join ChallanDtl chDtl On chDtl.pRowID = chPODtl.ChallanDtlID" & _
                        " Left Join vwMaterialMst mm On mm.pRowID = vpoDtl.ItemID" & _
                        " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = vpoDtl.PurUnit" & _
                        " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = ISNULL(mm.PurchUnitID2, mm.PurchUnitID) " & _
                        " Where vpoDtl.VPOHdrID  = '" & Trim(VPOID) & "' And vpoDtl.VPOItemDtlID Is Not Null"
                    strQry &= "       " & Chr(253) & "            "
                End If
                '----- Load Output Item List for Process Order -----------------
                strQry &= "Select vpoDtl.pRowID As VPOItemDtlID, vpoDtl.ItemID, ISNULL(mm.ItemDescr,'') As OutItemDescr, ISNULL(vpoDtl.PurUnit, ISNULL(mm.PurchUnitID2, mm.PurchUnitID)) AS UnitID, " & _
                    " vpoDtl.OrderQty - (Select ISNULL(Sum(AcceptedQty),0) from challanPoDtl Where VpoItemDtlId= vpoDtl.pRowID) As RecQty, " & _
                    " ISNULL(gdUnit.MainDescr,'') As UnitDescr, ISNULL(vpoDtl.ColorID,'') As ColorID, ISNULL(vpoDtl.SizeID,'') As SizeID, " & _
                    " " & _
                    " UnitDescr = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then" & _
                    " lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else " & _
                    " (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End), " & _
                    " Isnull(mm.numval2,0) As IsSize " & _
                    " " & _
                    " From VPOItemDtl vpoDtl" & _
                    " Left Join vwMaterialMst mm On mm.pRowID = vpoDtl.ItemID" & _
                    " Left Join GenMst gdUnit On gdUnit.pGenRowID = vpoDtl.PurUnit" & _
                    " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = ISNULL(mm.PurchUnitID2, mm.PurchUnitID) " & _
                    " Where vpoDtl.VPOHdrID  = '" & Trim(VPOID) & "' And vpoDtl.VPOItemDtlID Is Null " & _
                    " And vpoDtl.OrderQty - ISNULL((Select ISNULL(Sum(AcceptedQty),0) from challanPoDtl where VpoItemDtlId= vpoDtl.pRowID),0) > 0"
            End If

            ds = CommonFxn.GetData(strQry)
            dtInItem = ds.Tables(0)

            If VPOID = "" Then

            Else
                If (strOrderType = "PRO") Then
                    For iLoop = 0 To dtInItem.Rows.Count - 1
                        strVal &= IIf(iLoop > 0, ",", "") & "'" & dtInItem.Rows(iLoop).Item("OutItemID") & "'"
                    Next
                    dtOutItem = ds.Tables(1).Select("VPOItemDtlID in (" & strVal & ")").CopyToDataTable()
                Else : dtOutItem = ds.Tables(1)
                End If

                If dtInItem.Rows.Count < 1 OrElse dtOutItem.Rows.Count < 1 Then Return False
            End If

            Return True
        End Function
#End Region

#Region " Display Item Detail "
        Public Sub DisplayItemDetails()
            If VPOID = "" Then

            Else
                Dim iLoop As Integer = 0

                ' -- Print Column Heading -------------------------------------------------
                Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
                Response.Write("<tr class='silver' height='22'>")
                Response.Write("<td colspan='5' align='center' valign='middle' width='50%' class='silver BorderLeftSilver BorderTopSilver BorderBottomWhite BorderRightSilver questext2 Bold'>&nbsp;Input Item</td>")
                Response.Write("<td colspan='" & 6 + IIf(strOrderType = "PRO", 1, 0) & "' align='center' valign='middle' width='50%' class='silver BorderTopSilver BorderBottomWhite BorderRightSilver questext2 Bold '>&nbsp;Output Item</td>")
                Response.Write("</tr>")
                Response.Write("<tr class='silver'>")
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderLeftSilver BorderBottomSilver BorderRightWhite Bold '>&nbsp;Sr. No</td>")
                Response.Write("<td width='15%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold'>&nbsp;Item Description</td>")
                Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold'>&nbsp;Issued Qty.</td>")
                Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold'>&nbsp;Unit</td>")
                Response.Write("<td align='center' valign='middle' class='silver BorderRightSilver BorderBottomSilver Bold'>&nbsp;Issue Date</td>")
                Response.Write("<td nowrap width='1%'align='center' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold '>&nbsp;Sr. No</td>")
                Response.Write("<td width='15%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold'>&nbsp;Item Description</td>")
                Response.Write("<td width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold'>&nbsp;Unit</td>")
                If (strOrderType = "PRO") Then Response.Write("<td width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold'>&nbsp;Width</td>")
                Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold'>&nbsp;Received Qty.</td>")
                Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold'>&nbsp;Physical Qty.")
                Response.Write("<br /><input type='checkbox' id='chkAutoFillPhysicalQty' name='chkAutoFillPhysicalQty' value=1 checked onclick='AutoFillField(this.checked, " & Chr(34) & "txtItemPhysicalQty" & Chr(34) & ", " & Chr(34) & "txtItemQty" & Chr(34) & ", 2)' />")
                Response.Write("</td>")
                Response.Write("<td align='center' valign='middle' class='silver BorderRightSilver BorderBottomSilver Bold'>&nbsp;Accepted Qty.")
                Response.Write("<br /><input type='checkbox' id='chkAutoFillAcceptedQty' name='chkAutoFillAcceptedQty' value=1 checked onclick='AutoFillField(this.checked, " & Chr(34) & "txtItemAcceptedQty" & Chr(34) & "," & Chr(34) & "txtItemPhysicalQty" & Chr(34) & ", 3)' />")
                Response.Write("</td>")
                Response.Write("</tr>")

                ' -- Print Item Details ----------------------------------------------------
                While iLoop < System.Math.Max(dtInItem.Rows.Count, dtOutItem.Rows.Count)
                    Response.Write("<tr>")
                    Response.Write("<td align='center' class='BorderLeftSilver BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                    If iLoop < dtInItem.Rows.Count Then Response.Write(" " & iLoop + 1)
                    Response.Write("</td>")
                    Response.Write("<td class='BorderRightSilver BorderBottomSilver questext2 '>&nbsp;")
                    If iLoop < dtInItem.Rows.Count Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & IIf(strOrderType = "PRO" OrElse dtInItem.Rows(iLoop).Item("numVal1") = 0, "CHLNENTMAT", "CHLNENT") & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='questions'>" & Trim(dtInItem.Rows(iLoop).Item("InItemDescr")) & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td align='center' class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                    If iLoop < dtInItem.Rows.Count Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & IIf(strOrderType = "PRO" OrElse dtInItem.Rows(iLoop).Item("numVal1") = 0, "CHLNENTMAT", "CHLNENT") & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='questions'>" & dtInItem.Rows(iLoop).Item("IssuedQty") & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td align='center' class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                    If iLoop < dtInItem.Rows.Count Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & IIf(strOrderType = "PRO" OrElse dtInItem.Rows(iLoop).Item("numVal1") = 0, "CHLNENTMAT", "CHLNENT") & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='questions'>" & dtInItem.Rows(iLoop).Item("UnitDescr") & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                    If iLoop < dtInItem.Rows.Count Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & IIf(strOrderType = "PRO" OrElse dtInItem.Rows(iLoop).Item("numVal1") = 0, "CHLNENTMAT", "CHLNENT") & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='questions'>" & dtInItem.Rows(iLoop).Item("IssuedDt") & "</a>")
                    Response.Write("</td>")

                    Response.Write("<td align='center' class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                    If iLoop < dtOutItem.Rows.Count Then Response.Write(iLoop + 1)
                    Response.Write("</td>")
                    Response.Write("<td class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                    If iLoop < dtOutItem.Rows.Count Then
                        Response.Write("<input type='checkbox' id='chOutItemInclued_" & iLoop & "' name='chOutItemInclued_" & iLoop & "' value=1 checked />")
                        Response.Write(dtOutItem.Rows(iLoop).Item("OutItemDescr"))
                    End If

                    Response.Write("</td>")
                    Response.Write("<td align='center' class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                    If iLoop < dtOutItem.Rows.Count Then Response.Write(dtOutItem.Rows(iLoop).Item("UnitDescr"))
                    Response.Write("</td>")

                    'Width added by Vivek Singh 25-Jan-2016
                    If (strOrderType = "PRO") Then
                        'Response.Write("</td>")
                        Response.Write("<td align='center' class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;")
                        'If iLoop < dtOutItem.Rows.Count Then Response.Write(dtOutItem.Rows(iLoop).Item("SizeID"))
                        If iLoop < dtOutItem.Rows.Count Then Response.Write("<input type='text' name='txtWidth_" & iLoop & "' id='txtWidth_" & iLoop & "' " _
                         & " value='" & dtOutItem.Rows(iLoop).Item("SizeID") & "' " & IIf(dtOutItem.Rows(iLoop).Item("IsSize") > 0, "", " readOnly ") & "" _
                         & " class='InputNoBorder questext' onblur='checkMoney(this, 0)' " _
                         & " style='width: 90%; text-align:right; background-color: transparent;' />")
                        Response.Write("</td>")
                    End If

                    ' Qty.
                    Response.Write("<td class='BorderRightSilver BorderBottomSilver'>&nbsp;")
                    If iLoop < dtOutItem.Rows.Count Then Response.Write("<input type='text' name='txtItemQty_" & iLoop & "' id='txtItemQty_" & iLoop & "' " _
                         & " value='" & Format(dtOutItem.Rows(iLoop).Item("RecQty"), "0.##") & "' " _
                         & " class='InputNoBorder questext' onchange='CalcQty(" & iLoop & ")'" _
                         & " style='width: 90%; text-align:right; background-color: transparent;' />")
                    Response.Write("</td>")

                    ' Physical Qty.
                    Response.Write("<td class='BorderRightSilver BorderBottomSilver'>&nbsp;")
                    If iLoop < dtOutItem.Rows.Count Then Response.Write("<input type='text' name='txtItemPhysicalQty_" & iLoop & "' id='txtItemPhysicalQty_" & iLoop & "' " _
                        & " value='" & Format(dtOutItem.Rows(iLoop).Item("RecQty"), "0.##") & "' onchange='CalcPhysicalQty(" & iLoop & ")'" _
                        & " class='InputBorder questext' readonly " _
                        & " style='width: 90%; text-align:right; border-width: 0; background-color: transparent;' />")
                    Response.Write("</td>")

                    ' Accepted Qty.
                    Response.Write("<td class='BorderRightSilver BorderBottomSilver'>&nbsp;")
                    If iLoop < dtOutItem.Rows.Count Then Response.Write("<input type='text' name='txtItemAcceptedQty_" & iLoop & "' id='txtItemAcceptedQty_" & iLoop & "' " _
                        & " value='" & Format(dtOutItem.Rows(iLoop).Item("RecQty"), "0.##") & "' onchange='CalcAcceptedQty(" & iLoop & ")'" _
                        & " class='InputBorder questext' readonly " _
                        & " style='width: 90%; text-align:right; border-width: 0; background-color: transparent;' />")
                    Response.Write("</td>")

                    Response.Write("</tr>")
                    iLoop = iLoop + 1
                End While
                Response.Write("<tr><td colspan='" & 11 + IIf(strOrderType = "PRO", 1, 0) & "' class='NinePx'>&nbsp;</td></tr>")
                Response.Write("</table>")
            End If

        End Sub
#End Region

#Region " Save Data "
        Private Sub BtnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick

            If Not blnFound Then Return
            ' == Save Data ==============================================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' -- Save Challan Header --------------------------------------------------
            If Not SaveChallanHeader() Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Update Header Information!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Save Challan Item Details --------------------------------------------

            If Not SavaItemDetails() Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Update Item Information!!")
                Exit Sub
            End If

            ' -------------------------------------------------------------------------
            ' -- Save Challan Ref Details --------------------------------------------

            'If Not SavaRefDetails() Then
            '    CommonFxn.ExecuteQuery("RollBack Tran")
            '    ErrorCode2Msg("Could not Update Item Ref Information!!")
            '    Exit Sub
            'End If

            ' -------------------------------------------------------------------------
            ' ===========================================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            blnFound = False
            blnSaved = True
            'If Not LoadData() Then
            '    ErrorCode2Msg()
            'Else : ErrorCode2Msg()
            'End If

        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal strErr As String = "")
            lblErrorMsg.Text = Trim(strErr)
            lblErrorMsg.Visible = Trim(strErr) <> ""
        End Sub
        Private Function SaveChallanHeader() As Boolean

            ' -- Check if Challan No. is exists ---------------------------------------
            If CommonFxn.CodeGenerationLogic.IsFeedable("41") Then
                strQry = " Select pRowID, TrxDt from ChallanHdr " & _
                    " Where StoreID = '" & Trim(Request("hdToStore")) & "' " & _
                    "       And CompanyID = '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "' " & _
                    "       And FinYearID = '" & CommonFxn.GetFiscalYear(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat), , intDtFormat).Item("FiscalYearID") & "' " & _
                    "       And ChallanNo = '" & Replace(Trim(Request("txtChallanNo")), "'", "''") & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("The " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & " (" & Trim(dtHdr.Rows(0).Item("ChallanNo")) & ") has already being entered " _
                        & "on " & CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("TrxDt"), intDtFormat, True, True) & ". " _
                        & "Cannot save.")
                    Return False
                End If
            End If
            ' -------------------------------------------------------------------------

            FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TrxDt", Trim(Request("txtTrxDt")), True, "D", intDtFormat)
            FrontObject.SetValueToDataRow(dtHdr.Rows(0), "StockDt", Trim(Request("txtStockDt")), True, "D", intDtFormat)

            strChallanHdrID = CommonFxn.GenerateNewID("ChallanHdr")
            If CommonFxn.CodeGenerationLogic.IsFeedable("41") Then
                strChallanNo = Replace(Trim(Request("txtChallanNo")), "'", "''")
            Else : strChallanNo = FrontObject.removeZeros(strChallanHdrID, 3)
            End If
            strQry = "Insert Into ChallanHdr ( pRowID, LocID, StoreID, CompanyID, TrxType, recType, " & _
                " FinYearID, VendorID, StockDt, TrxDt, ChallanNo, ChallanSrNo, " & _
                " ChallanRefNo, ChallanRefDt, ChallanRefID, Remarks, Status, " & _
                " recDirty, recEnable, recUser, recDt, recAddUser, recAddDt, numval1) " & _
                " Values ( '" & Trim(strChallanHdrID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Trim(Request("hdToStore")) & "', " & _
                " '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "', " & _
                " '" & Format(Val(IIf(dtHdr.Rows(0).Item("VPOTypeID") = "11", "13", "14")), "00") & "', " & _
                " 'R', " & _
                " '" & CommonFxn.GetFiscalYear(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat), , intDtFormat).Item("FiscalYearID") & "', " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("VendorID")) & "'") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat), intDtFormat) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TrxDt"), intDtFormat), intDtFormat) & ", " & _
                " '" & strChallanNo & "', " & _
                " 0, " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("ChallanRefNo")), "'", "''") & "', " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat), intDtFormat) & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("ChallanRefID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & "'") & ", " & _
                " '" & Replace(Trim(Request("txtRemarks")), "'", "''") & "', " & _
                " 0, 1, 1, '" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getDate()," & Val(IIf(dtHdr.Rows(0).Item("VPOTypeID") = "11", "0", "1")) & ") "
            'Added Tracking on (CommonFxn.ExecuteQuery) DataAudit by Vivek Singh 22-Jan-2016
            If CommonFxn.ExecuteQuery(strQry, strChallanHdrID, "Insert (From StockReconciliation)", "ChallanHdr") < 0 Then strChallanHdrID = "" : Return False

            If Not CommonFxn.CodeGenerationLogic.GenerateNumber("41", strChallanHdrID) Then strChallanHdrID = "" : Return False

            '-- Get Challan No ------------------------------------------------------------------
            strQry = "Select ChallanNo From ChallanHdr Where pRowID = '" & strChallanHdrID & "'"
            ds = CommonFxn.GetData(strQry)
            strChallanNo = Trim(ds.Tables(0).Rows(0).Item("ChallanNo"))
            Return True
        End Function
        Private Function SavaItemDetails() As Boolean
            Dim intLoop As Integer
            Dim strChallanPODtlID As String
            For intLoop = 0 To dtOutItem.Rows.Count - 1
                If (Request("chOutItemInclued_" & intLoop) = Nothing) Then Continue For
                strChallanDtlID = CommonFxn.GenerateNewID("ChallanDtl")
                strQry = " Insert Into ChallanDtl( pRowID, LocID, ChallanHdrID, ItemID, UnitID, ColorID, SizeID, " & _
                    " Rate, StockDt, Qty, PhysicalQty, AcceptedQty, RejectedQty, PhysicalStockQty, StockQty, " & _
                    " Remarks, recType, recDirty, recEnable, recUser, recDt, recAddUser, recAddDt ) " & _
                    " values ( '" & Trim(strChallanDtlID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strChallanHdrID) & "', '" & Trim(dtOutItem.Rows(intLoop).Item("ItemID")) & "', " & _
                    " " & IIf(Trim(dtOutItem.Rows(intLoop).Item("UnitID")) = "", "null", "'" & Trim(dtOutItem.Rows(intLoop).Item("UnitID")) & "'") & ", " & _
                    " " & IIf(Trim(dtOutItem.Rows(intLoop).Item("ColorID")) = "", "null", "'" & Trim(dtOutItem.Rows(intLoop).Item("ColorID")) & "'") & ", " & _
                    " " & IIf(Trim(dtOutItem.Rows(intLoop).Item("SizeID")) = "", "NULL", "'" & Trim(dtOutItem.Rows(intLoop).Item("SizeID")) & "'") & ", " & _
                    " 0, " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat), intDtFormat) & ", " & _
                    " " & Val(Request("txtItemQty_" & intLoop)) & ", " & _
                    " " & Val(Request("txtItemPhysicalQty_" & intLoop)) & ", " & _
                    " " & Val(Request("txtItemAcceptedQty_" & intLoop)) & ", " & _
                    " " & System.Math.Max(0, (Val(Trim(Request("txtItemPhysicalQty_" & intLoop)) - Val(Trim(Request("txtItemAcceptedQty_" & intLoop)))))) & ", " & _
                    " 0, " & _
                    " 0, " & _
                    " '" & Replace(Trim(Request("txtRemarks")), "'", "&#39;") & "', " & _
                    " 'R', " & _
                    " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate()) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                ''Save Challan VPO Refrence
                'strChallanPODtlID = CommonFxn.GenerateNewID("ChallanPODtl")
                'strQry = " Insert Into ChallanPODtl ( pRowID, LocID, ChallanDtlID, VPOItemDtlID, VPOInputItemDtlID, " & _
                '    " Qty, PhysicalQty, AcceptedQty, " & _
                '    " recDirty, recEnable, recUser, recDt, recAddUser, recAddDt) " & _
                '    " values ( '" & Trim(strChallanPODtlID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                '    " '" & Trim(strChallanDtlID) & "', " & _
                '    " '" & dtOutItem.Rows(intLoop).Item("VPOItemDtlID") & "', " & _
                '    " '" & IIf(strOrderType = "JWO", Trim(dtHdr.Rows(0).Item("VPOItemID")), "NULL") & "', " & _
                '    " " & Val(Request("txtItemQty_" & intLoop)) & ", " & _
                '    " " & Val(Request("txtItemPhysicalQty_" & intLoop)) & ", " & _
                '    " " & Val(Request("txtItemAcceptedQty_" & intLoop)) & ", " & _
                '    " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate()) "
                'If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False


                'Save Challan VPO Refrence
                strChallanPODtlID = CommonFxn.GenerateNewID("ChallanPODtl")
                strQry = " Insert Into ChallanPODtl ( pRowID, LocID, ChallanDtlID, VPOItemDtlID, VPOInputItemDtlID, " & _
                    " Qty, PhysicalQty, AcceptedQty, " & _
                    " recDirty, recEnable, recUser, recDt, recAddUser, recAddDt) " & _
                    " values ( '" & Trim(strChallanPODtlID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strChallanDtlID) & "', " & _
                    " '" & IIf(strOrderType <> "JWO", dtOutItem.Rows(intLoop).Item("VPOItemDtlID"), "NULL") & "', " & _
                    " '" & IIf(strOrderType = "JWO", Trim(dtOutItem.Rows(intLoop).Item("VPOItemDtlID")), "NULL") & "', " & _
                    " " & Val(Request("txtItemQty_" & intLoop)) & ", " & _
                    " " & Val(Request("txtItemPhysicalQty_" & intLoop)) & ", " & _
                    " " & Val(Request("txtItemAcceptedQty_" & intLoop)) & ", " & _
                    " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate()) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            Return True
        End Function
        Private Function SavaRefDetails(ByVal strChallanDtlID As String, ByVal VPOItemDtlID As String) As Boolean
            Dim intLoop As Integer
            Dim strChallanPODtlID As String
            For intLoop = 0 To dtOutItem.Rows.Count - 1
                If (Request("chOutItemInclued_" & intLoop) = Nothing) Then Continue For
                'Save Challan VPO Refrence
                strChallanPODtlID = CommonFxn.GenerateNewID("ChallanPODtl")
                strQry = " Insert Into ChallanPODtl ( pRowID, LocID, ChallanDtlID, VPOItemDtlID, VPOInputItemDtlID, " & _
                    " Qty, PhysicalQty, AcceptedQty, " & _
                    " recDirty, recEnable, recUser, recDt, recAddUser, recAddDt) " & _
                    " values ( '" & Trim(strChallanPODtlID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strChallanDtlID) & "', " & _
                    " '" & IIf(strOrderType <> "JWO", dtOutItem.Rows(intLoop).Item("VPOItemDtlID"), "NULL") & "', " & _
                    " '" & IIf(strOrderType = "JWO", Trim(dtHdr.Rows(0).Item("VPOItemID")), "NULL") & "', " & _
                    " " & Val(Request("txtItemQty_" & intLoop)) & ", " & _
                    " " & Val(Request("txtItemPhysicalQty_" & intLoop)) & ", " & _
                    " " & Val(Request("txtItemAcceptedQty_" & intLoop)) & ", " & _
                    " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate()) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            Return True
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.StockReconciliation,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('STOCKRECONCILIATION', StockReconciliation, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append("//====== Page Load =======================================================" & vbNewLine & vbNewLine)
            sbScript.Append(" function pload() {" & vbNewLine)
            If VPOID = "" Then

            Else
                If (IsPostBack AndAlso blnFound) Then
                    sbScript.Append("   SetValueByID('hdOutItemCount','hidden'," & dtOutItem.Rows.Count & ");")
                End If
            End If

            sbScript.Append(" }" & vbNewLine)

            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)


            sbScript.Append("//====== Save Details ====================================================" & vbNewLine & vbNewLine)

            sbScript.Append("function CallSubmit()  { " & vbNewLine)

            '' ----- Check if Challan No. is feedable & blank ---------------------------------------
            If CommonFxn.CodeGenerationLogic.IsFeedable("41") Then
                sbScript.Append("   if(IsBlank(GetValueByID('txtChallanNo'))) {" & vbNewLine)
                sbScript.Append("       alert('Please specify the " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "');" & vbNewLine)
                sbScript.Append("       SetAttributeByID('txtChallanNo', 'txt', 'focus', '');" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            End If
            '' --------------------------------------------------------------------------------------

            '' ----- Check if Tranx Date is blank ---------------------------------------------------
            sbScript.Append("   if(IsBlank(GetValueByID('txtTrxDt'))) {" & vbNewLine)
            sbScript.Append("       alert('Please specify the Date when the stock should be effected.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtTrxDt', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            '' --------------------------------------------------------------------------------------

            '' ----- Check if Stock Date is blank ---------------------------------------------------
            sbScript.Append("   if(IsBlank(GetValueByID('txtStockDt'))) {" & vbNewLine)
            sbScript.Append("       alert('Please specify the Date when the stock should be effected.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtStockDt', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            '' --------------------------------------------------------------------------------------

            '' ----- Check if Stock Date is later than the Transaction Date -------------------------
            sbScript.Append("   if(compareDate(GetValueByID('txtStockDt'), GetValueByID('txtTrxDt'), " & intDtFormat & ") > 0) {" & vbNewLine)
            sbScript.Append("       alert('Stock date cannot be earlier than the date of transaction.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtTrxDt', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            '' --------------------------------------------------------------------------------------

            sbScript.Append("   SetValueByID('hdToStore','',GetValueByID('cboStores'));")


            sbScript.Append("   if(!SaveItemDetails()) return false;" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function SaveItemDetails() {" & vbNewLine)
            sbScript.Append("   var i, rowcount=1, jItemDtlStr='', jRowSep='|~!', jFldSep='!~|', jQty, jQty0, jQty1, jQty2, jQty3;" & vbNewLine)
            sbScript.Append("   rowcount = getInteger(GetValueByID('hdOutItemCount'));" & vbNewLine)
            sbScript.Append("   if (rowcount == 0) return true;" & vbNewLine)
            sbScript.Append("   for(i = 0; i < rowcount; i++) {" & vbNewLine)
            'sbScript.Append("       if( getNumeric(GetValueByID('hdItemViewMode_'+ i)) < 1) continue;" & vbNewLine)
            sbScript.Append("       // ------ Validate Data ---------------------------------" & vbNewLine)
            sbScript.Append("       jQty = getNumeric(GetValueByID('txtItemQty_' + i));" & vbNewLine)
            sbScript.Append("       jQty1 = getNumeric(GetValueByID('txtItemPhysicalQty_' + i));" & vbNewLine)
            sbScript.Append("       jQty2 = getNumeric(GetValueByID('txtItemAcceptedQty_' + i));" & vbNewLine)
            sbScript.Append("       if(jQty2 > jQty1) {" & vbNewLine)
            sbScript.Append("           alert('Accepted quantity is more than the physical quantity.\n\nCannot proceed with Saving.');" & vbNewLine)
            sbScript.Append("           SetAttributeByID('txtItemAcceptedQty', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       // ------------------------------------------------------" & vbNewLine)
            sbScript.Append("       // ------ Build Row String ------------------------------" & vbNewLine)
            sbScript.Append("       jItemDtlStr += ( IsBlank(jItemDtlStr) ? '' : jRowSep ) " & vbNewLine)
            sbScript.Append("           + GetValueByID('hdItemChallanDtlID_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('hdItemItemID_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('hdItemColorID_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('hdItemViewMode_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('txtItemRate_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('txtItemExpiryDt_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('txtItemStockDt_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('txtItemStockInHand_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + jQty" & vbNewLine)
            sbScript.Append("           + jFldSep + jQty1" & vbNewLine)
            sbScript.Append("           + jFldSep + jQty2" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('txtWidth_' + i);" & vbNewLine)
            sbScript.Append("       // ------------------------------------------------------" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   SetValueByID('hdSaveItem','hidden',jItemDtlStr);" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)


            sbScript.Append("//====== Item Details ====================================================" & vbNewLine & vbNewLine)

            sbScript.Append(" function AutoFillField(chkVal, sFillFld, sFillFrom, execFx) {" & vbNewLine)
            sbScript.Append("   var iLen, objFillFld, objFillFrom;" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdOutItemCount'));" & vbNewLine)
            sbScript.Append("   for(i = 0; i < iLen; i++) {" & vbNewLine)
            'sbScript.Append("       if(getNumeric(GetValueByID('hdItemViewMode_' + i)) > 0) {" & vbNewLine)
            sbScript.Append("           objFillFld = GetObjectByID(sFillFld + '_' + i);" & vbNewLine)
            sbScript.Append("           objFillFrom = GetObjectByID(sFillFrom + '_' + i);" & vbNewLine)
            sbScript.Append("           if(objFillFld != null || objFillFrom != null) {" & vbNewLine)
            sbScript.Append("               if(chkVal) objFillFld.value = objFillFrom.value;" & vbNewLine)
            sbScript.Append("               objFillFld.readOnly = chkVal;" & vbNewLine)
            sbScript.Append("               objFillFld.style.borderwidth = (chkVal ? '0' : '1');" & vbNewLine)
            sbScript.Append("               if(chkVal) objFillFld.style.borderColor =  '';" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("           if(execFx == 1) CalcQty(i);" & vbNewLine)
            sbScript.Append("               else if(execFx == 2) CalcPhysicalQty(i);" & vbNewLine)
            sbScript.Append("                   else if(execFx == 3) CalcAcceptedQty(i);" & vbNewLine)
            'sbScript.Append("       }" & vbNewLine) ' End If
            sbScript.Append("   }" & vbNewLine) ' End For
            sbScript.Append(" }" & vbNewLine) ' End Function

            sbScript.Append(" function CalcQty(jIdx) {" & vbNewLine)
            sbScript.Append("   if(GetObjectByID('txtItemQty_' + jIdx) == null) return;" & vbNewLine)
            sbScript.Append("   var jAutoFillPhysical = GetValueByID('chkAutoFillPhysicalQty','chk');" & vbNewLine)
            sbScript.Append("   SetValueByID('txtItemQty_' + jIdx , 'txt', getNumeric(GetValueByID('txtItemQty_' + jIdx)));" & vbNewLine)
            sbScript.Append("   if (jAutoFillPhysical) {" & vbNewLine)
            sbScript.Append("       SetValueByID('txtItemPhysicalQty_' + jIdx , 'txt', getNumeric(GetValueByID('txtItemQty_' + jIdx)));" & vbNewLine)
            sbScript.Append("       CalcPhysicalQty(jIdx);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function CalcPhysicalQty(jIdx) {" & vbNewLine)
            sbScript.Append("   if(GetObjectByID('txtItemPhysicalQty_' + jIdx) == null) return;" & vbNewLine)
            sbScript.Append("   var jAutoFillAccepted = GetValueByID('chkAutoFillAcceptedQty','chk');" & vbNewLine)
            sbScript.Append("   SetValueByID('txtItemPhysicalQty_' + jIdx , 'txt', getNumeric(GetValueByID('txtItemPhysicalQty_' + jIdx)));" & vbNewLine)
            sbScript.Append("   if(jAutoFillAccepted) {" & vbNewLine)
            sbScript.Append("       SetValueByID('txtItemAcceptedQty_' + jIdx , 'txt', getNumeric(GetValueByID('txtItemPhysicalQty_' + jIdx)));" & vbNewLine)
            sbScript.Append("       CalcAcceptedQty(jIdx);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function CalcAcceptedQty(jIdx)  {" & vbNewLine)
            sbScript.Append("   if(GetObjectByID('txtItemAcceptedQty_' + jIdx) == null) return;" & vbNewLine)
            sbScript.Append("   SetValueByID('txtItemAcceptedQty_' + jIdx , 'txt', getNumeric(GetValueByID('txtItemAcceptedQty_' + jIdx)));" & vbNewLine)
            sbScript.Append("   SetAttributeByID('txtItemAcceptedQty_' + jIdx, 'txt', 'borderColor', ((getNumeric(GetValueByID('txtItemAcceptedQty_' + jIdx)) > getNumeric(GetValueByID('txtItemPhysicalQty_' + jIdx))) ? 'red' : ''))" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub
#End Region
    End Class
End Namespace
