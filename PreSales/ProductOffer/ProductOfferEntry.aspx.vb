Imports C1.Web.UI.Controls.C1Menu
Imports System.Collections.Generic

Namespace BuyerEaseBH

    Partial Class ProductOfferEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public dtHdr, dtFormConfig, dtItem, dtRate As DataTable
        Public DataSet As DataSet
        Public dr() As DataRow

        Public strOptionID, strpRowID, strRemoveStatus, strQry, strCommunityID, strValue, strNewValue, strduplicate, strExistingItem As String
        Public strAuditLog, strsql, strParam, strVal As String
        Public intDtFormat, intMode, intCloseMe, intStatus, intCompos, intOfferPricing, iRateRowCount As Integer
        Public blnRefresh, blnItemDirty, blnCanSave, blnApprove, blnDelete, blnEdit As Boolean


#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub
        Protected WithEvents btnUpdate As System.Web.UI.HtmlControls.HtmlInputButton

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(ProductOfferEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))
            strCommunityID = Trim(Request("CommunityID"))
            intCompos = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51"))
            intOfferPricing = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~41~01"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            ErrorCode2Msg()

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")
            btnCopy.Attributes.Add("onclick", "return callSubmit()")
            'btnRemove.Attributes.Add("onclick", "return ProductOfferAddItem_ItemDelete()")
            btnApprove.Attributes.Add("onclick", "callSubmit();  return confirm('Are you sure to Approve the Product Offer No. " & dtHdr.Rows(0).Item("OfferNo") & "')")
            btnClose.Attributes.Add("onclick", "callSubmit();  return confirm('Are you sure to Close the Product Offer No. " & dtHdr.Rows(0).Item("OfferNo") & "')")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Me.Title = "Product Offer"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("ProductOfferEntry")
            If blnRefresh = True Then
                LoadDataTables()
            End If
            'btnRemove.Visible = Val(dtHdr.Rows(0)("Status")) = 0 And blnDelete
            BuildClientSideScript()
        End Sub

#Region " Form Config - Collapsible Panel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean

            '======== Load Query ==========================================================================
            '-------- Load Header ---------------------------------------------
            strQry = " Select POOfHdr.pRowID, ISNULL(POOfHdr.OfferNo,'') As OfferNo,ISNULL(POOfHdr.OfferSrNo,0) As OfferSrNo, ISNULL(POOfHdr.OfferName,'') As OfferName, " & _
                     " POOfHdr.OfferDt, POOfHdr.OfferValidDt, ISNULL(POOfHdr.CustomerID,'') As CustomerID , ISNULL(POOfHdr.DeptID,'') As DeptID, " & _
                     " ISNULL(POOfHdr.BuyerID,'') as BuyerID,   ISNULL(Buyer.DisplayName,'') As Buyer, " & _
                     " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Dept.MainDescr,'') as Department, ISNULL(POOfHdr.VendorID,'') as VendorID , " & _
                     " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(POOfHdr.MerchID,'') as MerchID,  " & _
                     " ISNULL(POOfHdr.CompanyID,'') As CompanyID,ISNULL(Comp.DisplayName,'') As Company," & _
                     " ISNULL(POOfHdr.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as Team, " & _
                     " ISNULL(COUM.UserName,'') As TeamCoOrdinator,IsNUll( POOfHdr.MRTeam,'') as MRTeam , " & _
                     " ISNULL(umMR.UserName,'') as MR,ISNULL(POOfHdr.OfferRemarks,'') As OfferRemarks, '' As ColorID, " & _
                     " ShowCurrency = (CASE WHEN POOfHdr.ShowCurrency='true' THEN 1 ELSE 0 END), " & _
                     " ShowVendor = (CASE WHEN POOfHdr.ShowVendor='true' THEN 1 ELSE 0 END) , " & _
                     " ISNULL(POOfHdr.CurrencyID,'') as CurrencyID, ISNULL(Curr.MainDescr,'') as Currency, " & _
                     " ISNULL(Curr.Abbrv,'') as CurrencyCode, " & _
                     " ISNULL(POOfHdr.PriceTermID,ISNULL(Cust.PriceTermID,'') ) as PriceTermID, " & _
                     " ISNULL(PurTerm.MainDescr,ISNULL(PurTermC.MainDescr,'')) as PriceTerm,  " & _
                     " ISNULL(POOfHdr.PaymentID, ISNULL(Cust.PayTermID,'')) as PaymentID, " & _
                     " ISNULL(PayTerm.MainDescr,ISNULL(PayTermC.MainDescr,'')) as PaymentTerm, " & _
                     " ISNULL(POOfHdr.SeasonID,'') as SeasonID, ISNULL(Season.MainDescr,'') as Season, " & _
                     " ISNull(DateAdd(ss,2,POOfHdr.recAddDt), getdate()) as recAddDt, " & _
                     " DateAdd(ss,2,POOfHdr.recDt) recDt,  ISNULL(um.UserName,'') As recUserName, " & _
                     " ISNULL(Addum.UserName,'') As recAddUserName, 1 As TeamMode, ISNULL(POOfHdr.Status,0) as Status ," & _
                     " ISNULL(POOfHdr.ShipmentPort,IsNUll(gdPortVenD.MainDescr,'')) as ShipmentPort, " & _
                     " ISNULL(gdPortS.MainDescr,IsNUll(VenAddr.PortofDischargeID,'')) as ShipmentPortDescr, " & _
                     " ISNULL(gdPortD.MainDescr,IsNUll(gdPortCustD.MainDescr,'')) as DischargePortDescr, " & _
                     " ISNULL(POOfHdr.DischargePort,IsNUll(CustAddr.PortofDischargeID,'')) as DischargePort, " & _
                     " ISNULL(POOfHdr.ShipmentDateTerm,ISNULL(Cust.ShipmenttermID,'')) as ShipmentDateTerm, " & _
                     " ISNULL(gdShipmentTerm.MainDescr,ISNULL(gdShipmentTermC.MainDescr,'')) as ShipmentDateTermDescr, " & _
                     " ISNULL(POOfHdr.VendorBankID,'')  as VendorBankID, ISNULL(BankS.DisplayName,'') as VendorBankDescr,ISNULL(POOfHdr.POTypeID,'') as POTypeID,  " & _
                     " (Select Count(*) from Enclosures e2 Where e2.ContextType = '86' And e2.ContextID = POOfHdr.pRowID And e2.IsMandatory = 0) As EnclCount " & _
                     " " & _
                     " From Product_OfferHdr POOfHdr  " & _
                     " Left Join AssoHeader Cust On Cust.pRowID = POOfHdr.CustomerID  " & _
                     " Left Join AssoHeader Ven On Ven.pRowID = POOfHdr.VendorID  " & _
                     " Left Join AssoContact Buyer On Buyer.pRowID = POOfHdr.BuyerID   And Buyer.ContType <= '30' " & _
                     " Left Join AssoHeader Comp On Comp.pRowID = POOfHdr.CompanyID  " & _
                     " Left Join TeamHdr Team On Team.pRowID = POOfHdr.TeamID  " & _
                     " Left Join UserMaster COUM On COUM.pUserID= Team.CoUserID  " & _
                     " Left Join SubTeamHeader umMR on umMR.pRowID = POOfHdr.MRTeam  " & _
                     " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = POOfHdr.DeptID  " & _
                     " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID  " & _
                     " Left Join GenMst PurTerm On PurTerm.pGenRowID = POOfHdr.PriceTermID  And PurTerm.GenID = '165'" & _
                     " Left Join GenMst gdShipmentTerm On gdShipmentTerm.pGenRowID = POOfHdr.ShipmentDateTerm  And gdShipmentTerm.GenID = '160' " & _
                     " Left Join GenMst PayTerm On PayTerm.pGenRowID = POOfHdr.PaymentID  And PayTerm.GenID = '170' " & _
                     " " & _
                     " Left Join GenMst gdPortS On gdPortS.pGenRowID = POOfHdr.ShipmentPort " & _
                     " Left Join AssoAddress BankS On BankS.pRowID = POOfHdr.VendorBankID " & _
                     " Left Join GenMst gdPortD On gdPortD.pGenRowID = POOfHdr.DischargePort " & _
                     " Left Join GenMst Curr On Curr.pGenRowID = POOfHdr.CurrencyID  And Curr.GenID = '180'" & _
                     " Left Join GenMst Season On Season.pGenRowID = POOfHdr.SeasonID  And Season.GenID = '005'" & _
                     " Left Join UserMaster um On um.pUserID = POOfHdr.recUser  " & _
                     " Left Join UserMaster Addum On Addum.pUserID = POOfHdr.recAddUser  " & _
                     " " & _
                     " Left Join AssoAddress CustAddr On CustAddr.AssoID = Cust.pRowID And CustAddr.AddrType = '01' " & _
                     " Left Join GenMst gdPortCustD On gdPortCustD.pGenRowID = CustAddr.PortofDischargeID " & _
                     " Left Join AssoAddress VenAddr On VenAddr.AssoID = Ven.pRowID And VenAddr.AddrType = '01' " & _
                     " Left Join GenMst gdPortVenD On gdPortVenD.pGenRowID = VenAddr.PortofDischargeID " & _
                     " Left Join GenMst gdShipmentTermC On gdShipmentTermC.pGenRowID = Cust.ShipmenttermID And gdShipmentTermC.GenID = '160' " & _
                     " Left Join GenMst PurTermC On PurTermC.pGenRowID = Cust.PriceTermID  And PurTermC.GenID = '165' " & _
                     " Left Join GenMst PayTermC On PayTermC.pGenRowID = Cust.PayTermID  And PayTermC.GenID = '170' " & _
                     " " & _
                     " Where POOfHdr.pRowID =  '" & strpRowID & "' "
            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables.Count > 0 Then
                dtHdr = DataSet.Tables(0)
            End If
            If dtHdr.Rows.Count < 1 Then Return False
            '==============================================================================================

            If IsDBNull(dtHdr.Rows(0).Item("OfferValidDt")) Then dtHdr.Rows(0).Item("OfferValidDt") = Convert.ToDateTime(dtHdr.Rows(0).Item("OfferDt")).AddMonths(Val(CommonFxn.Company.Company.Item("SamplingPriceValidity")))

            '----- Audit Log --------------------------------------------------
            If dtHdr.Rows.Count > 0 Then
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                    strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                End If
            End If
            '------------------------------------------------------------------

            '----- Check Mode -------------------------------------------------
            CheckMode()
            '------------------------------------------------------------------

            '----- Load Item Data ---------------------------------------------
            LoadItemData()

            '-----------------------------------------

            '----- Check Mode -------------------------------------------------
            BuildDocMenu()
            '------------------------------------------------------------------

            Return True
        End Function
        Private Function LoadItemData() As Boolean
            Dim intCount1 As Integer
            Dim dsVendor As DataSet

            strQry = " SELECT ItemDL.pRowID,im.itemNo, ISNULL(im.IntroCode, '') As IntroCode, ISNULL(ItemDL.Particulars,'') as 'Particulars',ISNULL(im.ImageName,'') As Image, ISNULL(ItemDL.Rate,'') as 'Rate', " & _
                     " (case  ISNULL(ItemDL.Qty,0) When 0 then ISNULL(SmplR.ExpOrderQty,'') else ISNULL(ItemDL.Qty,'')end)  as 'Qty',ISNULL(ItemDL.EOQ,'') as 'EOQ', ISNULL(ItemDL.ColorID,'') as 'ColorID', ISNULL(genColor.MainDescr,'') as 'Color'," & _
                     " ISNULL(GenP.NumVal2,0) As IsColor, ISNULL(ItemDL.StyleRefNo,'') as 'StyleRefNo', " & _
                     " ISNULL(dbo.GetSampleRequestID('" & dtHdr.Rows(0).Item("CustomerID") & "',ItemDL.VendorID,im.pRowID),'') as 'SampleRequestID'," & _
                     " ItemDL.StyleID, " & _
                     " 0 As recDirty, 0 as RemoveFlag, " & _
                     " (case ISNULL(ItemDL.Finish,'') When '' then ISNULL(gdTheme.MainDescr ,'') Else ISNULL(ItemDL.Finish,'') End)as Finish, (Case  when ISNULL(ItemDL.InnerQty,1) < 2 then ISNULL( SmplR.IPQty,1) Else  ISNULL(ItemDL.InnerQty,1) End) as InnerQty, (Case  when ISNULL(ItemDL.MasterQty,1)< 2 Then ISNULL(SmplR.OPQTy,1) Else ISNULL(ItemDL.MasterQty,1) End) as MasterQty, ISNULL(ItemDL.CBM,0) as CBM, " & _
                     " ItemDL.Weight,(Case WHEN ISNULL(im.WeightUnit,0) = 0 THEN 'Kgs' ELSE 'Lbs' END)as WeightUnit,ISNULL(ItemDL.Remarks,'') as Remarks, " & _
                     IIf(intCompos < 1, "ISNULL(genCompose.MainDescr,'') as composdescr,", "ISNULL(im.ComposDescr,'') as composdescr,") & _
                     " IsNull(ItemDL.ComposID,'') As ComposID,IsNull(ItemDL.VendorID,'') As VendorID,ISNULL(Ven.DisplayName,'') as Vendor, " & _
                     " Convert(varchar(max),dbo.GetProductOfferPriceListDetailsString(ItemDL.pRowID)) As PriceListDetails " & _
                     " " & _
                     " FROM Product_OfferDtl ItemDL " & _
                     " Inner Join Product_OfferHdr Hdr on Hdr.pRowID=ItemDL.OfferHdrID" & _
                     " Inner Join ItemMst im on im.pRowID=ItemDL.StyleID " & _
                     " Left Join GenMst genColor on genColor.pGenRowID = itemDl.ColorID " & _
                     " Left outer join GenMst GenP On Genp.pGenRowID = im.ProdID And GenP.GenID ='035'" & _
                     " Left Join GenMst genCompose on genCompose.pGenRowID = ItemDL.ComposID " & _
                     " Left join SampleRqstHdr SmplR on SmplR.ProwID=ISNULL(dbo.GetSampleRequestID('" & dtHdr.Rows(0).Item("CustomerID") & "',ItemDL.VendorID,im.pRowID),'') " & _
                     " Left Join GenMst gdTheme On gdTheme.pGenRowID = SmplR.ThemeID " & _
                     " Left Join AssoHeader Ven On Ven.pRowID = ItemDl.VendorID " & _
                     " Where ItemDL.OfferHdrID = '" & strpRowID & "'"

            DataSet = CommonFxn.GetData(strQry)
            dtItem = DataSet.Tables(0)
            strduplicate = "__"
            strExistingItem = "''"
            For intCount1 = 0 To dtItem.Rows.Count - 1
                If Trim(dtItem.Rows(intCount1).Item("VendorID")) = "" And Trim(dtItem.Rows(intCount1).Item("SampleRequestID")) <> "" Then
                    strQry = "Select VendorID,ISNULL(Ven.DisplayName,'') as Vendor " & _
                        " From SampleRqstHdr " & _
                        " Left Join AssoHeader Ven On Ven.pRowID = SampleRqstHdr.VendorID " & _
                        " where SampleRqstHdr.pRowID = '" & Trim(dtItem.Rows(intCount1).Item("SampleRequestID")) & "'"
                    dsVendor = CommonFxn.GetData(strQry)
                    dtItem.Rows(intCount1).Item("VendorID") = Trim(dsVendor.Tables(0).Rows(0)("VendorID"))
                    dtItem.Rows(intCount1).Item("Vendor") = Trim(dsVendor.Tables(0).Rows(0)("Vendor"))

                End If
                strduplicate = strduplicate + dtItem.Rows(intCount1).Item("StyleID") + "__"
                strExistingItem = strExistingItem + "," + "'" + dtItem.Rows(intCount1).Item("StyleID") + "'"
            Next
            Session("Item") = dtItem
            Return True
        End Function

        Private Sub CheckMode()

            ' --------------------------------------------------------------------------------
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            intStatus = Val(Trim(dtHdr.Rows(0)("status")))
            ' --------------------------------------------------------------------------------

            ' ---- Set Header Level Buttons --------------------------------------------------
            btnSubmit.Visible = intStatus = 0 And intMode <> 0 And blnEdit
            btnApprove.Visible = intStatus = 0 And intMode <> 0 And blnApprove
            btnDelete.Visible = intStatus <> 20 And intMode <> 0 And blnDelete
            btnRework.Visible = intStatus <> 0 And intMode <> 0 And blnApprove
            btnClose.Visible = intStatus <> 20 And intStatus <> 65 And intMode <> 0 And blnApprove
            ' --------------------------------------------------------------------------------
        End Sub

        Private Sub BuildDocMenu()

            Dim c1MenuItem As New C1MenuItem
            mnuDocPrint.Items.Clear()
            ' === Build Menu =================================
            ' -------Update Offer ---------------------------
            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' -------Approve Offer --------------------------
            If btnApprove.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Approve", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' -------Copy Offer -----------------------------
            If btnCopy.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Save AS", "javascript:ClickServerSizeButton(" & Chr(34) & btnCopy.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' --------Delete Offer --------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' --------Rework Offer --------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' --------Close --------------------------------
            If btnClose.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' --------Print Offer ---------------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Print", "")
                mnuDocPrint.Items.Add(c1MenuItem)

                FrontObject.CreateChildC1MenuItem(c1MenuItem, 0, "Product Offer", "javascript:jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & "," & Chr(34) & "3" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & Chr(34) & "POFFER" & Chr(34) & "," & Chr(34) & "PRODUCT_OFFER" & Chr(34) & ")")

                FrontObject.CreateChildC1MenuItem(c1MenuItem, 0, "Quotation Sheet", "javascript:ProductOfferAddItem_OpenQuotationSheet(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & "," & Chr(34) & "3" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & Chr(34) & "QSHEET" & Chr(34) & "," & Chr(34) & "QUOTATION_SHEET" & Chr(34) & "," & Chr(34) & dtItem.Select("SampleRequestID <> '' ").Length & Chr(34) & ")")
                'FrontObject.CreateChildC1MenuItem(c1MenuItem, 0, "Quotation Sheet", "javascript:jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & "," & Chr(34) & "3" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & Chr(34) & "QSHEET" & Chr(34) & "," & Chr(34) & "QUOTATION_SHEET" & Chr(34) & ")")
                If intOfferPricing = 1 Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 0, "Product Offer (Multiple Price)", "javascript:jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & "," & Chr(34) & "1" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & Chr(34) & "POFFER" & Chr(34) & "," & Chr(34) & "PRODUCT_OFFER_MULTIPLE" & Chr(34) & ")")
            End If
            ' -----------------------------------------------
            '================================================

            mnuDocPrint.ClickToOpen = CBool(CommonFxn.User.ScreenType)

        End Sub

#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick    '', btnApprove.ServerClick
            Dim blnHdrDirty As Boolean

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = GetPOHeader()
            blnItemDirty = GetItemDetails()
            ' -------------------------------------------------------------------------

            ' -- Server Size Validation -----------------------------------------------
            If Not ServerSideValidation(strpRowID) Then
                blnCanSave = False
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Save Data ------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                blnCanSave = False
                Exit Sub
            End If

            If blnHdrDirty Then
                If Not SavePOOfferHdr(strpRowID) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Product Offer Header!")
                    blnCanSave = False
                    Exit Sub
                End If
            End If

            If blnItemDirty Then
                If Not SaveItem() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Product Offer Details!")
                    blnCanSave = False
                    Exit Sub
                End If
            End If

            ' ------------------------------Save Item Details  ------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            blnRefresh = True
            blnCanSave = True
            LoadDataTables()
        End Sub

        Private Function SavePOOfferHdr(ByVal strPOID As String) As Boolean

            strQry = " Update Product_OfferHdr set " & _
                " OfferNo = '" & dtHdr.Rows(0).Item("OfferNo") & "', " & _
                " OfferName = '" & dtHdr.Rows(0).Item("OfferName") & "', " & _
                " ShipmentPort = " & IIf(Trim(dtHdr.Rows(0).Item("ShipmentPort")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipmentPort") & "'") & ", " & _
                " OfferDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("OfferDt"), intDtFormat), intDtFormat) & ", " & _
                " OfferValidDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("OfferValidDt"), intDtFormat), intDtFormat) & ", " & _
                " ShipmentDateTerm = " & IIf(Trim(dtHdr.Rows(0).Item("ShipmentDateTerm")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipmentDateTerm") & "'") & ", " & _
                " ShowCurrency = " & dtHdr.Rows(0)("ShowCurrency") & ", ShowVendor  = " & dtHdr.Rows(0)("ShowVendor") & ", " & _
                " DischargePort = " & IIf(Trim(dtHdr.Rows(0).Item("DischargePort")) = "", "Null", "'" & dtHdr.Rows(0).Item("DischargePort") & "'") & ", " & _
                " BuyerID = " & IIf(Trim(dtHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                " VendorBankID = " & IIf(Trim(dtHdr.Rows(0).Item("VendorBankID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorBankID") & "'") & ", " & _
                " SeasonID = " & IIf(Trim(dtHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                " CurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                " PriceTermID = " & IIf(Trim(dtHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                " PaymentID = " & IIf(Trim(dtHdr.Rows(0).Item("PaymentID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PaymentID") & "'") & ", " & _
                " OfferRemarks = '" & Trim(dtHdr.Rows(0).Item("OfferRemarks")) & "', " & _
                " recUser = '" & CommonFxn.User.ID & "', recDt=getdate(), " & _
                " VendorID = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & _
                " Where pRowID = '" & strPOID & "'"
            If CommonFxn.ExecuteQuery(strQry, strPOID, "Updation", "Product_OfferHdr") < 0 Then
                strsql = "|" & CommonFxn.ErrObj.ErrorMessage & vbNewLine & strQry & "|"
                Return False
            End If

            Return True
        End Function

        Private Function SaveItem() As Boolean
            Dim strpNewRowID, strQry, strQuery, strNewSRDtlID As String
            Dim intLoop As Integer
            Dim blnSrRate, bNew As Boolean
            Dim dtSR, dtSrRate, dtItemCheck As DataTable

            strQry = "" : strpNewRowID = "" : strQuery = "" : strNewSRDtlID = ""
            blnSrRate = False : bNew = False

            For intLoop = 0 To dtItem.Rows.Count - 1

                'strQry = "select ISNULL(im.ComposId,'') as ComposId, ISNULL(im.ComposDescr,'') as ComposDescr, " & _
                '" ISNULL(CBM,'') As CBM, ISNULL(Weight,0) As Weight " & _
                '" FROM ItemMst im " & _
                '" WHERE im.pRowID ='" & dtItem.Rows(intLoop).Item("StyleID") & "'"

                'DataSet = CommonFxn.GetData(strQry)
                'dtItemCheck = DataSet.Tables(0)

                strQry = "SELECT ISNULL(ColorID,'') AS DefaultColor,ISNULL(ICBM,0) AS ICBM,ISNULL(IWt,0) AS IWt," & _
                    " ISNULL(IPQty,0) AS IPQty,ISNULL(OPQty,0) AS OPQty,ISNULL(CurrencyID,'') AS CurrencyID, " & _
                    " ISNULL(PriceTermID,'') AS PriceTermID,ISNULL(PaymentTermID,'') AS PaymentTermID, " & _
                    " ISNULL(SRRateRowID,'') AS SRRateRowID,ISNULL(CustBuyerID,'') As CustBuyerID ,ISNULL(SeasonID,'') As SeasonID" & _
                    " FROM SampleRqstHdr WHERE pRowID = '" & dtItem.Rows(intLoop).Item("SampleRequestID") & "'"
                DataSet = CommonFxn.GetData(strQry)
                dtSR = DataSet.Tables(0)

                If dtSR.Rows.Count > 0 Then
                    strQuery = ""
                    If Val(dtItem.Rows(intLoop).Item("Rate")) <> 0 Then

                        strQry = "Select * FROM SampleRqstRate " & _
                              " WHERE SRID = '" & dtItem.Rows(intLoop).Item("SampleRequestID") & "' And " & _
                              " QuotedPrice = '" & Val(dtItem.Rows(intLoop).Item("Rate")) & "'"
                        DataSet = CommonFxn.GetData(strQry)
                        dtSrRate = DataSet.Tables(0)

                        If (dtSrRate.Rows.Count < 1) Then
                            strNewSRDtlID = CommonFxn.GenerateNewID("sampleRqstRate")
                            strQry = "Insert Into SampleRqstRate " & _
                                " (pRowID, LocID, SRID, QuotedPrice," & _
                                " recEnable, recDirty, recAddUser, recUser) " & _
                                " Values ('" & Trim(strNewSRDtlID) & "', " & _
                                " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & dtItem.Rows(intLoop).Item("SampleRequestID") & "', " & _
                                " " & Val(dtItem.Rows(intLoop).Item("Rate")) & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry, strNewSRDtlID, "Insertion", "SampleRqstRate") < 0 Then
                                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                                ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                                Return False
                            Else : blnSrRate = True
                            End If
                        ElseIf Trim(dtSR.Rows(0).Item("SRRateRowID")) <> Trim(dtSrRate.Rows(0).Item("pRowID")) Then
                            strNewSRDtlID = Trim(dtSrRate.Rows(0).Item("pRowID"))
                            blnSrRate = True
                        End If
                    End If

                    If Trim(dtSR.Rows(0).Item("DefaultColor")) = "" AndAlso Trim(dtItem.Rows(intLoop).Item("ColorID")) <> "" Then
                        strQuery &= " ColorID = '" & Trim(dtItem.Rows(intLoop).Item("ColorID")) & "'"
                    End If
                    If Val(dtSR.Rows(0).Item("ICBM")) = 0 AndAlso Val(dtItem.Rows(intLoop).Item("CBM")) <> 0 Then
                        If strQuery <> "" Then strQuery &= ","
                        strQuery &= " ICBM = " & dtItem.Rows(intLoop).Item("CBM") & ""
                    End If
                    If Val(dtSR.Rows(0).Item("IWt")) = 0 AndAlso Val(dtItem.Rows(intLoop).Item("Weight")) <> 0 Then
                        If strQuery <> "" Then strQuery &= ","
                        strQuery &= " IWt = " & dtItem.Rows(intLoop).Item("Weight") & ""
                    End If
                    If Val(dtSR.Rows(0).Item("IPQty")) = 0 AndAlso Val(dtItem.Rows(intLoop).Item("InnerQty")) <> 0 Then
                        If strQuery <> "" Then strQuery &= ","
                        strQuery &= " IPQty = " & dtItem.Rows(intLoop).Item("InnerQty") & ""
                    End If
                    If Val(dtSR.Rows(0).Item("OPQty")) = 0 AndAlso Val(dtItem.Rows(intLoop).Item("MasterQty")) <> 0 Then
                        If strQuery <> "" Then strQuery &= ","
                        strQuery &= " OPQty = " & dtItem.Rows(intLoop).Item("MasterQty") & ""
                    End If
                    If Trim(dtSR.Rows(0).Item("CurrencyID")) = "" AndAlso Trim(dtHdr.Rows(0).Item("CurrencyID")) <> "" Then
                        If strQuery <> "" Then strQuery &= ","
                        strQuery &= " CurrencyID = '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'"
                    End If
                    If Trim(dtSR.Rows(0).Item("PriceTermID")) = "" AndAlso Trim(dtHdr.Rows(0).Item("PriceTermID")) <> "" Then
                        If strQuery <> "" Then strQuery &= ","
                        strQuery &= " PriceTermID = '" & Trim(dtHdr.Rows(0).Item("PriceTermID")) & "'"
                    End If
                    If Trim(dtSR.Rows(0).Item("PaymentTermID")) = "" AndAlso Trim(dtHdr.Rows(0).Item("PaymentID")) <> "" Then
                        If strQuery <> "" Then strQuery &= ","
                        strQuery &= " PaymentTermID = '" & Trim(dtHdr.Rows(0).Item("PaymentID")) & "'"
                    End If
                    If blnSrRate Then
                        If strQuery <> "" Then strQuery &= ","
                        strQuery &= " SRRateRowID = '" & Trim(strNewSRDtlID) & "'"
                    End If
                    If Trim(dtSR.Rows(0).Item("CustBuyerID")) = "" AndAlso Trim(dtHdr.Rows(0).Item("BuyerID")) <> "" Then
                        If strQuery <> "" Then strQuery &= ","
                        strQuery &= " CustBuyerID = '" & Trim(dtHdr.Rows(0).Item("BuyerID")) & "'"
                    End If
                    If Trim(dtSR.Rows(0).Item("SeasonID")) = "" AndAlso Trim(dtHdr.Rows(0).Item("SeasonID")) <> "" Then
                        If strQuery <> "" Then strQuery &= ","
                        strQuery &= " SeasonID = '" & Trim(dtHdr.Rows(0).Item("SeasonID")) & "'"
                    End If

                    If strQuery <> "" Then
                        strQry = "Update SampleRqstHdr Set " & strQuery & _
                            " Where pRowID = '" & dtItem.Rows(intLoop).Item("SampleRequestID") & "'"

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                        If Val(Trim(dtItem.Rows(intLoop).Item("IsColor"))) = 1 AndAlso Val(dtSR.Rows(0).Item("DefaultColor")) = 0 AndAlso Val(dtItem.Rows(intLoop).Item("ColorID")) <> 0 Then
                            strQry = "SELECT pROwID,ISNULL(ColorID,'') FROM SampleRqstColor where SRID = '" & dtItem.Rows(intLoop).Item("SampleRequestID") & "'"
                            DataSet = CommonFxn.GetData(strQry)
                            dtSR = DataSet.Tables(0)

                            If (dtSR.Rows.Count > 0) Then
                                strQry = "Update SampleRqstColor Set ColorID = '" & dtItem.Rows(intLoop).Item("ColorID") & "' Where pRowID = '" & dtSR.Rows(0).Item("pROwID") & "'"
                            Else
                                strNewSRDtlID = CommonFxn.GenerateNewID("SampleRqstColor")
                                strQry = "Insert into SampleRqstColor (pRowID, LocID, SRID, ColorID, recAddUser, recUser) " & _
                                    " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                    " '" & dtItem.Rows(intLoop).Item("SampleRequestID") & "', '" & Replace(dtItem.Rows(intLoop).Item("ColorID"), "'", "''") & "', " & _
                                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                            End If
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                                ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                                Return False
                            End If
                        End If
                    End If
                End If
                bNew = False
                If Val(Trim(dtItem.Rows(intLoop).Item("RemoveFlag"))) = 1 Then
                    strQry = "Delete from Product_OfferDtl " & _
                    " where pRowID ='" & Trim(dtItem.Rows(intLoop).Item("pRowId")) & "' and OfferHdrID = '" & strpRowID & "'"

                ElseIf Trim(dtItem.Rows(intLoop).Item("pRowId")) = "" Then
                    strpNewRowID = CommonFxn.GenerateNewID("Product_OfferDtl")
                    bNew = True
                    strQry = "Insert into Product_OfferDtl " & _
                    " (pRowID, LocID, OfferHdrID, Particulars, StyleID, ColorID,SampleRequestID,Qty,Rate,Finish, InnerQty, MasterQty, CBM, Remarks, recEnable, recUser, ComposID,Weight,VendorID) " & _
                    " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strpRowID & "', " & _
                    " " & IIf(Trim(dtItem.Rows(intLoop).Item("Particulars")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("Particulars"), "'", "''") & "'") & ", " & _
                    " '" & dtItem.Rows(intLoop).Item("StyleID") & "', " & _
                    " '" & dtItem.Rows(intLoop).Item("ColorID") & "', " & _
                    " " & IIf(dtItem.Rows(intLoop).Item("SampleRequestID") <> "", "'" & dtItem.Rows(intLoop).Item("SampleRequestID") & "'", "Null") & ", " & _
                     " 0, " & _
                    " " & dtItem.Rows(intLoop).Item("Rate") & ", " & _
                    " '', " & _
                    " 1, " & _
                   " 1, " & _
                    " " & dtItem.Rows(intLoop).Item("CBM") & ", " & _
                    " '" & Replace(dtItem.Rows(intLoop).Item("Remarks"), "'", "''") & "', " & _
                    " 1, '" & CommonFxn.User.ID & "', " & IIf(Trim(dtItem.Rows(intLoop).Item("ComposID")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("ComposID"), "'", "''") & "'") & "," & _
                    " " & Replace(dtItem.Rows(intLoop).Item("Weight"), "'", "''") & ", " & _
                    " " & IIf(Trim(dtItem.Rows(intLoop).Item("VendorID")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("VendorID"), "'", "''") & "'") & ")"

                Else
                    strpNewRowID = Trim(dtItem.Rows(intLoop).Item("pRowId"))
                    strQry = "Update Product_OfferDtl Set " & _
                    " Particulars = " & IIf(Trim(dtItem.Rows(intLoop).Item("Particulars")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("Particulars"), "'", "''") & "'") & "," & _
                    " StyleID ='" & dtItem.Rows(intLoop).Item("StyleID") & "'," & _
                    " ColorID='" & dtItem.Rows(intLoop).Item("ColorID") & "'," & _
                    " SampleRequestID=" & IIf(dtItem.Rows(intLoop).Item("SampleRequestID") <> "", "'" & dtItem.Rows(intLoop).Item("SampleRequestID") & "'", "Null") & "," & _
                    " Qty =0 ," & _
                    " Rate =" & dtItem.Rows(intLoop).Item("Rate") & "," & _
                    " Finish =''," & _
                    " InnerQty =1," & _
                    " MasterQty =1," & _
                    " CBM =" & dtItem.Rows(intLoop).Item("CBM") & "," & _
                    " Remarks ='" & Replace(dtItem.Rows(intLoop).Item("Remarks"), "'", "''") & "'," & _
                    " recEnable=1, recUser ='" & CommonFxn.User.ID & "'," & _
                    " ComposID = " & IIf(Trim(dtItem.Rows(intLoop).Item("ComposID")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("ComposID"), "'", "''") & "'") & ", " & _
                    " Weight = " & Replace(dtItem.Rows(intLoop).Item("Weight"), "'", "''") & ", " & _
                    " VendorID = " & IIf(Trim(dtItem.Rows(intLoop).Item("VendorID")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("VendorID"), "'", "''") & "'") & _
                    " where pRowID ='" & Trim(dtItem.Rows(intLoop).Item("pRowId")) & "' and OfferHdrID = '" & strpRowID & "'"
                    ' Finish Take From Sample Request
                    ' " Finish ='" & Replace(dtItem.Rows(intLoop).Item("Finish"), "'", "''") & "'," & _
                    'Qty take from Sample
                    '" & dtItem.Rows(intLoop).Item("Qty") & "

                End If

                If CommonFxn.ExecuteQuery(strQry, strpRowID & "|" & strpNewRowID, "Product Offer Item", "Product_OfferDtl") < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                    Return False
                Else
                    If intOfferPricing > 0 Then
                        If Not SavePriceDetails(strpNewRowID, dtItem.Rows(intLoop), Val(Trim(dtItem.Rows(intLoop).Item("RemoveFlag"))) = 1, bNew) Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                            Return False
                        End If
                    End If
                End If

                'If (dtItemCheck.Rows.Count > 0) Then
                '    strQuery = ""
                '    If Val(dtItemCheck.Rows(0).Item("CBM")) = 0 AndAlso Val(dtItem.Rows(intLoop).Item("CBM")) <> 0 Then
                '        strQuery &= " CBM = '" & Trim(dtItem.Rows(intLoop).Item("CBM")) & "'"
                '    End If

                '    If Trim(dtItemCheck.Rows(0).Item("Weight")) = 0 AndAlso Trim(dtItem.Rows(intLoop).Item("Weight")) <> 0 Then
                '        If strQuery <> "" Then strQuery &= ","
                '        strQuery &= " Weight = '" & Trim(dtItem.Rows(intLoop).Item("Weight")) & "'"
                '    End If

                '    If (intCompos < 1) Then
                '        If (Trim(dtItemCheck.Rows(0).Item("ComposId")) = "" AndAlso Trim(dtItem.Rows(intLoop).Item("ComposID")) <> "") Then
                '            If strQuery <> "" Then strQuery &= ","
                '            strQuery &= "ComposId = '" & Replace(dtItem.Rows(intLoop).Item("ComposID"), "'", "''") & "'"
                '        End If
                '    Else
                '        If (Trim(dtItemCheck.Rows(0).Item("ComposDescr")) = "" AndAlso Trim(dtItem.Rows(intLoop).Item("composdescr")) <> "") Then
                '            If strQuery <> "" Then strQuery &= ","
                '            strQuery &= "ComposDescr = '" & Replace(dtItem.Rows(intLoop).Item("ComposDescr"), "'", "''") & "'"
                '        End If
                '    End If

                '    If strQuery <> "" Then
                '        strQry = "Update ItemMst Set " & strQuery & _
                '            "  Where pRowID = '" & dtItem.Rows(intLoop).Item("StyleID") & "'"
                '        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                '            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                '            ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                '            Return False
                '        End If
                '    End If

                'End If
            Next
            Return True
            ''''''''''''''''''''''''End Save Item'''''''''''''''''''

        End Function

        Private Function SavePriceDetails(ByVal sProdOfferDtlID As String, ByVal drItem As DataRow, ByVal bDelOnly As Boolean, ByVal bNew As Boolean) As Boolean
            Dim iRow As Integer
            Dim sSql, aRow(), aCol() As String

            If intOfferPricing < 1 Then Return True


            ' --- Delete Existing Data -----------------------------------
            sSql = "Delete ProductOffer_PriceList " & _
                " Where ProdOfferDtlID = '" & Trim(sProdOfferDtlID) & "' "
            If CommonFxn.ExecuteQuery(sSql) < 0 Then Return False
            ' ------------------------------------------------------------

            ' --- Validate -----------------------------------------------
            If bDelOnly Then Return True
            aRow = Split(Trim(drItem.Item("PriceListDetails")), ")ROW(")
            If aRow.Length < 1 OrElse Trim(aRow(0)) = "" Then Return True
            ' ------------------------------------------------------------

            ' --- Insert Row ---------------------------------------------
            For iRow = 0 To aRow.Length - 1
                aCol = Split(aRow(iRow), ")COL(")
                If aCol.Length < 5 Then ReDim Preserve aCol(4)
                If Trim(aCol(0)) = "" AndAlso Trim(aCol(1)) = "" AndAlso Trim(aCol(2)) = "" Then Continue For

                If Not SavePriceInsertDetails(IIf(bNew, sProdOfferDtlID, Trim(aCol(0))), Trim(aCol(1)), Trim(aCol(2)), Val(aCol(3))) Then Return False
            Next
            ' ------------------------------------------------------------

            Return True
        End Function

        Private Function SavePriceInsertDetails(ByVal sProdOfferDtlID As String, ByVal sSRID As String, ByVal sSRSellingPriceID As String, ByVal iIsDefault As Integer) As Boolean
            Dim sNewRowID, sNewQry As String

            sNewRowID = CommonFxn.GenerateNewID("ProductOffer_PriceList")
            sNewQry = "INSERT INTO ProductOffer_PriceList" & _
                    " (pRowID, LocID, ProdOfferDtlID, SRID, SRSellingPriceID, IsDefault ,recDirty, recEnable, recAddUser, recAddDt, recUser, recDt)" & _
                    " VALUES " & _
                    " ('" & sNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & sProdOfferDtlID & "', '" & sSRID & "', " & _
                    " '" & sSRSellingPriceID & "', " & iIsDefault & ", " & _
                    " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
            If CommonFxn.ExecuteQuery(sNewQry) < 0 Then Return False
            Return True
        End Function

        'Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
        '    Dim strTemp, arrCheck(), arrchk() As String
        '    Dim i As Integer
        '    Dim blnError As Boolean

        '    If Trim(Request("hdItemDtl")) = "" Then Exit Sub
        '    arrCheck = Split(Trim(Request("hdItemDtl")), "|~!")

        '    For i = 0 To arrCheck.Length - 1
        '        arrchk = Split(arrCheck(i), "|")
        '        strTemp = POFxn.RemoveProductOfferItem(strpRowID, arrchk(0))
        '        If Not blnError Then blnError = Trim(strTemp) <> ""
        '        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '            & IIf(Trim(strTemp) <> "", 0, 1) & "`" & arrchk(1)
        '    Next
        '    If blnError Then ErrorCode2Msg("Some of the item(s) could not be removed")
        '    LoadDataTables()
        'End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

        Private Function ServerSideValidation(ByVal strPOID As String) As Boolean

            If CommonFxn.CodeGenerationLogic.IsFeedable("15") And Trim(strPOID) <> "" Then
                strQry = " Select pRowID From Product_OfferHdr " & _
                    "       Where CustomerID = '" & dtHdr.Rows(0).Item("CustomerID") & "' " & _
                    "       And DeptID " & IIf(Trim(dtHdr.Rows(0).Item("DeptID")) = "", "is null", "='" & dtHdr.Rows(0).Item("DeptID") & "'") & " " & _
                    "       And CompanyID " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "is null", "='" & dtHdr.Rows(0).Item("CompanyID") & "'") & " " & _
                    "       And OfferNo = '" & Replace(dtHdr.Rows(0).Item("OfferNo"), "'", "''") & "' " & _
                    "       And pRowID <> '" & strPOID & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~15~15") & " already exists for the Company") & "!!!")
                    Return False
                End If
            End If
            Return True
        End Function
#End Region

#Region " Get Data "
        Private Function GetPOHeader() As Boolean
            Dim blnDirty, blnADirty() As Boolean
            ReDim blnADirty(1)

            '' blnDirty = True

            If CommonFxn.CodeGenerationLogic.IsFeedable("15") Then
                blnDirty = GetOneValuesToOneField("OfferNo", Trim(Request("txtOfferNo")), blnDirty)
            End If
            blnDirty = GetOneValuesToOneField("OfferName", Trim(Request("txtOfferName")), blnDirty)
            blnDirty = GetOneValuesToOneField("ShipmentPort", Trim(Request("hdShipport")), blnDirty)
            blnDirty = GetOneValuesToOneField("ShipmentPortDescr", Trim(Request("txtShipport")), blnDirty)
            blnDirty = GetOneValuesToOneField("OfferDt", Trim(Request("txtOfferDate")), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("OfferValidDt", Trim(Request("txtOfferValidityDt")), blnDirty, "D")

            '' blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShipmentDateTermDescr", cboShipmentTerm.SelectedItem.ToString(), blnDirty)
            blnDirty = GetOneValuesToOneField("ShipmentDateTermDescr", Trim(Request("txtShipmentTerm")), blnDirty)
            blnDirty = GetOneValuesToOneField("ShipmentDateTerm", Trim(Request("hdShipmentTermID")), blnDirty)

            blnDirty = GetOneValuesToOneField("ShowCurrency", Val(Trim(Request("chkrcat"))), blnDirty)
            blnDirty = GetOneValuesToOneField("ShowVendor", Val(Trim(Request("chkvcat"))), blnDirty)

            blnDirty = GetOneValuesToOneField("DischargePort", Trim(Request("hdDestPort")), blnDirty)
            blnDirty = GetOneValuesToOneField("DischargePortDescr", Trim(Request("txtDestPort")), blnDirty)

            blnDirty = GetOneValuesToOneField("BuyerID", Trim(Request("hdBuyerID")), blnDirty)
            blnDirty = GetOneValuesToOneField("Buyer", Trim(Request("txtBuyer")), blnDirty)
            blnDirty = GetOneValuesToOneField("VendorBankID", Trim(Request("hdBank")), blnDirty)
            blnDirty = GetOneValuesToOneField("VendorBankDescr", Trim(Request("txtBank")), blnDirty)

            blnDirty = GetOneValuesToOneField("SeasonID", Trim(Request("hdSeasonID")), blnDirty)
            blnDirty = GetOneValuesToOneField("Season", Trim(Request("txtSeason")), blnDirty)
            blnDirty = GetOneValuesToOneField("CurrencyID", Trim(Request("hdCurrencyID")), blnDirty)
            blnDirty = GetOneValuesToOneField("Currency", Trim(Request("txtCurrency")), blnDirty)
            blnDirty = GetOneValuesToOneField("PriceTermID", Trim(Request("hdPriceID")), blnDirty)
            blnDirty = GetOneValuesToOneField("PriceTerm", Trim(Request("txtPrice")), blnDirty)
            blnDirty = GetOneValuesToOneField("PaymentID", Trim(Request("hdPaymentTermID")), blnDirty)
            blnDirty = GetOneValuesToOneField("PaymentTerm", Trim(Request("txtPaymentTerm")), blnDirty)

            blnDirty = GetOneValuesToOneField("OfferRemarks", Request("txtRemarks"), blnDirty)

            blnDirty = GetOneValuesToOneField("VendorID", Request("hdVendorID"), blnDirty)

            ' ---- Return, if Dirty ---------------------------------
            If blnDirty Then Return True
            Dim i As Int16
            For i = 0 To blnADirty.Length - 1
                If blnADirty(i) Then Return True
            Next
            Return False
        End Function

        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, 0)
                If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtHdr.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If Trim(dtHdr.Rows(0).Item(strFieldName)) <> Trim(strObjectValue) Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
#End Region

#Region " Update Status "
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnApprove.ServerClick, btnRework.ServerClick, btnClose.ServerClick
            Dim strErrMsg As String
            If UCase(sender.id) = "BTNAPPROVE" Then
                btnSubmit_ServerClick(btnSubmit, New EventArgs())
            End If
            If UCase(sender.id) <> "BTNCLOSE" Then : strErrMsg = POFxn.SaveProduct_offerStatus(dtHdr.Rows(0)("Status") & "|" & strpRowID, IIf(UCase(sender.id) = "BTNAPPROVE", "20", "00"), "")
            Else : strErrMsg = POFxn.SaveProduct_offerStatus(dtHdr.Rows(0)("Status") & "|" & strpRowID, "65", "")
            End If
            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If
            blnRefresh = True
        End Sub

#End Region

#Region " Delete Product Offer"
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strTemp As String
            strTemp = POFxn.RemoveProduct_Offer(dtHdr.Rows(0)("Status") & "|" & strpRowID)
            ErrorCode2Msg(strTemp)
            intCloseMe = IIf(Trim(strTemp) <> "", 0, 1)
        End Sub

#End Region

#Region " Copy Product Offer"
        Private Sub btnCopy_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCopy.ServerClick
            Dim intLoop As Integer
            Dim strNewPOID, strNewSetRowID, strOfferName, strOfferNum As String
            Dim dtPOItemDtl As DataTable

            blnCanSave = False

            If CommonFxn.CodeGenerationLogic.IsFeedable("15") AndAlso dtHdr.Rows(0).Item("OfferNo") = Trim(Request("txtOfferNo")) Then
                ErrorCode2Msg("Offer Number already exists !!!")
                Exit Sub
            End If
            If dtHdr.Rows(0).Item("OfferName") = Trim(Request("txtOfferName")) Then
                ErrorCode2Msg("Offer Name already exists !!!")
                Exit Sub
            End If

            btnSubmit_ServerClick(btnSubmit, New System.EventArgs())

            If Not blnCanSave Then Exit Sub
            ' --------------------------------------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' === Insert Product OfferHdr ================================================================
            strNewPOID = CommonFxn.GenerateNewID("Product_OfferHdr")

            strQry = " INSERT INTO Product_OfferHdr ( pRowID, LocID, CustomerID, VendorID, BuyerID, MerchID, OfferSrNo, OfferNo, OfferName, CommunityID, OfferDt," & _
                     " OfferValidDt, MRTeam, TeamID, CompanyID, SeasonID, DeptID, CurrencyID, PriceTermID, PaymentID, OfferRemarks, ShowCurrency, ShowVendor, Status, " & _
                     " CancelReasonID, CancelReasonDescr,recEnable, recDirty, recAddUser, recAddDt, recUser, recDt, ediDt, VendorBankID, ShipmentDate, ShipmentPort, " & _
                     " DischargePort, ShipmentDateTerm,POTypeID) " & _
                " Select '" & strNewPOID & "','" & CommonFxn.ApplicationValues.Item("Location") & "' As LocID, CustomerID, VendorID, BuyerID, MerchID, 0, OfferNo, OfferName, CommunityID, OfferDt," & _
                     " OfferValidDt, MRTeam, TeamID, CompanyID, SeasonID, DeptID, CurrencyID, PriceTermID, PaymentID, OfferRemarks, ShowCurrency, ShowVendor, '00', " & _
                     " CancelReasonID, CancelReasonDescr,recEnable, recDirty, '" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate(), ediDt, VendorBankID, ShipmentDate, ShipmentPort, " & _
                     " DischargePort, ShipmentDateTerm,POTypeID From Product_OfferHdr where pRowId='" & strpRowID & "'"
            ' --- Create a new Product Offer--------------------------------------------------------------
            If CommonFxn.ExecuteQuery(strQry, strNewPOID, "Insertion", "Product_OfferHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Copy Header Information !!")
                Exit Sub
            End If
            If Not CommonFxn.CodeGenerationLogic.GenerateNumber("15", strNewPOID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~15~15") & "!!"))
                Exit Sub
            End If
            ' =======================================================================================

            '' === Insert Product OfferItem Hdr ================================================================
            '' -------- Load Item Details ---------------------------------------
            strQry = " SELECT ItemDL.pRowID,im.itemNo, ISNULL(im.IntroCode, '') As IntroCode, ISNULL(ItemDL.Particulars,'') as 'Particulars',ISNULL(ItemDL.Rate,'') as 'Rate', " & _
                     " ISNULL(ItemDL.Qty,'') as 'Qty',ISNULL(ItemDL.EOQ,'') as 'EOQ', ISNULL(ItemDL.ColorID,'') as 'ColorID', ISNULL(genColor.MainDescr,'') as 'Color'," & _
                     " ISNULL(ItemDL.StyleRefNo,'') as 'StyleRefNo', " & _
                     " ISNULL(dbo.GetSampleRequestID('" & dtHdr.Rows(0).Item("CustomerID") & "','" & dtHdr.Rows(0).Item("VendorID") & "',im.pRowID),'') as 'SampleRequestID', " & _
                     " ItemDL.StyleID, 0 As recDirty, 0 as RemoveFlag, ISNULL(ItemDL.Finish,'') as Finish," & _
                     " ISNULL(ItemDL.InnerQty,0) as InnerQty, ISNULL(ItemDL.MasterQty,0) as MasterQty, ISNULL(ItemDL.CBM,0) as CBM," & _
                     " ISNULL(ItemDL.Remarks,'') as Remarks,ItemDL.Weight,ISNULL(ItemDL.VendorID,'') As VendorID,ISNULL(ItemDL.ComposID,'') As ComposID, " & _
                     " (Case WHEN ISNULL(im.WeightUnit,0) = 0 THEN 'Kgs' ELSE 'Lbs' END) As WeightUnit," & _
                     IIf(intCompos < 1, "ISNULL(genCompose.MainDescr,'') as composdescr", "ISNULL(im.ComposDescr,'') as composdescr") & _
                     " FROM Product_OfferDtl ItemDL " & _
                     " Inner Join Product_OfferHdr Hdr on Hdr.pRowID=ItemDL.OfferHdrID " & _
                     " Inner Join ItemMst im on im.pRowID=ItemDL.StyleID " & _
                     " Left Join GenMst genColor on genColor.pGenRowID = itemDl.ColorID " & _
                     " Left outer join GenMst GenP On Genp.pGenRowID = im.ProdID And GenP.GenID ='035'" & _
                     " Left Join GenMst genCompose on genCompose.pGenRowID = ItemDL.ComposID " & _
                     " Where ItemDL.OfferHdrID='" & strpRowID & "'"

            DataSet = CommonFxn.GetData(strQry)
            dtPOItemDtl = DataSet.Tables(0)
            ''------------------------------------------------------------------
            '' -------- Insert Item Details ------------------------------------
            For intLoop = 0 To dtPOItemDtl.Rows.Count - 1
                strNewSetRowID = CommonFxn.GenerateNewID("Product_OfferDtl")
                strQry = "Insert into Product_OfferDtl " & _
                        " (pRowID, LocID, OfferHdrID, Particulars, StyleID, ColorID,SampleRequestID,Qty,  Rate, Finish, InnerQty, MasterQty, CBM, Remarks, recEnable, recUser, ComposID,Weight,VendorID) " & _
                        " Values ( '" & strNewSetRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewPOID & "', " & _
                        " " & IIf(Trim(dtPOItemDtl.Rows(intLoop).Item("Particulars")) = "", "Null", "'" & Replace(dtPOItemDtl.Rows(intLoop).Item("Particulars"), "'", "''") & "'") & ", " & _
                        " '" & dtPOItemDtl.Rows(intLoop).Item("StyleID") & "', " & _
                        " " & IIf(dtPOItemDtl.Rows(intLoop).Item("ColorID") <> "", "'" & dtPOItemDtl.Rows(intLoop).Item("ColorID") & "'", "Null") & ", " & _
                        " " & IIf(Trim(dtPOItemDtl.Rows(intLoop).Item("SampleRequestID")) <> "", "'" & Trim(dtPOItemDtl.Rows(intLoop).Item("SampleRequestID")) & "'", "Null") & ", " & _
                        " " & dtPOItemDtl.Rows(intLoop).Item("Qty") & ", " & _
                        " " & dtPOItemDtl.Rows(intLoop).Item("Rate") & ", " & _
                        " '" & Replace(dtPOItemDtl.Rows(intLoop).Item("Finish"), "'", "''") & "', " & _
                        " " & dtPOItemDtl.Rows(intLoop).Item("InnerQty") & ", " & _
                        " " & dtPOItemDtl.Rows(intLoop).Item("MasterQty") & ", " & _
                        " " & dtPOItemDtl.Rows(intLoop).Item("CBM") & ", " & _
                        " '" & Replace(dtPOItemDtl.Rows(intLoop).Item("Remarks"), "'", "''") & "', " & _
                        " 1, '" & CommonFxn.User.ID & "'," & _
                        IIf(Replace(Trim(dtPOItemDtl.Rows(intLoop).Item("ComposID")), "'", "''") <> "", "'" & Replace(Trim(dtPOItemDtl.Rows(intLoop).Item("ComposID")), "'", "''") & "'", "Null") & "," & _
                        " " & Replace(dtPOItemDtl.Rows(intLoop).Item("Weight"), "'", "''") & "," & _
                        IIf(Trim(dtPOItemDtl.Rows(intLoop).Item("VendorID")) <> "", "'" & Trim(dtPOItemDtl.Rows(intLoop).Item("VendorID")) & "'", "Null") & ")"

                If CommonFxn.ExecuteQuery(strQry, strNewPOID & "|" & strNewSetRowID, "Product OfferSet Insertion", "Product_OfferDtl") < 0 Then
                    ErrorCode2Msg("Could not Insert Product OfferItem Detail")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                Else
                    If intOfferPricing > 0 Then
                        If Not SavePriceDetails(strNewSetRowID, dtItem.Rows(intLoop), False, True) Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                            Exit Sub
                        End If
                    End If
                End If
            Next
            ''------------------------------------------------------------------
            '' =======================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")

            Response.Redirect("ProductOfferEntry.aspx?OptionId=" & strOptionID & "&Mode=&pRowID=" & strNewPOID & "&intMode=" & intMode.ToString())
            'strpRowID = strNewPOID
            'ErrorCode2Msg("")
            'LoadDataTables()
            'blnRefresh = True
        End Sub

#End Region

#Region " Associated Child "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function AddSampleRequest(ByVal CompanyID As String, ByVal CustomerID As String, ByVal DepartmentID As String, ByVal BuyerID As String, _
                                         ByVal VendorID As String, ByVal SeasonID As String, ByVal MRTeamID As String, ByVal TeamID As String, ByVal ItemID As String, _
                                         ByVal ItemCode As String, ByVal Particulars As String, ByVal PaymentTermID As String, ByVal PriceTermID As String, _
                                         ByVal CurrencyID As String, ByVal ItemCBM As String, ByVal ItemWeight As String, ByVal InnerQty As String, _
                                         ByVal MasterQty As String, ByVal strColorID As String, ByVal strPrice As String, ByVal strPOTypes As String) As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            Dim intLoop, intPadDays, intTnADays As Integer
            Dim strNewColorRowID, strProdID, strNewPriceID, strCustomersItemRef, strVendorItemRef, strQRID, strLRID, strQPAID, strDesignerID, strSizeID, strDefVal(1) As String
            Dim dtDate As Date

            intPadDays = 0 : intTnADays = 0 : strCustomersItemRef = "" : strVendorItemRef = "" : strSizeID = ""
            strQRID = "" : strLRID = "" : strQPAID = "" : strDesignerID = "" : dtDate = Now : strProdID = ""


            strpRowID = GetSampleRequestID(CustomerID, VendorID, ItemID)
            If String.IsNullOrEmpty(strpRowID) Then
                TeamID = TeamID.Split("|")(0)
                ' --- Get Customer's Default Values -----------------------------------
                strQry = " Select ISNULL(CurrencyID,'') As CurrencyID, ISNULL(PriceTermID,'') As PriceTermID  " & _
                    " From AssoHeader Where AssociateTypeID = '01' And pRowID = '" & Trim(CustomerID) & "' "
                '-------- Get Customer Reference Number --------------------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select TOP 1 CustRefNo From SampleRqstHdr " & _
                    " Where CustomerID = '" & Trim(CustomerID) & "' " & _
                    "       And ItemID = '" & Trim(ItemID) & "' " & _
                    "       And CustRefNo <> '' " & _
                    " Order by pRowID Desc "
                '-------- Get Vendor Reference Number ----------------------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select TOP 1 VenRefNo From SampleRqstHdr " & _
                    " Where VendorID = '" & Trim(VendorID) & "' " & _
                    "       And ItemID = '" & Trim(ItemID) & "' " & _
                    "       And CustRefNo <> '' " & _
                    " Order by pRowID Desc "
                '-------- Get Vendor's First QR ----------------------------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select ISNULL(MIN(SubTeamID),'') As QRID " & _
                    " From TeamAssociate " & _
                    " Where AssoMainID = '02' And AssoID = '" & Trim(VendorID) & "' "
                '-------- Get Padding Days --------------------------------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select SamplingPaddingDays, SamplingTnADays From CompanyMaster "
                '-------- Get Default Size ID -----------------------------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select ISNULL(gdSz.chrVal3,'') as DefaultSizeID, itm.IntroBy, itm.IntroCode, " & _
                    " itm.CBM,itm.Weight, itm.WeightUnit,ISNull(itm.ProdID, '') As ProdID, ISNULL(gdProd.numVal6,0) As SamplingTnADays " & _
                    " From ItemMst itm " & _
                    " Left join GenMst gdProd On gdProd.GenID='035' And gdProd.pGenRowID = itm.ProdID " & _
                    " Left join GenMst gdSz On gdSz.GenID='025' And gdSz.pGenRowID = itm.SizeGroupID " & _
                    " Where itm.pRowID = '" & Trim(ItemID) & "' "
                '-------- Get First QR Team of the Business Unit ----------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select ISNULL(MIN(SubTeamID),'') As SubTeamID " & _
                    " From TeamDtl Where UserType = '03' And recEnable = 1 " & _
                    "       And TeamHdrID = '" & Trim(TeamID) & "' "
                '-------- Get First LR Team of the Business Unit ----------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select ISNULL(MIN(SubTeamID),'') As SubTeamID " & _
                    " From TeamDtl Where UserType = '02' And recEnable = 1 " & _
                    "       And TeamHdrID = '" & Trim(TeamID) & "' "
                '-------- Get First QPA Team of the Business Unit ---------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select ISNULL(MIN(SubTeamID),'') As SubTeamID " & _
                    " From TeamDtl Where UserType = '04' And recEnable = 1 " & _
                    "       And TeamHdrID = '" & Trim(TeamID) & "' "
                '---------------------------------------------------------------------
                '-------- Get MR Team Head User As the Designer -----------------------
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2 Then
                    strQry &= "          " & Chr(253) & "            " & _
                        " Select ISNULL(MIN(SubTeamID),'') As SubTeamID " & _
                        " From TeamDtl Where UserType = '11' And recEnable = 1 " & _
                        "       And TeamHdrID = '" & Trim(TeamID) & "' "
                Else
                    strQry &= "          " & Chr(253) & "            " & _
                        " Select sd.pRowID As SubTeamID from SubTeamDtl sd, SubTeamHdr sh " & _
                        " Where sh.pRowID = sd.SubTeamHdrID And sh.HeadUserID = sd.UserID " & _
                        " And sh.pRowID = '" & Trim(MRTeamID) & "' "
                End If
                '---------------------------------------------------------------------
                '-------- Get System Date --------------------------------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select getdate() as sysDate "
                '---------------------------------------------------------------------
                DataSet = CommonFxn.GetData(strQry)

                ' --- Get Customer's Default Values -----------------------------------
                If DataSet.Tables(0).Rows.Count > 0 Then
                    For intLoop = 0 To strDefVal.Length - 1
                        strDefVal(intLoop) = DataSet.Tables(0).Rows(0).Item(intLoop)
                    Next
                End If
                If DataSet.Tables(1).Rows.Count > 0 Then
                    strCustomersItemRef = DataSet.Tables(1).Rows(0).Item("CustRefNo")
                ElseIf DataSet.Tables(5).Rows.Count > 0 Then
                    If DataSet.Tables(5).Rows(0).Item("IntroBy") = 1 Then
                        strCustomersItemRef = DataSet.Tables(5).Rows(0).Item("IntroCode")
                    End If
                End If
                If DataSet.Tables(2).Rows.Count > 0 Then
                    strVendorItemRef = DataSet.Tables(2).Rows(0).Item("VenRefNo")
                ElseIf DataSet.Tables(5).Rows.Count > 0 Then
                    If DataSet.Tables(5).Rows(0).Item("IntroBy") = 2 Then
                        strVendorItemRef = DataSet.Tables(5).Rows(0).Item("IntroCode")
                    End If
                End If
                If DataSet.Tables(3).Rows.Count > 0 And Trim(DataSet.Tables(3).Rows(0).Item("QRID")) <> "" Then
                    strQRID = DataSet.Tables(3).Rows(0).Item("QRID")
                ElseIf DataSet.Tables(6).Rows.Count > 0 Then
                    strQRID = DataSet.Tables(6).Rows(0).Item("SubTeamID")
                End If
                If DataSet.Tables(4).Rows.Count > 0 Then
                    intPadDays = DataSet.Tables(4).Rows(0).Item("SamplingPaddingDays")
                    intTnADays = DataSet.Tables(4).Rows(0).Item("SamplingTnADays")
                End If

                If DataSet.Tables(5).Rows.Count > 0 Then
                    strSizeID = Trim(DataSet.Tables(5).Rows(0).Item("DefaultSizeID"))
                    If Val(DataSet.Tables(5).Rows(0).Item("SamplingTnADays")) > 0 Then intTnADays = DataSet.Tables(5).Rows(0).Item("SamplingTnADays")
                    strProdID = DataSet.Tables(5).Rows(0).Item("ProdID")
                End If

                If DataSet.Tables(7).Rows.Count > 0 Then strLRID = DataSet.Tables(7).Rows(0).Item("SubTeamID")
                If DataSet.Tables(8).Rows.Count > 0 Then strQPAID = DataSet.Tables(8).Rows(0).Item("SubTeamID")
                If DataSet.Tables(9).Rows.Count > 0 Then strDesignerID = DataSet.Tables(9).Rows(0).Item("SubTeamID")
                '---------------------------------------------------------------------

                '---------------------------------------------------------------------
                If intTnADays < intPadDays Then intTnADays = intPadDays
                dtDate = DataSet.Tables(10).Rows(0).Item("sysDate")
                dtDate = dtDate.AddDays(intTnADays - intPadDays)
                dtDate = FrontObject.GetWorkingDay(dtDate, -1)
                '---------------------------------------------------------------------

                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("Could not connect to database, please Contact Administrator !")
                    Return False
                End If

                strpRowID = CommonFxn.GenerateNewID("SampleRqstHdr")

                strQry = " Insert into SampleRqstHdr (pRowID, LocID, ProdID, ItemID, ColorID, SizeID, ItemDescr, " & _
                    " CustomerID, CustDeptID, CustBuyerID, CustRefNo, VendorID, VenRefNo, " & _
                    " MRTeam, TeamID, QRID, LRID, QPAID, " & _
                    " " & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2, "DesignerTeamID", "DesignerID") & ", " & _
                    " CurrencyID, PriceTermID, " & _
                    " RecvdDt, RqstDt, ReqdDt, VendorTargetDt, PaddingDays, TnADays, TnAEndDt,  " & _
                    " recEnable, recDirty, recUser, recAddUser,ICBM,IWT,SmplWeightUnit,PaymentTermID,IPQty,OPQty," & _
                    " Status,SeasonID,CompanyID,SRRateRowID, POType) " & _
                    " Values('" & strpRowID & "', " & _
                    " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strProdID) & "', " & _
                    " '" & Trim(ItemID) & "', " & _
                    " " & IIf(Trim(strColorID) = "", "Null", "'" & Trim(strColorID) & "'") & ", " & _
                    " " & IIf(Trim(strSizeID) = "", "Null", "'" & Trim(strSizeID) & "'") & ", " & _
                    " '" & Replace(Trim(Particulars), "'", "''") & "', " & _
                    " '" & Trim(CustomerID) & "', " & _
                    " " & IIf(Trim(DepartmentID) = "", "Null", "'" & Trim(DepartmentID) & "'") & ", " & _
                    " " & IIf(Trim(BuyerID) = "", "Null", "'" & Trim(BuyerID) & "'") & "," & _
                    " '" & Replace(Trim(strCustomersItemRef), "'", "''") & "', " & _
                    " " & IIf(Trim(VendorID) = "", "Null", "'" & Trim(VendorID) & "'") & "," & _
                    " '" & Replace(Trim(strVendorItemRef), "'", "''") & "', " & _
                    " " & IIf(Trim(MRTeamID) = "", "Null", "'" & Trim(MRTeamID) & "'") & "," & _
                    " " & IIf(Trim(TeamID) = "", "Null", "'" & Trim(TeamID) + "'") & "," & _
                    " " & IIf(Trim(strQRID) = "", "Null", "'" & Trim(strQRID) & "'") & ", " & _
                    " " & IIf(Trim(strLRID) = "", "Null", "'" & Trim(strLRID) & "'") & ", " & _
                    " " & IIf(Trim(strQPAID) = "", "Null", "'" & Trim(strQPAID) & "'") & ", " & _
                    " " & IIf(Trim(strDesignerID) = "", "Null", "'" & Trim(strDesignerID) & "'") & ", " & _
                    " " & IIf(Trim(CurrencyID) = "", "Null", "'" + Trim(CurrencyID) + "'") & "," & _
                    " " & IIf(Trim(PriceTermID) = "", "Null", "'" + Trim(PriceTermID) + "'") & "," & _
                    " getdate(), getdate(), DateAdd( d, " & (intTnADays) & ", getdate()), " & _
                    " DateAdd( d, " & (intTnADays - intPadDays) & ", getdate()), " & intPadDays & ", " & intTnADays & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDate, intDtFormat), intDtFormat) & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "'," & _
                    " " & Val(ItemCBM) & "," & Val(ItemWeight) & "," & Val(DataSet.Tables(5).Rows(0).Item("WeightUnit")) & ", " & _
                    " " & IIf(Trim(PaymentTermID) = "", "Null", "'" + Trim(PaymentTermID) + "'") & ", " & _
                    " '" & InnerQty & "','" & MasterQty & "','0'," & IIf(Trim(SeasonID) = "", "Null", "'" + Trim(SeasonID) + "'") & "," & _
                    " " & IIf(CompanyID = "", "Null", "'" + CompanyID + "'") & ",Null,'" & strPOTypes & "')"

                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "SampleRqstHdr") < 0 Then
                    strpRowID = ""
                    ErrorCode2Msg("Could not Generate Sample Request Order!!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return ""
                End If
                '---------------------------------------------------------------------

                '-------- Set Default Color ------------------------------------------
                If strColorID <> "" Then
                    strNewColorRowID = CommonFxn.GenerateNewID("SampleRqstColor")
                    strQry = "Insert into SampleRqstColor " & _
                        " (pRowID, LocID, SRID, ColorID, recDirty, recEnable, recUser) " & _
                        " Values ('" & strNewColorRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(strpRowID) & "', " & _
                        " '" & Trim(strColorID) & "', " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                        Return ""
                    End If
                End If

                If Val(strPrice) <> 0 Then
                    strNewPriceID = CommonFxn.GenerateNewID("sampleRqstRate")
                    strQry = "Insert Into SampleRqstRate " & _
                        " (pRowID, LocID, SRID, QuotedPrice," & _
                        " recEnable, recDirty, recAddUser, recUser) " & _
                        " Values ('" & Trim(strNewPriceID) & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', " & _
                        " " & Val(strPrice) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                        Return ""
                    End If

                    strQry = "Update SampleRqstHdr Set SRRateRowID = '" & strNewPriceID & "'" & _
                        " Where pRowID = '" & strpRowID & "'"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                        Return ""
                    End If
                End If
                '---------------------------------------------------------------------
                CommonFxn.ExecuteQuery("Commit Tran")
                Return strpRowID & "|" & FrontObject.removeZeros(Trim(strpRowID), 3)
            End If
            Return strpRowID
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetSampleRequestID(ByVal CustomerID As String, ByVal VendorID As String, ByVal ItemID As String) As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            Dim strRowID As String
            Dim strQuery, strSRID As String
            Dim ds As DataSet
            strQuery = "" : strSRID = ""

            strQuery = "Select dbo.GetSampleRequestID('" & CustomerID & "','" & VendorID & "','" & ItemID & "')"
            ds = CommonFxn.GetData(strQuery)
            If String.IsNullOrEmpty(ds.Tables(0).Rows(0)(0).ToString()) Then
                strRowID = ""
            Else
                strRowID = ds.Tables(0).Rows(0)(0).ToString() & "|" & FrontObject.removeZeros(Trim(ds.Tables(0).Rows(0)(0).ToString()), 3)
            End If

            Return strRowID
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function AddSelectedItem(ByVal strItemID As String, ByVal strColorID As String, ByVal strCompanyID As String, ByVal strCustomerID As String, ByVal strVendorID As String) As String
            Dim strAddString, strQry As String
            Dim dsItem, dsVendor As DataSet
            Dim iRateRowCount As Integer
            strColorID = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            intOfferPricing = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~41~01"))

            strQry = " Select im.itemNo, ISNULL(im.IntroCode, '') As IntroCode, im.ItemDescr, ISNULL(max(sr.pRowId),'') as SRID, ISNULL(sr.icbm,0) As CBM, ISNULL(im.ComposID,'') As ComposID, " & _
                     IIf(intCompos < 1, "ISNULL(genCompose.MainDescr,'') as composdescr,", "ISNULL(im.ComposDescr,'') as composdescr,") & _
                     IIf(Trim(strColorID) <> "", "col.Maindescr as Color,", "'' as Color,") & _
                     " ISNULL(GenP.NumVal2,0) As IsColor,ISNULL(sr.IWt,0) As Weight,  '' AS WeightUnit, ISNULL(sr.OpWtDescr,'') As OpWtDescr, " & _
                     " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(sr.IPQty,0) As IPQty,ISNULL(sr.OPQty,0) As OPQty " & _
                     " FROM ItemMst im " & _
                     " Left join dbo.SampleRqstHdr sr on sr.itemid=im.prowid " & _
                     IIf(Trim(strCustomerID) <> "", " and sr.customerid='" & strCustomerID & "'", "") & _
                     IIf(Trim(strVendorID) <> "", " and sr.vendorid='" & strVendorID & "'", "") & _
                     IIf(Trim(strColorID) <> "", " left join gdColor col on col.pGenRowId='" & strColorID & "'", "") & _
                     " Left Join GenMst genCompose on genCompose.pGenRowID = im.ComposID " & _
                     " Left outer join GenMst GenP On Genp.pGenRowID = im.ProdID And GenP.GenID ='035' " & _
                     " Left Join AssoHeader Ven On Ven.pRowID = '" & strVendorID & "' " & _
                     " Where im.prowid='" & strItemID & "' " & _
                     " Group by im.itemNo, im.IntroCode, im.ItemDescr, sr.icbm , im.ComposID,genCompose.MainDescr, " & _
                     " sr.IWt,sr.OpWtDescr,GenP.NumVal2,Ven.DisplayName,sr.IPQty,sr.OPQty " & _
                     IIf(Trim(strColorID) <> "", ", col.Maindescr ", "")
            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""

            dsItem.Tables(0).Rows(0)("WeightUnit") = IIf(Val(dsItem.Tables(0).Rows(0)("OpWtDescr")) = 0, "Kgs", "Lbs")


            If strVendorID = "" And Trim(dsItem.Tables(0).Rows(0)("SRID")) <> "" Then
                strQry = "Select VendorID,ISNULL(Ven.DisplayName,'') as Vendor " & _
                    " From SampleRqstHdr " & _
                    " Left Join AssoHeader Ven On Ven.pRowID = SampleRqstHdr.VendorID " & _
                    " where SampleRqstHdr.pRowID = '" & Trim(dsItem.Tables(0).Rows(0)("SRID")) & "'"
                dsVendor = CommonFxn.GetData(strQry)
                strVendorID = Trim(dsVendor.Tables(0).Rows(0)("VendorID"))
                dsItem.Tables(0).Rows(0)("Vendor") = Trim(dsVendor.Tables(0).Rows(0)("Vendor"))
            End If

            '' ================= GET PRICE TABLE ==============================
            CommonFxn = Session("CommonFxn")
            intOfferPricing = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~41~01"))
            Dim strSomeScript, strItemBody, strToolTip, strPriceList(), arrRow(), arrCol(), strValue As String
            Dim dr() As DataRow
            Dim bDefault As Boolean = False
            Dim dicPriceListDtlID As New Dictionary(Of String, Integer)
            If intOfferPricing > 0 Then

                dtRate = Nothing
                strPriceList = Nothing

                strSomeScript = "" : strItemBody = "" : strToolTip = "" : strValue = ""

                '-------- Load Rate List ------------------------------------------
                strQry = " SELECT  " & _
                "   ISNULL(SellPrice.SRID,'') As SRId, ISNULL(SellPrice.pRowID,'') As SellingPriceID," & _
                "   ISNULL(SellPrice.PaymentTermID,'') As PaymentTermID,  " & _
                "   ISNULL(PayTerm.MainDescr,'') As PayTerm,  " & _
                "   ISNULL(SellPrice.PriceTermID,'') As PriceTermID,  " & _
                "   ISNULL(PurTerm.MainDescr,'') As PriceTerm,  " & _
                "   ISNULL(SellPrice.CurrencyID,'') As CurrencyID,  " & _
                "   ISNULL(Curr.MainDescr,'') as Currency,  ISNULL(Curr.Abbrv,'') as CurrencyCode, " & _
                "   SellPrice.ConvertionRate, SellPrice.MinOrderQty, SellPrice.ComputedPrice, SellPrice.Price, SellPrice.Remarks  " & _
                "   " & _
                "   FROM SampleSellingPrice SellPrice  " & _
                "   Left Join GenMst PayTerm On PayTerm.pGenRowID = SellPrice.PaymentTermID  And PayTerm.GenID = '170'   " & _
                "   Left Join GenMst PurTerm On PurTerm.pGenRowID = SellPrice.PriceTermID  And PurTerm.GenID = '165'  " & _
                "   Left Join GenMst Curr On Curr.pGenRowID = SellPrice.CurrencyID  And Curr.GenID = '180'  " & _
                "   WHERE SellPrice.SRID = '" & Trim(dsItem.Tables(0).Rows(0)("SRID")) & "' "

                '------------------------------------------------------------------
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables.Count > 0 Then
                    dtRate = DataSet.Tables(0)
                End If
                '==============================================================================================
                If Not IsNothing(dtRate) AndAlso dtRate.Rows.Count > 0 Then
                    iRateRowCount = dtRate.Rows.Count
                    If IsNothing(dtItem) Then dtItem = Session("Item")

                    dr = dtItem.Select("pRowID = '" & strpRowID & "'") ''(0).Item("PriceListDetails")

                    For intLoop = 0 To dr.Length - 1
                        strValue = dr(intLoop).Item("PriceListDetails")
                        arrRow = Split(strValue, ")ROW(")

                        For intLoop1 = 0 To arrRow.Length - 1
                            arrCol = Split(arrRow(intLoop1), ")COL(")
                            If arrCol.Length > 2 Then dicPriceListDtlID.Add(arrCol(2), Val(arrCol(3)))
                        Next
                    Next

                    strSomeScript &= "<table id='ProductOfferAddPrice_Table_##ID##' name = 'ProductOfferAddPrice_Table_##ID##' cellpadding='0' cellspacing='0' border='0' " & _
                        "style='width:200px; display:none;position:absolute;background-color: #FFFFFF;'>"

                    '' ---------- Put Heading ----------------------------------------------------------------------
                    strSomeScript &= "<tr class='silver' style='height:20px'>"
                    strSomeScript &= "<td class='BorderLeftSilver BorderTopSilver Bold'>&nbsp;</td>"
                    strSomeScript &= "<td class='BorderLeftSilver BorderTopSilver Bold'>" & _
                        "<input type='checkbox' name='chkProductOfferAddPrice_IncludeAll_##ID##' " & _
                        "id='chkProductOfferAddPrice_IncludeAll_##ID##' value='1' " & _
                        "onclick=ProductOfferAddItem_SetArrayValueByID('chkProductOfferAddPrice_Include_##ID##','chk',this.checked," & dtRate.Rows.Count & ",true) " & _
                        IIf(dtRate.Rows.Count > 1, "", " style='visibility:hidden' ") & " /></td>"
                    strSomeScript &= "<td class='BorderLeftSilver BorderTopSilver Bold'>&nbsp;Payment Term&nbsp;</td>"
                    strSomeScript &= "<td class='BorderLeftSilver BorderTopSilver Bold'>&nbsp;Currency&nbsp;</td>"
                    strSomeScript &= "<td class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver Bold'>&nbsp;Price&nbsp;</td>"
                    strSomeScript &= "</tr>"
                    '' ---------------------------------------------------------------------------------------------

                    '' ---------- Add Items ------------------------------------------------------------------------
                    Dim intCount1 As Integer

                    For intCount1 = 0 To dtRate.Rows.Count - 1

                        ' ------ Build Tooltip Text --------------------------------------------------
                        strItemBody = ""
                        strItemBody = "Sample Request ID - " & FrontObject.removeZeros(dtRate.Rows(intCount1).Item("SRID"), 3) & "<br />"
                        If Trim(dtRate.Rows(intCount1).Item("PayTerm")) <> "" Then strItemBody &= "<b> Payment Term:</b> " & Replace(Trim(dtRate.Rows(intCount1).Item("PayTerm")), "'", "&#039;") & "<br />"
                        If Trim(dtRate.Rows(intCount1).Item("PriceTerm")) <> "" Then strItemBody &= "<b> Price Term:</b> " & Replace(Trim(dtRate.Rows(intCount1).Item("PriceTerm")), "'", "&#039;") & "<br />"
                        If Trim(dtRate.Rows(intCount1).Item("Currency")) <> "" Then strItemBody &= "<b> Currency:</b> " & Replace(Trim(dtRate.Rows(intCount1).Item("Currency")), "'", "&#039;") & "<br />"
                        If Trim(dtRate.Rows(intCount1).Item("ConvertionRate")) <> "" Then strItemBody &= "<b> Conversion Rate:</b> " & Trim(Format(dtRate.Rows(intCount1).Item("ConvertionRate"), "0.###")) & "<br />"
                        If Trim(dtRate.Rows(intCount1).Item("MinOrderQty")) <> "" Then strItemBody &= "<b> Min. Order Qty.:</b> " & Trim(Format(dtRate.Rows(intCount1).Item("MinOrderQty"), "0.###")) & "<br />"
                        If Trim(dtRate.Rows(intCount1).Item("ComputedPrice")) <> "" Then strItemBody &= "<b> Computed Price:</b> " & Trim(Format(dtRate.Rows(intCount1).Item("ComputedPrice"), "0.###")) & "<br />"
                        If Trim(dtRate.Rows(intCount1).Item("Price")) <> "" Then strItemBody &= "<b> Price:</b> " & Trim(Format(dtRate.Rows(intCount1).Item("Price"), "0.###")) & "<br />"
                        If Trim(dtRate.Rows(intCount1).Item("Remarks")) <> "" Then strItemBody &= "<b> Remarks:</b> " & Replace(Trim(dtRate.Rows(intCount1).Item("Remarks")), "'", "&#039;") & "<br />"

                        strToolTip = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strToolTip = "title='header=[Price List &nbsp; ]" _
                                        & "body=[<span>" & strItemBody & "</span>]'"
                        End If
                        '' ---------------------------------------------------------------------------------------------

                        If dicPriceListDtlID.ContainsKey(Trim(dtRate.Rows(intCount1).Item("SellingPriceID"))) Then
                            bDefault = (Val(dicPriceListDtlID.Item(Trim(dtRate.Rows(intCount1).Item("SellingPriceID")))) = 1)
                        Else : bDefault = False
                        End If

                        strSomeScript &= "<tr>"
                        strSomeScript &= "<td class='BorderLeftSilver BorderBottomSilver'><input type='radio' " & _
                            "id='optProductOfferAddPrice_Default_##ID##_" & intCount1 & "' " & _
                            "name='optProductOfferAddPrice_Default_##ID##' " & _
                            IIf(bDefault OrElse intCount1 = 0 OrElse dtRate.Rows.Count < 2, " checked ", " ") & _
                            "value='1' " & _
                            " onclick=ProductOfferAddItem_SetValue(" & intCount1 & ") />"

                        strSomeScript &= "<input type='hidden' id='hdProductOfferAddPrice_SellingPriceID_##ID##_" & intCount1 & "' " & _
                                    "name='hdProductOfferAddPrice_SellingPriceID_##ID##_" & intCount1 & "' value='" & Trim(dtRate.Rows(intCount1).Item("SellingPriceID")) & "' />"

                        strSomeScript &= "<input type='hidden' id='hdProductOfferAddPrice_Price_##ID##_" & intCount1 & "' " & _
                                    "name='hdProductOfferAddPrice_Price_##ID##_" & intCount1 & "' value='" & Trim(Format(dtRate.Rows(intCount1).Item("Price"), "0.###")) & "' />"

                        strSomeScript &= "<input type='hidden' id='hdProductOfferAddPrice_Qty_##ID##_" & intCount1 & "' " & _
                                    "name='hdProductOfferAddPrice_Qty_##ID##_" & intCount1 & "' value='" & Trim(Format(dtRate.Rows(intCount1).Item("MinOrderQty"), "0.###")) & "' />"

                        strSomeScript &= "</td>"

                        strSomeScript &= "<td class='BorderLeftSilver BorderBottomSilver'>" & _
                            " <input type='checkbox' name=''chkProductOfferAddPrice_Include_##ID##_" & intCount1 & "' " & _
                            " id='chkProductOfferAddPrice_Include_##ID##_" & intCount1 & "' value='1' " & IIf(dicPriceListDtlID.ContainsKey(Trim(dtRate.Rows(intCount1).Item("SellingPriceID"))), " checked ", "") & " " & _
                            " onclick=ProductOfferAddItem_SetValue(" & intCount1 & ") " & _
                            "/></td>"
                        strSomeScript &= "<td " & strToolTip & " class='BorderLeftSilver BorderBottomSilver'>&nbsp;" & Trim(dtRate.Rows(intCount1).Item("PayTerm")) & "&nbsp;</td>"
                        strSomeScript &= "<td " & strToolTip & " class='BorderLeftSilver BorderBottomSilver'>&nbsp;" & Trim(dtRate.Rows(intCount1).Item("Currency")) & "&nbsp;</td>"
                        strSomeScript &= "<td " & strToolTip & " class='BorderLeftSilver  BorderRightSilver BorderBottomSilver'>&nbsp;" & Trim(Format(dtRate.Rows(intCount1).Item("Price"), "0.###")) & "&nbsp;</td>"
                        strSomeScript &= "</tr>"

                    Next

                    '' ---------------------------------------------------------------------------------------------
                    strSomeScript &= "</table>"
                End If
            End If
            '' ================================================================


            strAddString = "ProductOfferAddItem_addItem('" & strItemID & "','" & Replace(dsItem.Tables(0).Rows(0).Item("IntroCode"), "'", "&#39;") & " (" & FrontObject.removeZeros(Trim(dsItem.Tables(0).Rows(0)("itemNo")), 3) & ")" & "', '" & _
                FrontObject.FixJSText(Trim(dsItem.Tables(0).Rows(0)("ItemDescr"))) & "','0','0','" & strColorID & "','" & Trim(dsItem.Tables(0).Rows(0)("Color")) & _
                "', '" & Trim(dsItem.Tables(0).Rows(0)("SRID")) & "', '" & FrontObject.removeZeros(Trim(dsItem.Tables(0).Rows(0)("SRID")), 3) & "', '','','" & Trim(dsItem.Tables(0).Rows(0)("IPQty")) & "','" & Trim(dsItem.Tables(0).Rows(0)("OPQty")) & "'," & _
                "'0','0','" & Trim(dsItem.Tables(0).Rows(0)("cbm")) & "','0','','" & FrontObject.FixJSText(Trim(dsItem.Tables(0).Rows(0)("composdescr"))) & "', 0," & _
                "'" & Val(dsItem.Tables(0).Rows(0)("Weight")) & "','" & Trim(dsItem.Tables(0).Rows(0)("WeightUnit")) & "','" & _
                Trim(dsItem.Tables(0).Rows(0)("ComposID")) & "','" & Val(dsItem.Tables(0).Rows(0)("IsColor")) & "','" & strVendorID & "'," & _
                "'" & Trim(dsItem.Tables(0).Rows(0)("Vendor")) & "', " & _
                "'" & FrontObject.FixJSText(Replace(strSomeScript, "'", "&#039;")) & "'," & iRateRowCount & ")"


            Return strAddString
        End Function
#End Region

        Private Function GetItemDetails() As Boolean
            Dim arrItemDtl(), arrOneItemDtl() As String
            Dim dr(), drnew As DataRow
            Dim i As Integer

            If Trim(Request("hdItemDtl")) = "" Then Return False
            arrItemDtl = Split(Trim(Request("hdItemDtl")), "|~!")
            If IsNothing(arrItemDtl) Then Return False

            For i = 0 To arrItemDtl.Length - 1
                If arrItemDtl(i) = "" Then Continue For
                arrOneItemDtl = Split(arrItemDtl(i), "!~|")
                If arrOneItemDtl.Length < 19 Then ReDim Preserve arrOneItemDtl(18)

                dr = dtItem.Select("pRowID='" & Trim(arrOneItemDtl(8)) & "'")
                If dr.Length > 0 Then
                    dr(0)("pRowID") = arrOneItemDtl(8)
                    dr(0)("StyleID") = arrOneItemDtl(0)
                    dr(0)("Particulars") = arrOneItemDtl(2)
                    dr(0)("Rate") = arrOneItemDtl(3)
                    dr(0)("Qty") = arrOneItemDtl(4)
                    dr(0)("ColorID") = arrOneItemDtl(5)
                    dr(0)("SampleRequestID") = arrOneItemDtl(6)
                    dr(0)("RemoveFlag") = arrOneItemDtl(7)
                    dr(0)("recDirty") = 1
                    dr(0)("Finish") = arrOneItemDtl(9)
                    dr(0)("InnerQty") = arrOneItemDtl(10)
                    dr(0)("MasterQty") = arrOneItemDtl(11)
                    dr(0)("CBM") = arrOneItemDtl(14)
                    dr(0)("Remarks") = arrOneItemDtl(16)
                    dr(0)("ComposID") = arrOneItemDtl(17)
                    dr(0)("composdescr") = arrOneItemDtl(18)
                    dr(0)("Weight") = arrOneItemDtl(20)
                    dr(0)("VendorID") = arrOneItemDtl(21)
                    dr(0)("PriceListDetails") = arrOneItemDtl(22)
                    dtItem.AcceptChanges()
                    GetItemDetails = True
                Else
                    If Val(arrOneItemDtl(7)) = 1 Then Continue For
                    drnew = dtItem.NewRow()
                    drnew("pRowID") = ""
                    drnew("StyleID") = arrOneItemDtl(0)
                    drnew("Particulars") = arrOneItemDtl(2)
                    drnew("Rate") = arrOneItemDtl(3)
                    drnew("Qty") = arrOneItemDtl(4)
                    drnew("ColorID") = arrOneItemDtl(5)
                    drnew("SampleRequestID") = arrOneItemDtl(6)
                    drnew("RemoveFlag") = 0
                    drnew("recDirty") = 1
                    drnew("Finish") = arrOneItemDtl(9)
                    drnew("InnerQty") = arrOneItemDtl(10)
                    drnew("MasterQty") = arrOneItemDtl(11)
                    drnew("CBM") = arrOneItemDtl(14)
                    drnew("Remarks") = arrOneItemDtl(16)
                    drnew("ComposID") = arrOneItemDtl(17)
                    drnew("composdescr") = arrOneItemDtl(18)
                    drnew("IsColor") = arrOneItemDtl(19)
                    drnew("Weight") = arrOneItemDtl(20)
                    drnew("VendorID") = arrOneItemDtl(21)
                    drnew("PriceListDetails") = arrOneItemDtl(22)
                    dtItem.Rows.Add(drnew)
                    dtItem.AcceptChanges()
                    GetItemDetails = True
                End If
            Next
            Return GetItemDetails
        End Function

#Region " Client Side Script "
        Protected Function BuildClientSideScript_ProductOfferAddItem() As String

            Dim strSomeScript As String
            strSomeScript = ""

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "ProductOfferAddItem_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ",'" & intCompos & "','" & _
                    Trim(dtHdr.Rows(0).Item("POTypeID")) & "','" & intOfferPricing & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------

            If IsNothing(dtItem) Then Return ""
            Dim intCount1 As Integer

            For intCount1 = 0 To dtItem.Rows.Count - 1
                strSomeScript &= "ProductOfferAddItem_addItem('" & Trim(dtItem.Rows(intCount1).Item("StyleID")) & "','" & _
                    Replace(dtItem.Rows(intCount1).Item("IntroCode"), "'", "&#39;") & " (" & FrontObject.removeZeros(Trim(dtItem.Rows(intCount1).Item("itemNo")), 3) & ")" & "', '" & _
                    Replace(Trim(dtItem.Rows(intCount1).Item("Particulars")), "'", "&#039;") & "'," & _
                    "'" & Trim(Format(dtItem.Rows(intCount1).Item("Rate"), "0.###")) & "'," & _
                    "'" & Trim(dtItem.Rows(intCount1).Item("Qty")) & "'," & _
                    "'" & Trim(dtItem.Rows(intCount1).Item("ColorID")) & "'," & _
                    "'" & Replace(Trim(dtItem.Rows(intCount1).Item("Color")), "'", "&#039;") & "'," & _
                    "'" & Trim(dtItem.Rows(intCount1).Item("SampleRequestID")) & "', " & _
                    "'" & FrontObject.removeZeros(Trim(dtItem.Rows(intCount1).Item("SampleRequestID")), 3) & "', " & _
                    "'" & Trim(dtItem.Rows(intCount1).Item("pRowID")) & "'," & _
                    "'" & FrontObject.FixJSText(Replace(Trim(dtItem.Rows(intCount1).Item("Finish")), "'", "&#039;")) & "'," & _
                    "'" & IIf(Val(Trim(dtItem.Rows(intCount1).Item("InnerQty"))) > 0, Trim(dtItem.Rows(intCount1).Item("InnerQty")), 1) & "'," & _
                    "'" & IIf(Val(Trim(dtItem.Rows(intCount1).Item("MasterQty"))) > 0, Trim(dtItem.Rows(intCount1).Item("MasterQty")), 1) & "'," & _
                    "'" & Val(Trim(dtItem.Rows(intCount1).Item("Rate"))) * Val(Trim(dtItem.Rows(intCount1).Item("Qty"))) & "'," & _
                    "'" & IIf(Val(Trim(dtItem.Rows(intCount1).Item("MasterQty"))) > 0, Val(Trim(dtItem.Rows(intCount1).Item("Qty"))) / Val(Trim(dtItem.Rows(intCount1).Item("MasterQty"))), 0) & "'," & _
                    "'" & Val(dtItem.Rows(intCount1).Item("CBM")) & "'," & _
                    "'" & Val(Trim(dtItem.Rows(intCount1).Item("CBM"))) * Val(Trim(dtItem.Rows(intCount1).Item("Qty"))) & "'," & _
                    "'" & FrontObject.FixJSText(Replace(Trim(dtItem.Rows(intCount1).Item("Remarks")), "'", "&#039;")) & "'," & _
                    "'" & FrontObject.FixJSText(Replace(Trim(dtItem.Rows(intCount1).Item("ComposDescr")), "'", "&#039;")) & "'," & _
                    "'" & Val(dtHdr.Rows(0).Item("status")) & "'," & Val(dtItem.Rows(intCount1).Item("Weight")) & "," & _
                    "'" & Trim(dtItem.Rows(intCount1).Item("WeightUnit")) & "','" & Trim(dtItem.Rows(intCount1).Item("ComposID")) & "', " & _
                    "'" & Val(dtItem.Rows(intCount1).Item("IsColor")) & "','" & IIf(Trim(dtItem.Rows(intCount1).Item("VendorID")) <> "", Trim(dtItem.Rows(intCount1).Item("VendorID")), Trim(dtHdr.Rows(0).Item("VendorID"))) & "'," & _
                    "'" & IIf(Trim(dtItem.Rows(intCount1).Item("VendorID")) <> "", Trim(dtItem.Rows(intCount1).Item("Vendor")), Trim(dtHdr.Rows(0).Item("Vendor"))) & "', " & _
                    "'" & FrontObject.FixJSText(Replace(BuildClientSideScript_GetPriceList(Trim(dtItem.Rows(intCount1).Item("SampleRequestID")), Trim(dtItem.Rows(intCount1).Item("pRowID"))), "'", "&#039;")) & "'," & iRateRowCount & "," & _
                    "'" & Trim(dtItem.Rows(intCount1).Item("Image")) & "'" & _
                    "  );"
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ProductOfferAddItem_SetIndex(ProductOfferAddItem_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript

        End Function

        Protected Function BuildClientSideScript_GetPriceList(ByVal strStyleID As String, ByVal strpRowID As String) As String
            iRateRowCount = 0

            If intOfferPricing < 1 Then Return ""


            Dim strSomeScript, strItemBody, strToolTip, strPriceList(), arrRow(), arrCol(), strValue As String
            Dim dr() As DataRow
            Dim bDefault As Boolean = False
            Dim dicPriceListDtlID As New Dictionary(Of String, Integer)

            dtRate = Nothing
            strPriceList = Nothing

            strSomeScript = "" : strItemBody = "" : strToolTip = "" : strValue = ""

            '-------- Load Rate List ------------------------------------------
            strQry = " SELECT  " & _
            "   ISNULL(SellPrice.SRID,'') As SRId, ISNULL(SellPrice.pRowID,'') As SellingPriceID," & _
            "   ISNULL(SellPrice.PaymentTermID,'') As PaymentTermID,  " & _
            "   ISNULL(PayTerm.MainDescr,'') As PayTerm,  " & _
            "   ISNULL(SellPrice.PriceTermID,'') As PriceTermID,  " & _
            "   ISNULL(PurTerm.MainDescr,'') As PriceTerm,  " & _
            "   ISNULL(SellPrice.CurrencyID,'') As CurrencyID,  " & _
            "   ISNULL(Curr.MainDescr,'') as Currency,  ISNULL(Curr.Abbrv,'') as CurrencyCode, " & _
            "   SellPrice.ConvertionRate, SellPrice.MinOrderQty, SellPrice.ComputedPrice, SellPrice.Price, SellPrice.Remarks  " & _
            "   " & _
            "   FROM SampleSellingPrice SellPrice  " & _
            "   Left Join GenMst PayTerm On PayTerm.pGenRowID = SellPrice.PaymentTermID  And PayTerm.GenID = '170'   " & _
            "   Left Join GenMst PurTerm On PurTerm.pGenRowID = SellPrice.PriceTermID  And PurTerm.GenID = '165'  " & _
            "   Left Join GenMst Curr On Curr.pGenRowID = SellPrice.CurrencyID  And Curr.GenID = '180'  " & _
            "   WHERE SellPrice.SRID = '" & Trim(strStyleID) & "' "

            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables.Count > 0 Then
                dtRate = DataSet.Tables(0)
            End If
            If IsNothing(dtRate) OrElse dtRate.Rows.Count < 1 Then Return ""
            '==============================================================================================
            iRateRowCount = dtRate.Rows.Count

            If IsNothing(dtItem) Then dtItem = Session("Item")

            dr = dtItem.Select("pRowID = '" & strpRowID & "'") ''(0).Item("PriceListDetails")

            For intLoop = 0 To dr.Length - 1
                strValue = dr(intLoop).Item("PriceListDetails")
                arrRow = Split(strValue, ")ROW(")

                For intLoop1 = 0 To arrRow.Length - 1
                    arrCol = Split(arrRow(intLoop1), ")COL(")
                    If arrCol.Length > 2 Then dicPriceListDtlID.Add(arrCol(2), Val(arrCol(3)))
                Next
            Next

            strSomeScript &= "<table id='ProductOfferAddPrice_Table_##ID##' name = 'ProductOfferAddPrice_Table_##ID##' cellpadding='0' cellspacing='0' border='0' " & _
                "style='width:200px; display:none;position:absolute;background-color: #FFFFFF;'>"

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "<tr class='silver' style='height:20px'>"
            strSomeScript &= "<td class='BorderLeftSilver BorderTopSilver Bold'>&nbsp;</td>"
            strSomeScript &= "<td class='BorderLeftSilver BorderTopSilver Bold'>" & _
                "<input type='checkbox' name='chkProductOfferAddPrice_IncludeAll_##ID##' " & _
                "id='chkProductOfferAddPrice_IncludeAll_##ID##' value='1' " & _
                "onclick=ProductOfferAddItem_SetArrayValueByID('chkProductOfferAddPrice_Include_##ID##','chk',this.checked," & dtRate.Rows.Count & ",true) " & _
                IIf(dtRate.Rows.Count > 1, "", " style='visibility:hidden' ") & " /></td>"
            strSomeScript &= "<td class='BorderLeftSilver BorderTopSilver Bold'>&nbsp;Payment Term&nbsp;</td>"
            strSomeScript &= "<td class='BorderLeftSilver BorderTopSilver Bold'>&nbsp;Currency&nbsp;</td>"
            strSomeScript &= "<td class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver Bold'>&nbsp;Price&nbsp;</td>"
            strSomeScript &= "</tr>"
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------
            Dim intCount1 As Integer

            For intCount1 = 0 To dtRate.Rows.Count - 1

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                strItemBody = "Sample Request ID - " & FrontObject.removeZeros(dtRate.Rows(intCount1).Item("SRID"), 3) & "<br />"
                If Trim(dtRate.Rows(intCount1).Item("PayTerm")) <> "" Then strItemBody &= "<b> Payment Term:</b> " & Replace(Trim(dtRate.Rows(intCount1).Item("PayTerm")), "'", "&#039;") & "<br />"
                If Trim(dtRate.Rows(intCount1).Item("PriceTerm")) <> "" Then strItemBody &= "<b> Price Term:</b> " & Replace(Trim(dtRate.Rows(intCount1).Item("PriceTerm")), "'", "&#039;") & "<br />"
                If Trim(dtRate.Rows(intCount1).Item("Currency")) <> "" Then strItemBody &= "<b> Currency:</b> " & Replace(Trim(dtRate.Rows(intCount1).Item("Currency")), "'", "&#039;") & "<br />"
                If Trim(dtRate.Rows(intCount1).Item("ConvertionRate")) <> "" Then strItemBody &= "<b> Conversion Rate:</b> " & Trim(Format(dtRate.Rows(intCount1).Item("ConvertionRate"), "0.###")) & "<br />"
                If Trim(dtRate.Rows(intCount1).Item("MinOrderQty")) <> "" Then strItemBody &= "<b> Min. Order Qty.:</b> " & Trim(Format(dtRate.Rows(intCount1).Item("MinOrderQty"), "0.###")) & "<br />"
                If Trim(dtRate.Rows(intCount1).Item("ComputedPrice")) <> "" Then strItemBody &= "<b> Computed Price:</b> " & Trim(Format(dtRate.Rows(intCount1).Item("ComputedPrice"), "0.###")) & "<br />"
                If Trim(dtRate.Rows(intCount1).Item("Price")) <> "" Then strItemBody &= "<b> Price:</b> " & Trim(Format(dtRate.Rows(intCount1).Item("Price"), "0.###")) & "<br />"
                If Trim(dtRate.Rows(intCount1).Item("Remarks")) <> "" Then strItemBody &= "<b> Remarks:</b> " & Replace(Trim(dtRate.Rows(intCount1).Item("Remarks")), "'", "&#039;") & "<br />"

                strToolTip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strToolTip = "title='header=[Price List &nbsp; ]" _
                                & "body=[<span>" & strItemBody & "</span>]'"
                End If
                '' ---------------------------------------------------------------------------------------------

                If dicPriceListDtlID.ContainsKey(Trim(dtRate.Rows(intCount1).Item("SellingPriceID"))) Then
                    bDefault = (Val(dicPriceListDtlID.Item(Trim(dtRate.Rows(intCount1).Item("SellingPriceID")))) = 1)
                Else : bDefault = False
                End If

                strSomeScript &= "<tr>"
                strSomeScript &= "<td class='BorderLeftSilver BorderBottomSilver'><input type='radio' " & _
                    "id='optProductOfferAddPrice_Default_##ID##_" & intCount1 & "' " & _
                    "name='optProductOfferAddPrice_Default_##ID##' " & _
                    IIf(bDefault OrElse intCount1 = 0 OrElse dtRate.Rows.Count < 2, " checked ", " ") & _
                    "value='1' " & _
                    " onclick=ProductOfferAddItem_SetValue(" & intCount1 & ") />"

                strSomeScript &= "<input type='hidden' id='hdProductOfferAddPrice_SellingPriceID_##ID##_" & intCount1 & "' " & _
                            "name='hdProductOfferAddPrice_SellingPriceID_##ID##_" & intCount1 & "' value='" & Trim(dtRate.Rows(intCount1).Item("SellingPriceID")) & "' />"

                strSomeScript &= "<input type='hidden' id='hdProductOfferAddPrice_Price_##ID##_" & intCount1 & "' " & _
                            "name='hdProductOfferAddPrice_Price_##ID##_" & intCount1 & "' value='" & Trim(Format(dtRate.Rows(intCount1).Item("Price"), "0.###")) & "' />"

                strSomeScript &= "<input type='hidden' id='hdProductOfferAddPrice_Qty_##ID##_" & intCount1 & "' " & _
                            "name='hdProductOfferAddPrice_Qty_##ID##_" & intCount1 & "' value='" & Trim(Format(dtRate.Rows(intCount1).Item("MinOrderQty"), "0.###")) & "' />"

                strSomeScript &= "</td>"

                strSomeScript &= "<td class='BorderLeftSilver BorderBottomSilver'>" & _
                    " <input type='checkbox' name=''chkProductOfferAddPrice_Include_##ID##_" & intCount1 & "' " & _
                    " id='chkProductOfferAddPrice_Include_##ID##_" & intCount1 & "' value='1' " & IIf(dicPriceListDtlID.ContainsKey(Trim(dtRate.Rows(intCount1).Item("SellingPriceID"))), " checked ", "") & " " & _
                    " onclick=ProductOfferAddItem_SetValue(" & intCount1 & ") " & _
                    "/></td>"
                strSomeScript &= "<td " & strToolTip & " class='BorderLeftSilver BorderBottomSilver'>&nbsp;" & Trim(dtRate.Rows(intCount1).Item("PayTerm")) & "&nbsp;</td>"
                strSomeScript &= "<td " & strToolTip & " class='BorderLeftSilver BorderBottomSilver'>&nbsp;" & Trim(dtRate.Rows(intCount1).Item("Currency")) & "&nbsp;</td>"
                strSomeScript &= "<td " & strToolTip & " class='BorderLeftSilver  BorderRightSilver BorderBottomSilver'>&nbsp;" & Trim(Format(dtRate.Rows(intCount1).Item("Price"), "0.###")) & "&nbsp;</td>"
                strSomeScript &= "</tr>"

            Next

            '' ---------------------------------------------------------------------------------------------
            strSomeScript &= "</table>"

            Return strSomeScript

        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append("<style type='text/css'>.MultiListItem { BEHAVIOR: url(HTC/AddItem.htc)}</style>" & vbNewLine)

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ProductOfferEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('PRODUCTOFFERENTRY', ProductOfferEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ---------------------------------------------------------------------- 

            '' ------Product Offer Add Item -----------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductOfferAddItemJS", "Scripts/ProductOfferAddItem.js")
            sbScript.Append(BuildClientSideScript_ProductOfferAddItem())
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- Call Submit -----------------------------------------------------
            sbScript.Append("function callSubmit()	{ " & vbNewLine)
            '' ----- Save Data----------------------------------------------------------------------- 
            If (CommonFxn.CodeGenerationLogic.IsFeedable("15")) Then
                sbScript.Append("   if(IsBlank(GetValueByID('txtOfferNo',''))) {" & vbNewLine)
                sbScript.Append("       alert('Please enter Offer Number!');" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            End If
            '' --------------------------------------------------------------------------------------
            sbScript.Append(" SetValueByID('hdDuplicate', '', '" & strduplicate & "');" & vbNewLine)
            sbScript.Append("   if(IsBlank(GetValueByID('txtOfferName',''))) {" & vbNewLine)
            sbScript.Append("	    alert('Please enter Offer Name!');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   if(IsBlank(GetValueByID('txtCustomer',''))) {" & vbNewLine)
            sbScript.Append("       alert('Please enter Customer!');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            'sbScript.Append("   if(IsBlank(GetValueByID('txtVendor',''))) {" & vbNewLine)
            'sbScript.Append("       alert('Please enter Vendor!');" & vbNewLine)
            'sbScript.Append("       return false;" & vbNewLine)
            'sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   ProductOfferAddItem_Save();" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            'sbScript.Append(" function OpenItemHelp(jHelpID, TxtText, txtID,BtnSelect){" & vbNewLine)
            ''sbScript.Append("  window.open('ItemHelplist.aspx?HelpNo=70&IdField='+txtID+'&TextField='+TxtText+'&BtnField='+BtnSelect+'&TextAlso=T&FieldIndex=-1');" & vbNewLine)
            'sbScript.Append(" OpenFormParamEx(jRootPath+'/PreSales/ProductOffer/ItemHelplist.aspx?HelpNo=70&IdField='+txtID+'&TextField='+TxtText+'&BtnField='+BtnSelect+'&TextAlso=T&FieldIndex=-1',0);" & vbNewLine)
            'sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If blnRefresh Or intCloseMe = 1 Then sbScript.Append("SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)

            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            If (intCloseMe = 1) Then
                sbScript.Append("CloseME();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("jsSetWindowPosition(940, screen.availheight - 20, true);" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class


End Namespace
