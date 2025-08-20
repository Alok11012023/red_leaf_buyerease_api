Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH
    Partial Class SampleInvoiceEntry
        Inherits System.Web.UI.Page

        Public DataSet, Dstemp As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtItem, dtFormConfig As DataTable
        Public dr() As DataRow
        Public strOptionID, strSampleInvoiceID, strRemoveStatus, strCaptionConfigPrefix, strQry, strDescr, strCommunityID, strAuditLog, strsql, strValue, strNewValue As String
        Public intDtFormat, intMode, intStatus, intCloseMe As Integer
        Public blnRefresh, blnItemDirty, blnPadding, blnEditpaymentTerms, blnAddItem, blnAddOffer, blnAddSample As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow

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
            Ajax.Utility.RegisterTypeForAjax(GetType(SampleInvoiceEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            'strSampleInvoiceID = Trim(Request("pRowID"))
            strSampleInvoiceID = IIf(Trim(Request("hdSampleInvoiceID")) = "", Trim(Request("pRowID")), Trim(Request("hdSampleInvoiceID")))
            strDescr = "Sample Invoice"
            intMode = Val(Request("intMode"))
            strCommunityID = Trim(Request("CommunityID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")
            btnDispatched.Attributes.Add("onclick", "return confirm('Are you sure to Mark the Sample Invoice No. " & Chr(34) & Replace(dtHdr.Rows(0).Item("SampleInvoiceNo"), "'", "&#39;") & Chr(34) & " Dispatched'); callSubmit();")
            btnDelivered.Attributes.Add("onclick", "return confirm('Are you sure to Mark the Sample Invoice No. " & Chr(34) & Replace(dtHdr.Rows(0).Item("SampleInvoiceNo"), "'", "&#39;") & Chr(34) & " Delivered'); callSubmit();")
            btnReady.Attributes.Add("onclick", "return confirm('Are you sure to Ready the Sample Invoice No. " & Chr(34) & Replace(dtHdr.Rows(0).Item("SampleInvoiceNo"), "'", "&#39;") & Chr(34) & "'); callSubmit();")
            btnDelete.Attributes.Add("onclick", "return confirm('Are you sure to Delete the Sample Invoice No. " & Chr(34) & Replace(dtHdr.Rows(0).Item("SampleInvoiceNo"), "'", "&#39;") & Chr(34) & "')")
            btnRemove.Attributes.Add("onclick", "return callItemDelete()")
            Me.Title = strDescr

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("SampleInvoiceEntry")
            'If blnRefresh = True And intCloseMe = 0 Then
            '    LoadDataTables()
            'End If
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
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            '-------- Load Header ---------------------------------------------
            strQry = " Select SIHdr.pRowID, SIHdr.SampleInvoiceNo as SampleInvoiceNo, SIHdr.SampleDate,  ISNULL(SIHdr.Status,0) As Status," & _
                        " ISNULL(SIHdr.BuyerID,'') as BuyerID,  ISNULL(Buyer.DisplayName,'') As Buyer, " & _
                        " ISNULL(SIHdr.CompanyID,'') as CompanyID,    ISNULL(Comp.DisplayName,'') As Company, " & _
                        " ISNULL(SIHdr.CustomerID,'') As CustomerID,ISNULL(Cust.DisplayName,'') as Customer, " & _
                        " ISNULL(SIHdr.DeptID,'') As DeptID, ISNULL(Dept.MainDescr,'') as Department, " & _
                        " ISNULL(SIHdr.CurrencyID,'') as CurrencyID,  ISNULL(Curr.MainDescr,'') as Currency, " & _
                        " ISNULL(SIHdr.PriceTermID,'') as PriceTermID,  ISNULL(PurTerm.MainDescr,'') as PriceTerm,  " & _
                        " ISNULL(SIHdr.PaymentID, '') as PaymentID,  ISNULL(PayTerm.MainDescr,'') as PaymentTerm,   " & _
                        " ISNULL(SIHdr.SeasonID,'') as SeasonID, ISNULL(Season.MainDescr,'') as Season, " & _
                        " ISNULL(SIHdr.Shipvia,'') as Shipvia, ISNULL(Shipvia.MainDescr,'') as ShipviaDescr, " & _
                        " ISNULL(SIHdr.ShipmentPort,'') as ShipmentPort, ISNULL(gdPortS.MainDescr,'') as ShipmentPortDescr, " & _
                        " ISNULL(SIHdr.DischargePort,'') as DischargePort, ISNULL(gdPortD.MainDescr,'') as DischargePortDescr, " & _
                        " ISNULL(SIHdr.AwbNo,'') as AwbNo, SIHdr.AWBDate, ISNULL(SIHdr.AWBRemarks,'') as AWBRemarks, " & _
                        " SIHdr.DeliveryDate , ISNULL(SIHdr.DeliveryRemarks,'') as DeliveryRemarks, " & _
                        " DateAdd(ss,2,SIHdr.recAddDt) recAddDt,  DateAdd(ss,2,SIHdr.recDt) recDt,  ISNULL(um.UserName,'') As recUserName, " & _
                        " ISNULL(Addum.UserName,'') As recAddUserName, ISNULL(SIHdr.InvoiceRemarks,'') AS InvoiceRemarks, ISNULL(SIHdr.NetAmount,'') AS NetAmount," & _
                        " (Select Count(*) from Enclosures e2 Where e2.ContextType = '85' And e2.ContextID = SIHdr.pRowID And e2.IsMandatory = 0) As EnclCount," & _
                        " ISNULL(SIHdr.SampleInvoiceSrNo,0) as SrNo  " & _
                        " " & _
                        " From Sample_InvoiceHdr SIHdr " & _
                        " Left Join AssoHeader Cust On Cust.pRowID = SIHdr.CustomerID  " & _
                        " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SIHdr.DeptID  " & _
                        " Left Join AssoContact Buyer On Buyer.pRowID = SIHdr.BuyerID   And Buyer.ContType <= '30' " & _
                        " Left Join AssoHeader Comp On Comp.pRowID = SIHdr.CompanyID  " & _
                        " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID  " & _
                        " Left Join GenMst PurTerm On PurTerm.pGenRowID = SIHdr.PriceTermID  And PurTerm.GenID = '165'" & _
                        " Left Join GenMst PayTerm On PayTerm.pGenRowID = SIHdr.PaymentID  And PayTerm.GenID = '170' " & _
                        " Left Join GenMst Curr On Curr.pGenRowID = SIHdr.CurrencyID  And Curr.GenID = '180'" & _
                        " Left Join GenMst Season On Season.pGenRowID = SIHdr.SeasonID  And Season.GenID = '005'" & _
                        " Left Join GenMst Shipvia On Shipvia.pGenRowID = SIHdr.Shipvia  " & _
                        " Left Join GenMst gdPortS On gdPortS.pGenRowID = SIHdr.ShipmentPort " & _
                        " Left Join GenMst gdPortD On gdPortD.pGenRowID = SIHdr.DischargePort " & _
                        " Left Join UserMaster um On um.pUserID = SIHdr.recUser  " & _
                        " Left Join UserMaster Addum On Addum.pUserID = SIHdr.recAddUser  " & _
                        " Where 1=1"
            If strSampleInvoiceID <> "" Then
                strQry &= " And SIHdr.pRowID =  '" & strSampleInvoiceID & "' "
            Else
                strQry &= " And SIHdr.pRowID =  '' "
            End If

            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables.Count > 0 Then
                dtHdr = DataSet.Tables(0)
            End If
            '----- Audit Log --------------------------------------------------
            If dtHdr.Rows.Count > 0 Then
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                    strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                End If
            End If

            If DataSet.Tables.Count > 0 Then
                If strSampleInvoiceID = "" Then
                    AddRowProductHdr()
                End If
            End If
            If dtHdr.Rows.Count > 0 Then
                intStatus = Val(dtHdr.Rows(0).Item("Status"))
            End If

            CheckMode()
            ' ----- Load Documents Menu ----------------------------------------
            BuildDocMenu()
            ' ------------------------------------------------------------------

            LoadItemData()
            'CheckMode()

            Return True
        End Function
        Private Function LoadItemData() As Boolean
            strQry = "SELECT itm.pRowID,  ISNULL(itm.ItemID,'') as ItemID, ISNULL(itm.ItemCode,'') as ItemCode, " & _
                    " ISNULL(itm.Particulars,'') as Particulars,ISNULL(itm.Price,'') as Price , " & _
                    " ISNULL(itm.Sample_Qty,'') as Qty, ISNULL(itm.ShipVia,'') as ShipViaID, ISNULL(GenS.MainDescr,'') as ShipVia, " & _
                    " ISNULL(itm.ColorID,'') as 'ColorID', ISNULL(GenC.MainDescr,'') as 'Color', ISNULL(itm.CBM,'') as CBM, ISNULL(itm.GrossWeight,'') as GrossWeight, " & _
                    " ISNULL(itm.NetWeight,'') as NetWeight,ISNULL(itm.sType,0) As sType, ISNUll(itm.RefID,'') as RefID, " & _
                    " ISNULL(itm.Amount,'') as Amount, ISNULL(itm.Status,'0') as itmStatus, 0 as RemoveFlag, itm.InnerQty, itm.MasterQty " & _
                    " FROM Sample_InvoiceDtl itm " & _
                    " Inner Join Sample_InvoiceHdr Hdr on Hdr.pRowID=itm.SampleIncHdrID " & _
                    " Left Join GenMst GenS on GenS.pGenRowID =itm.ShipVia " & _
                    " Left Join GenMst GenC on GenC.GenID ='010' and GenC.pGenRowID = itm.ColorID " & _
                    " Where 1=1"
            If strSampleInvoiceID <> "" Then
                strQry &= "And itm.SampleIncHdrID = '" & strSampleInvoiceID & "'"
            Else
                strQry &= "And 1=2"
            End If
            DataSet = CommonFxn.GetData(strQry)
            dtItem = DataSet.Tables(0)
            Return True
        End Function
        Private Sub CheckMode()
            Dim blnApprove, blnDelete As Boolean
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            blnAddItem = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "041")
            blnAddOffer = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "042")
            blnAddSample = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "043")


            ' ---- Set Header Level Buttons --------------------------------------------------
            btnSubmit.Visible = (intStatus = 0 Or intStatus = 20) And blnApprove And intMode <> 0
            btnReady.Visible = (intStatus = 0 And blnApprove And strSampleInvoiceID <> "")
            btnDelete.Visible = (intStatus = 0 And blnDelete) And strSampleInvoiceID <> ""
            btnDispatched.Visible = intStatus = 20 And strSampleInvoiceID <> ""
            btnDelivered.Visible = (intStatus = 60) And strSampleInvoiceID <> ""
            btnRework.Visible = (intStatus = 50 Or intStatus = 20) And blnApprove And strSampleInvoiceID <> ""
            btnCancel.Visible = (intStatus <> 50 Or intStatus = 60) And intStatus <> 65 And blnApprove And strSampleInvoiceID <> ""

            ' ---- Set Item Level Buttons ----------------------------------------------------            ' 
            btnRemove.Visible = (Val(dtHdr.Rows(0)("Status")) = 0) 'And blnDelete 
            ' --------------------------------------------------------------------------------
        End Sub
        Private Sub BuildDocMenu()

            mnuDocPrint.Items.Clear()
            Dim c1MenuItem As New C1MenuItem
            ' === Build Menu =================================

            ' --- Save Invoice ---------------------
            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, IIf(strSampleInvoiceID = "", "Save", "Update"), "javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Ready Invoice ------------------------------
            If btnReady.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Ready", "javascript:ClickServerSizeButton(" & Chr(34) & btnReady.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Dispatch Invoice --------------------------
            If btnDispatched.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Dispatch", "javascript:ClickServerSizeButton(" & Chr(34) & btnDispatched.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Delivered Invoice --------------------------
            If btnDelivered.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Delivered", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelivered.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Cancel Invoice -----------------------------
            If btnCancel.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Cancel", "javascript:CancelSI()")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If

            ' ------------------------------------------------

            ' --- Delete Invoice ----------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Rework Invoice ----------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Print Invoice ----------------------------
            If Trim(strSampleInvoiceID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Print", "javascript:jsCallMasterForm('PDF_VIA_CR',1,'" & strOptionID & "','" & Trim(strSampleInvoiceID) & "','SAMINV','Sample_Invoice')")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            mnuDocPrint.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick    '', btnApprove.ServerClick
            Dim blnHdrDirty As Boolean

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = GetSIHeader()
            blnItemDirty = GetItemDetails()
            ' -------------------------------------------------------------------------

            ' -- Server Size Validation -----------------------------------------------
            If Not ServerSideValidation(strSampleInvoiceID) Then Exit Sub
            ' -------------------------------------------------------------------------

            ' -- Save Data ------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            If blnHdrDirty Then
                If Not SaveSIHdr(strSampleInvoiceID, "") Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update SI Header!")
                    Exit Sub
                End If

            End If

            ' ------------------------------Save Item Details  ------------------------------
            If blnItemDirty Then
                If Not SaveItem() Then
                    ErrorCode2Msg("Could not Update SI Item!")
                    Exit Sub
                End If
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            LoadDataTables()
            blnRefresh = True

        End Sub
        Private Function SaveSIHdr(ByVal strPOID As String, ByVal strPOStatus As String) As Boolean
            If Trim(dtHdr.Rows(0).Item("SampleInvoiceNo")) = "" Then dtHdr.Rows(0).Item("SampleInvoiceNo") = FrontObject.removeZeros(strPOID, 3)

            If Trim(strPOID) = "" Then
                strPOID = CommonFxn.GenerateNewID("Sample_InvoiceHdr")
                strQry = " INSERT INTO Sample_InvoiceHdr (pRowID,LocID,SampleInvoiceNo,SampleInvoiceSrNo," & _
                " SampleDate, CompanyID, CustomerID, DeptID, BuyerID, SeasonID, CurrencyID, PriceTermID, " & _
                " PaymentID,InvoiceRemarks,NetAmount,recEnable,recDirty,recAddUser,recAddDt,recUser,recDt, ediDt," & _
                 "ShipVia,AwbNo,AWBDate,AWBRemarks,DeliveryDate ,DeliveryRemarks,ShipmentPort,DischargePort) " & _
                    " VALUES ( '" & strPOID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "','" & dtHdr.Rows(0)("SampleInvoiceNo") & "', " & dtHdr.Rows(0)("SrNo") & ",  " & _
                    "  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("SampleDate"), intDtFormat), intDtFormat) & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CompanyID") & "'") & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("DeptId")) = "", "Null", "'" & dtHdr.Rows(0).Item("DeptId") & "'") & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("PaymentID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PaymentID") & "'") & ", " & _
                    "  '" & Trim(dtHdr.Rows(0).Item("InvoiceRemarks")) & "', '" & Trim(dtHdr.Rows(0).Item("NetAmount")) & "'," & _
                    "  1,0,'" & CommonFxn.User.ID & "',getdate(), '" & CommonFxn.User.ID & "',getdate(),getdate()," & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("ShipVia")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipVia") & "'") & ", " & _
                     "  " & IIf(Trim(dtHdr.Rows(0).Item("AwbNo")) = "", "Null", "'" & dtHdr.Rows(0).Item("AwbNo") & "'") & ", " & _
                    "  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AWBDate"), intDtFormat), intDtFormat) & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("AWBRemarks")) = "", "Null", "'" & dtHdr.Rows(0).Item("AWBRemarks") & "'") & ", " & _
                    "  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DeliveryDate"), intDtFormat), intDtFormat) & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("DeliveryRemarks")) = "", "Null", "'" & dtHdr.Rows(0).Item("DeliveryRemarks") & "'") & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("ShipmentPort")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipmentPort") & "'") & ", " & _
                    "  " & IIf(Trim(dtHdr.Rows(0).Item("DischargePort")) = "", "Null", "'" & dtHdr.Rows(0).Item("DischargePort") & "'") & ")"

            Else
                strQry = " Update Sample_InvoiceHdr set " & _
                    " SampleInvoiceNo = '" & dtHdr.Rows(0).Item("SampleInvoiceNo") & "', " & _
                    " SampleDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("SampleDate"), intDtFormat), intDtFormat) & ", " & _
                    " BuyerID = " & IIf(Trim(dtHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                    " DeptID = " & IIf(Trim(dtHdr.Rows(0).Item("DeptID")) = "", "Null", "'" & dtHdr.Rows(0).Item("DeptID") & "'") & ", " & _
                    " SeasonID = " & IIf(Trim(dtHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                    " CurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                    " PriceTermID = " & IIf(Trim(dtHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                    " PaymentID = " & IIf(Trim(dtHdr.Rows(0).Item("PaymentID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PaymentID") & "'") & ", " & _
                    " ShipVia = " & IIf(Trim(dtHdr.Rows(0).Item("ShipVia")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipVia") & "'") & ", " & _
                    " DischargePort = " & IIf(Trim(dtHdr.Rows(0).Item("DischargePort")) = "", "Null", "'" & dtHdr.Rows(0).Item("DischargePort") & "'") & ", " & _
                    " ShipmentPort = " & IIf(Trim(dtHdr.Rows(0).Item("ShipmentPort")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipmentPort") & "'") & ", " & _
                    " AwbNo = '" & Replace(Trim(dtHdr.Rows(0).Item("AwbNo")), "'", "''") & "', " & _
                    " AWBRemarks = '" & Replace(Trim(dtHdr.Rows(0).Item("AWBRemarks")), "'", "''") & "', " & _
                    " DeliveryRemarks = '" & Replace(Trim(dtHdr.Rows(0).Item("DeliveryRemarks")), "'", "''") & "', " & _
                    " InvoiceRemarks = '" & Replace(Trim(dtHdr.Rows(0).Item("InvoiceRemarks")), "'", "''") & "', " & _
                    " AWBDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AWBDate"), intDtFormat), intDtFormat) & ", " & _
                    " DeliveryDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DeliveryDate"), intDtFormat), intDtFormat) & ", " & _
                    " NetAmount = '" & Trim(dtHdr.Rows(0).Item("NetAmount")) & "', " & _
                    " recUser = '" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & strPOID & "'"

            End If

            If CommonFxn.ExecuteQuery(strQry, strPOID, "Updation", "Sample_InvoiceHdr") < 0 Then
                strsql = "|" & CommonFxn.ErrObj.ErrorMessage & vbNewLine & strQry & "|"
                Return False
            End If

            strSampleInvoiceID = strPOID
            Return True
        End Function
        Private Function SaveItem() As Boolean
            Dim strpNewRowID, strpNewProcRowID, strQry As String
            Dim intLoop As Integer
            strQry = ""

            strpNewRowID = ""
            strpNewProcRowID = ""
            For intLoop = 0 To dtItem.Rows.Count - 1
                If Val(Trim(dtItem.Rows(intLoop).Item("RemoveFlag"))) = 1 Then
                    strQry = "Delete from Sample_InvoiceDtl " & _
                    " where pRowID ='" & Trim(dtItem.Rows(intLoop).Item("pRowId")) & "' and SampleIncHdrID = '" & strSampleInvoiceID & "'"

                ElseIf Trim(dtItem.Rows(intLoop).Item("pRowId")) = "" Then
                    strpNewRowID = CommonFxn.GenerateNewID("Sample_InvoiceDtl")

                    strQry = "Insert into Sample_InvoiceDtl " & _
                    " (pRowID, LocID, SampleIncHdrID, Particulars, ItemCode, sType, ItemID, NetWeight, CBM, GrossWeight, ColorID, Sample_Qty,  Price,  Amount, recEnable, recDirty, recUser, recDt, recAdddt,status, InnerQty, MasterQty) " & _
                    " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strSampleInvoiceID & "', " & _
                    " " & IIf(Trim(dtItem.Rows(intLoop).Item("Particulars")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("Particulars"), "'", "''") & "'") & ", " & _
                    " '" & Replace(dtItem.Rows(intLoop).Item("ItemCode"), "'", "''") & "', " & _
                    " '" & dtItem.Rows(intLoop).Item("sType") & "', " & _
                    " '" & dtItem.Rows(intLoop).Item("ItemID") & "', " & _
                    " '" & dtItem.Rows(intLoop).Item("NetWeight") & "', " & _
                    " '" & dtItem.Rows(intLoop).Item("CBM") & "', " & _
                    " '" & dtItem.Rows(intLoop).Item("GrossWeight") & "', " & _
                    " " & IIf(Trim(dtItem.Rows(intLoop).Item("ColorID")) = "", "Null", "'" & dtItem.Rows(intLoop).Item("ColorID") & "'") & ", " & _
                    " '" & dtItem.Rows(intLoop).Item("Qty") & "', " & _
                    " '" & dtItem.Rows(intLoop).Item("Price") & "', " & _
                    " '" & dtItem.Rows(intLoop).Item("Amount") & "', " & _
                    " 1,0, '" & CommonFxn.User.ID & "',getdate(),getdate(),'00'," & _
                    " '" & dtItem.Rows(intLoop).Item("InnerQty") & "', " & _
                    " '" & dtItem.Rows(intLoop).Item("MasterQty") & "' " & _
                    ")"
                Else
                    strpNewRowID = Trim(dtItem.Rows(intLoop).Item("pRowId"))
                    strQry = "Update Sample_InvoiceDtl Set " & _
                    "  Particulars = " & IIf(Trim(dtItem.Rows(intLoop).Item("Particulars")) = "", "Null", "'" & Replace(dtItem.Rows(intLoop).Item("Particulars"), "'", "''") & "'") & "," & _
                    " ItemCode ='" & Replace(dtItem.Rows(intLoop).Item("ItemCode"), "'", "''") & "'," & _
                    " ItemID ='" & dtItem.Rows(intLoop).Item("ItemID") & "'," & _
                    " NetWeight='" & dtItem.Rows(intLoop).Item("NetWeight") & "'," & _
                    " CBM = " & dtItem.Rows(intLoop).Item("CBM") & "," & _
                    " GrossWeight = " & dtItem.Rows(intLoop).Item("GrossWeight") & "," & _
                    " ColorID = " & IIf(Trim(dtItem.Rows(intLoop).Item("ColorID")) = "", "Null", "'" & dtItem.Rows(intLoop).Item("ColorID") & "'") & "," & _
                    " Sample_Qty = " & dtItem.Rows(intLoop).Item("Qty") & "," & _
                    " Price =" & dtItem.Rows(intLoop).Item("Price") & "," & _
                    " Amount = " & dtItem.Rows(intLoop).Item("Amount") & ", " & _
                    " InnerQty = " & dtItem.Rows(intLoop).Item("InnerQty") & ", " & _
                    " MasterQty = " & dtItem.Rows(intLoop).Item("MasterQty") & ", " & _
                    " recEnable=1, recUser ='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                    " where pRowID ='" & Trim(dtItem.Rows(intLoop).Item("pRowId")) & "' and SampleIncHdrID = '" & strSampleInvoiceID & "'"
                End If

                If CommonFxn.ExecuteQuery(strQry, strSampleInvoiceID & "|" & strpNewRowID, "Sample Invoice Item", "Sample_InvoiceDtl") < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
                    Return False
                End If

            Next


            Return True
            ''''''''''''''''''''''''End Save Item'''''''''''''''''''

        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
        Private Function ServerSideValidation(ByVal strID As String) As Boolean

            If Trim(strID) <> "" Then
                strQry = " Select pRowID From Sample_InvoiceHdr " & _
                    " Where CustomerID = '" & dtHdr.Rows(0).Item("CustomerID") & "' " & _
                    "       And DeptID " & IIf(Trim(dtHdr.Rows(0).Item("DeptID")) = "", "is null", "='" & dtHdr.Rows(0).Item("DeptID") & "'") & " " & _
                    "       And CompanyID " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "is null", "='" & dtHdr.Rows(0).Item("CompanyID") & "'") & " " & _
                    "       And SampleInvoiceNo = '" & Replace(dtHdr.Rows(0).Item("SampleInvoiceNo"), "'", "''") & "' " & _
                    "       And pRowID <> '" & strID & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Sample Invoice already exists for the  Customer & Department !!!")
                    Return False
                End If
            End If

            Return True
        End Function
#End Region

#Region " Get Data "
        Private Function GetSIHeader() As Boolean
            Dim blnDirty, blnADirty() As Boolean
            ReDim blnADirty(1)

            blnDirty = True
            blnDirty = GetOneValuesToOneField("SampleInvoiceNo", Trim(Request("txtSampleInvoiceNo")), blnDirty)
            blnDirty = GetOneValuesToOneField("SampleDate", Trim(Request("txtInvoiceDate")), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("Shipvia", Trim(Request("hdShipvia")), blnDirty)
            blnDirty = GetOneValuesToOneField("CustomerID", Trim(Request("hdCustomerID")), blnDirty)
            blnDirty = GetOneValuesToOneField("CompanyID", Trim(Request("hdCompanyID")), blnDirty)
            blnDirty = GetOneValuesToOneField("ShipmentPort", Trim(Request("hdShipmentPortID")), blnDirty)
            blnDirty = GetOneValuesToOneField("DischargePort", Trim(Request("hdDischargePortID")), blnDirty)
            blnDirty = GetOneValuesToOneField("DeptID", Trim(Request("hdDepartmentID")), blnDirty)
            blnDirty = GetOneValuesToOneField("BuyerID", Trim(Request("hdBuyerID")), blnDirty)
            blnDirty = GetOneValuesToOneField("SeasonID", Trim(Request("hdSeasonID")), blnDirty)
            blnDirty = GetOneValuesToOneField("CurrencyID", Trim(Request("hdCurrencyID")), blnDirty)
            blnDirty = GetOneValuesToOneField("PriceTermID", Trim(Request("hdPriceID")), blnDirty)
            blnDirty = GetOneValuesToOneField("PaymentID", Trim(Request("hdPaymentTermID")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvoiceRemarks", Trim(Request("txtInvoiceRemarks")), blnDirty)

            blnDirty = GetOneValuesToOneField("AwbNo", Trim(Request("txtAWBno")), blnDirty)
            blnDirty = GetOneValuesToOneField("AWBDate", Trim(Request("txtAWBDate")), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("AWBRemarks", Trim(Request("txtAWBRemarks")), blnDirty)
            blnDirty = GetOneValuesToOneField("DeliveryDate", Trim(Request("txtDeliveryDate")), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("DeliveryRemarks", Trim(Request("txtDeliveryRemarks")), blnDirty)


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
                If dtHdr.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
#End Region

#Region " Update Status "
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCancel.ServerClick, btnReady.ServerClick, btnRework.ServerClick, btnDelivered.ServerClick, btnDispatched.ServerClick
            Dim strErrMsg, strStatus As String

            btnSubmit_ServerClick(btnSubmit, New EventArgs())

            strStatus = IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNDELIVERED", "65", IIf(UCase(sender.id) = "BTNREADY", "20", IIf(UCase(sender.id) = "BTNDISPATCHED", "60", "00"))))
            If intStatus >= 60 Then
                strStatus = IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNDELIVERED", "65", IIf(UCase(sender.id) = "BTNREADY", "20", IIf(UCase(sender.id) = "BTNDISPATCHED", "60", "20"))))
            End If

            strErrMsg = POFxn.SaveSample_InvoiceStatus(intStatus & "|" & strSampleInvoiceID, strStatus, Trim(Request("hdCancelReason")))
            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If
            intCloseMe = IIf(InStr("--BTNCANCEL--BTNDELETE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables()
            blnRefresh = True
        End Sub
        Protected Function SaveItemSIStatus(ByVal strPOID As String, ByVal strStatus As String) As String

            strQry = " Update Sample_InvoiceDtl Set Status = '" & strStatus & "', "

            strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strPOID & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                Return "Cannot set status"
            End If
            Return ""
        End Function
#End Region

#Region " Delete SI "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strTemp As String
            strTemp = POFxn.RemoveSample_Invoice(intStatus & "|" & strSampleInvoiceID)
            ErrorCode2Msg(strTemp)
            intCloseMe = IIf(Trim(strTemp) <> "", 0, 1)
            blnRefresh = True
        End Sub
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strTemp, arrCheck(), arrchk() As String
            Dim i As Integer
            Dim blnError As Boolean
            If Trim(Request("hdItemDtl")) = "" Then Exit Sub
            arrCheck = Split(Trim(Request("hdItemDtl")), "|~!")
            For i = 0 To arrCheck.Length - 1
                arrchk = Split(arrCheck(i), "|")
                strTemp = RemoveItemSI(arrchk(0))
                If Not blnError Then blnError = Trim(strTemp) <> ""
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) <> "", 0, 1) & "`" & arrchk(1)
            Next
            If blnError Then ErrorCode2Msg("Some of the item(s) could not be removed")
            blnRefresh = True
            LoadDataTables()

        End Sub
        Public Function RemoveItemSI(ByVal strItemID As String) As String
            Dim intCanDelete As Int16
            intCanDelete = 0
            intCanDelete = IIf(CommonFxn.CheckForeignKey("Sample_InvoiceHdr", "", strItemID), -1, 0)

            '--------------- Sample Invoice Item Dtl ------------------
            If intCanDelete >= 0 Then
                strQry = "Delete Sample_InvoiceDtl Where pRowID = '" & strItemID & "' "
                intCanDelete = CommonFxn.ExecuteQuery(strQry, strItemID, "Delete Items of Sample_InvoiceDtl ", "Sample_InvoiceDtl")
            End If
            If intCanDelete < 0 Then
                Return "Could not Delete this Item"
            Else
                Return ""
            End If
        End Function
#End Region

#Region " Associated Child "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function AddSelectedItem(ByVal strItemID As String, ByVal strColorID As String, ByVal strCompanyID As String, ByVal strCustomerID As String, ByVal strVendorID As String, ByVal sType As Integer, ByVal blnAddRow As Boolean) As String
            Dim strAddString, strQry As String
            Dim dsItem As DataSet

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = ""
            If sType > 2 Or sType < 0 Then
                Return ""
            End If
            Select Case sType
                Case 0
                    strQry = " Select im.itemNo, im.ItemDescr, ISNULL(im.prowid,'') as itemID," & _
                                 IIf(Trim(strColorID) <> "", "col.Maindescr as Color,", "'' as Color,") & _
                                 IIf(Trim(strColorID) <> "", "'" & strColorID & "' as ColorID, ", "'' as ColorID,") & _
                                 " ISNULL(im.CBM,0) As CBM, ISNULL(im.Weight,0) As Weight,ISNULL(im.cost1,0) As Cost " & _
                                 " from itemmst im " & _
                                 " left join dbo.SampleRqstHdr sr on sr.itemid=im.prowid " & _
                                  IIf(Trim(strCompanyID) <> "", " and sr.companyid='" & strCompanyID & "'", "") & _
                                 IIf(Trim(strVendorID) <> "", " and sr.vendorid='" & strVendorID & "'", "") & _
                                 IIf(Trim(strColorID) <> "", " left join gdColor col on col.pGenRowId='" & strColorID & "'", "") & _
                                 " where im.prowid='" & strItemID & "' " & _
                                 " group by im.itemNo, im.ItemDescr,im.prowid, ISNULL(im.CBM,0), ISNULL(im.Weight,0), ISNULL(im.cost1,0)" & _
                                 IIf(Trim(strColorID) <> "", ", col.Maindescr ", "")

                Case 1
                    strQry = " Select im.itemNo, im.ItemDescr, ISNULL(im.prowid,'') as itemID," & _
                             " ISNULL(col.mainDescr,'') as Color, ISNULL(col.pGenRowId,'') as colorID, " & _
                             " ISNULL(im.CBM,0) As CBM, ISNULL(im.Weight,0) As Weight,ISNULL(im.cost1,0) As Cost " & _
                             " from  dbo.SampleRqstHdr sr  " & _
                             " inner join itemmst im on sr.itemid=im.prowid " & _
                             " left join gdColor col on col.pGenRowId=sr.ColorID " & _
                             " where sr.prowid='" & strItemID & "' " & _
                             IIf(Trim(strCustomerID) <> "", " and sr.CustomerID='" & strCustomerID & "'", "") & _
                             IIf(Trim(strVendorID) <> "", " and sr.vendorid='" & strVendorID & "'", "") & _
                             " group by im.itemNo, im.ItemDescr, im.prowid,ISNULL(im.CBM,0), ISNULL(im.Weight,0), ISNULL(im.cost1,0), isNull(col.Maindescr,''),isnull(col.pGenRowId,'') "
                Case 2
                    strQry = " Select im.itemNo, im.ItemDescr,ISNULL(im.prowid,'') as itemID, " & _
                            " ISNULL(PoOfDtl.cbm,ISNULL(im.CBM,0)) As CBM, ISNULL(im.Weight,0) As Weight, ISNULL(im.cost1,0) As Cost, ISNULL(col.mainDescr,'') as Color, " & _
                            " ISNULL(col.pGenRowid,'') As ColorID  from itemmst im " & _
                            " left join Product_OfferDtl PoOfDtl on PoOfDtl.StyleID=im.prowid  " & _
                            " Inner Join Product_OfferHdr PoOfHdr On PoOfHdr.pRowID = POOfDtl.OfferHdrID " & _
                             IIf(Trim(strCompanyID) <> "", " and PoOfHdr.companyid='" & strCompanyID & "'", "") & _
                             IIf(Trim(strCustomerID) <> "", " and PoOfHdr.customerid='" & strCustomerID & "'", "") & _
                             IIf(Trim(strVendorID) <> "", " and PoOfHdr.vendorid='" & strVendorID & "'", "") & _
                            " left  Join genmst col On col.pGenRowId=  POOfDtl.colorID " & _
                            " where  PoOfDtl.prowid = '" & strItemID & "'"
            End Select

            strQry &= " " & Chr(253) & " " & _
                " select top 1 * from genmst where genid=175 "

            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(1).Rows.Count < 1 Then Return ""

            If Not blnAddRow Then Return Trim(dsItem.Tables(0).Rows(0)("itemId")) & "|" & dsItem.Tables(0).Rows(0)("ColorID") & "|" & sType

            strAddString = "SampleInvoice_AddItem('" & Trim(dsItem.Tables(0).Rows(0)("itemId")) & "','" & strItemID & "','" & FrontObject.removeZeros(Trim(dsItem.Tables(0).Rows(0)("itemNo")), 3) & "', '" & _
            FrontObject.FixJSText(Trim(dsItem.Tables(0).Rows(0)("ItemDescr"))) & "','" & Trim(dsItem.Tables(0).Rows(0)("ColorID")) & "','" & Trim(dsItem.Tables(0).Rows(0)("Color")) & _
              "', '0','" & Val(dsItem.Tables(0).Rows(0)("Cost")) & "','0','" & Val(dsItem.Tables(0).Rows(0)("CBM")) & "', '0', '" & Val(dsItem.Tables(0).Rows(0)("Weight")) & "'," & _
              "'" & sType & "','','0','-1','0','0');"

            Return strAddString
        End Function
#End Region

        Private Sub AddRowProductHdr()
            Dim drHdr As DataRow
            Dim strSrQry As String
            If Not dtHdr Is Nothing Then
                drHdr = dtHdr.NewRow()
                drHdr("pRowID") = Trim(CommonFxn.GenerateNewID("Sample_InvoiceHdr"))

                If Not CommonFxn.CodeGenerationLogic.IsFeedable("18") Then
                    strSrQry = "Select ISNULL(MAX(SampleInvoiceSrNo),0) As SrNo From Sample_InvoiceHdr " & _
                             " Where 1=1 "
                    Dstemp = CommonFxn.GetData(strSrQry)
                    drHdr("SampleInvoiceNo") = Trim(FrontObject.RetrieveInfo("userData22", "GenID = '72' And MainID = '18'And SubID = '18'", "SubDescr")) & "-" & Trim((Convert.ToInt16(Dstemp.Tables(0).Rows(0)("SrNo")) + 1).ToString("0000"))
                    drHdr("SrNo") = Convert.ToInt16(Dstemp.Tables(0).Rows(0)("SrNo")) + 1
                Else
                    drHdr("SampleInvoiceNo") = ""
                    drHdr("SrNo") = 0
                End If

                drHdr("SampleDate") = DateTime.Now
                drHdr("Status") = 0
                drHdr("CustomerID") = ""
                drHdr("Customer") = ""
                drHdr("AWBNo") = ""
                drHdr("AWBRemarks") = ""
                drHdr("DeliveryRemarks") = ""
                drHdr("DeptID") = ""
                drHdr("Department") = ""
                drHdr("BuyerID") = ""
                drHdr("Buyer") = ""
                drHdr("CompanyID") = ""
                drHdr("Company") = ""
                drHdr("InvoiceRemarks") = ""
                drHdr("CurrencyID") = ""
                drHdr("Currency") = ""
                drHdr("PriceTerm") = ""
                drHdr("PriceTermID") = ""
                drHdr("PaymentID") = ""
                drHdr("PaymentTerm") = ""
                drHdr("PaymentID") = ""
                drHdr("Shipvia") = ""
                drHdr("ShipviaDescr") = ""
                drHdr("SeasonID") = ""
                drHdr("Season") = ""
                drHdr("ShipmentPort") = ""
                drHdr("ShipmentPortDescr") = ""
                drHdr("DischargePort") = ""
                drHdr("DischargePortDescr") = ""
                drHdr("recAddDt") = DateTime.Now
                drHdr("recDt") = DateTime.Now
                drHdr("recUserName") = ""
                drHdr("recAddUserName") = ""
                drHdr("NetAmount") = 0
                drHdr("EnclCount") = 0

                dtHdr.Rows.Add(drHdr)


            End If
        End Sub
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

                dr = dtItem.Select("pRowID='" & Trim(arrOneItemDtl(12)) & "'")
                If dr.Length > 0 Then
                    dr(0)("pRowID") = Trim(arrOneItemDtl(12))
                    dr(0)("ItemID") = arrOneItemDtl(0)
                    dr(0)("RefID") = arrOneItemDtl(13)
                    dr(0)("ItemCode") = arrOneItemDtl(1)
                    dr(0)("Particulars") = arrOneItemDtl(2)
                    dr(0)("Price") = Val(arrOneItemDtl(3))
                    dr(0)("Qty") = Val(arrOneItemDtl(4))
                    dr(0)("Amount") = Val(arrOneItemDtl(5))
                    dr(0)("CBM") = Val(arrOneItemDtl(6))
                    dr(0)("GrossWeight") = Val(arrOneItemDtl(7))
                    dr(0)("ColorID") = arrOneItemDtl(8)
                    dr(0)("NetWeight") = Val(arrOneItemDtl(9))
                    dr(0)("sType") = Val(arrOneItemDtl(10))
                    dr(0)("RemoveFlag") = Val(arrOneItemDtl(11))
                    dr(0)("InnerQty") = Val(arrOneItemDtl(14))
                    dr(0)("MasterQty") = Val(arrOneItemDtl(15))
                    dtItem.AcceptChanges()
                    GetItemDetails = True
                Else
                    If Val(arrOneItemDtl(11)) > 0 Then Continue For
                    drnew = dtItem.NewRow()
                    drnew("pRowID") = ""
                    drnew("ItemID") = arrOneItemDtl(0)
                    drnew("RefID") = arrOneItemDtl(13)
                    drnew("ItemCode") = arrOneItemDtl(1)
                    drnew("Particulars") = arrOneItemDtl(2)
                    drnew("Price") = Val(arrOneItemDtl(3))
                    drnew("Qty") = Val(arrOneItemDtl(4))
                    drnew("Amount") = Val(arrOneItemDtl(5))
                    drnew("CBM") = Val(arrOneItemDtl(6))
                    drnew("GrossWeight") = Val(arrOneItemDtl(7))
                    drnew("ColorID") = arrOneItemDtl(8)
                    drnew("NetWeight") = Val(arrOneItemDtl(9))
                    drnew("sType") = Val(arrOneItemDtl(10))
                    drnew("RemoveFlag") = 0
                    drnew("InnerQty") = Val(arrOneItemDtl(14))
                    drnew("MasterQty") = Val(arrOneItemDtl(15))
                    dtItem.Rows.Add(drnew)
                    dtItem.AcceptChanges()
                    GetItemDetails = True
                End If
            Next
            Return GetItemDetails
        End Function

#Region " Client Side Script "
        Protected Function BuildClientSideScript_SampleInvoiceAddItem() As String
            Dim intCount1 As Integer
            Dim strSomeScript As String
            strSomeScript = ""

            '' ---------- Put Heading ----------------------------------------------------------------------

            strSomeScript &= "SampleInvoiceAddItem_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------
            If IsNothing(dtItem) Then Return ""

            For intCount1 = 0 To dtItem.Rows.Count - 1
                strSomeScript &= "SampleInvoice_AddItem('" & dtItem.Rows(intCount1).Item("ItemID") & "'," & _
                 "'" & dtItem.Rows(intCount1).Item("RefID") & "'," & _
                 "'" & Trim(dtItem.Rows(intCount1).Item("ItemCode")) & "'," & _
                 "'" & Trim(dtItem.Rows(intCount1).Item("Particulars")) & "'," & _
                 "'" & Trim(dtItem.Rows(intCount1).Item("ColorID")) & "'," & _
                 "'" & Trim(dtItem.Rows(intCount1).Item("Color").ToString()) & "'," & _
                 "'" & Trim(Format(dtItem.Rows(intCount1).Item("Qty"), "0.00###")) & "'," & _
                 "'" & Trim(Format(dtItem.Rows(intCount1).Item("Price"), "0.00###")) & "'," & _
                 "'" & Trim(Format(dtItem.Rows(intCount1).Item("Amount"), "0.00###")) & "'," & _
                 "'" & Trim(Format(dtItem.Rows(intCount1).Item("CBM"), "0.00###")) & "'," & _
                 "'" & Trim(Format(dtItem.Rows(intCount1).Item("GrossWeight"), "0.00###")) & "'," & _
                 "'" & Trim(Format(dtItem.Rows(intCount1).Item("NetWeight"), "0.00###")) & "'," & _
                "'" & Trim(dtItem.Rows(intCount1).Item("sType")) & "'," & _
                "'" & Trim(dtItem.Rows(intCount1).Item("pRowID")) & "'," & _
                "'" & Trim(dtHdr.Rows(0).Item("Status")) & "'," & _
                "'" & Trim(dtItem.Rows(intCount1).Item("itmStatus").ToString()) & "'," & _
                 "'" & Trim(Format(dtItem.Rows(intCount1).Item("InnerQty"), "0.00###")) & "'," & _
                 "'" & Trim(Format(dtItem.Rows(intCount1).Item("MasterQty"), "0.00###")) & "');"
            Next


            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "SampleInvoiceAddItem_SetIndex(SampleInvoiceAddItem_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript

        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SampleInvoiceEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SAMPLEINVOICEENTRY', SampleInvoiceEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' -----------------------------------------------------------------------

            '' ------Product Offer Add Item -----------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("SampleInvoiceAddItemJS", "scripts/SampleInvoiceAddItem.js")
            sbScript.Append(BuildClientSideScript_SampleInvoiceAddItem())
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------
            '----------Global Variable Intialization for C1 Calender Object -----------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))

            sbScript.Append("   function pLoad() { " & vbNewLine)
            If blnRefresh Then sbScript.Append("    SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            If (intCloseMe = 1) Then sbScript.Append("  CloseME(); " & vbNewLine)
            If Not Page.IsPostBack Then sbScript.Append("   jsSetWindowPosition(940, screen.availHeight - 20, true);" & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            '---------------------------------------------------------------------------------------
            '' ---- Call Submit -------------------------------------------------------------------- 
            sbScript.Append("function callSubmit()	{ " & vbNewLine)

            If (strSampleInvoiceID = "") Then
                sbScript.Append("   if(IsBlank(GetValueByID('txtSampleInvoiceNo',''))) { " & vbNewLine)
                sbScript.Append("       alert('Please enter Sample Number!');" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            End If

            sbScript.Append("   if(IsBlank(GetValueByID('txtCompany',''))) {" & vbNewLine)
            sbScript.Append("       alert('Please select a Company!');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   if(IsBlank(GetValueByID('txtCustomer',''))) {" & vbNewLine)
            sbScript.Append("       alert('Please select a Customer!');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)



            sbScript.Append("   SampleInvoiceAddItem_Save();" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ---- End Call Submit -----------------------------------------------------------------   

            '' ---- Open Help ----------------------------------------------------------------------      
            sbScript.Append("   function OpenSourceHelp(jSourceID){" & vbNewLine)
            sbScript.Append("       var sTxt, sTxtID, sSearchOn;" & vbNewLine)
            sbScript.Append("       if(jSourceID==10) {" & vbNewLine)
            sbScript.Append("           sTxt = 'txtDepartment';" & vbNewLine)
            sbScript.Append("           sTxtID = 'hdDepartmentID';" & vbNewLine)
            sbScript.Append("           sSearchOn = 'AD.AssoID=\'' + GetValueByID('hdCustomerID','') + '\'';" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       else {" & vbNewLine)
            sbScript.Append("           sTxt = 'txtBuyer';" & vbNewLine)
            sbScript.Append("           sTxtID = 'hdBuyerID';" & vbNewLine)
            sbScript.Append("           sSearchOn = 'AssoID =\'' + GetValueByID('hdCustomerID','') + '\'';" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       jsOpenHelp(jSourceID,sTxt,sTxtID,'',sSearchOn);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            '' --------------------------------------------------------------------------------------   

            '' ---- Cancel  Sample Invoice ----------------------------------------------------------   
            sbScript.Append("   function CancelSI(){" & vbNewLine)
            sbScript.Append("       jsC1Window_Show(jRootPath + " & Chr(34) & "/Helps/CancellationReason.aspx?GenId=345&OptionID=" & strOptionID & "" & _
                                    "&CancelID=&CancelDs=&ReturnField=hdCancelReason&PostActionButton=" & btnCancel.ClientID & """, 'Specify Cancellation Reason...'," & _
                                    "1, false, false, 360, 250);" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            '' ---- End Cancel  Sample Invoice -------------------------------------------------------

            '' ----- Add Sample To Invoice ----------------------------------------------------------   
            sbScript.Append("   function AddSample2Inv() {" & vbNewLine)
            sbScript.Append("       window.open(jRootPath + " & Chr(34) & "/PO/SampleRequestItemHelp.aspx?OptionID=" & strOptionID & "" & _
                                    "&CustID=" & Chr(34) & " + GetValueByID('hdCustomerID','') + " & Chr(34) & "" & _
                                    "&POID=" & Trim(strSampleInvoiceID) & "&IdField=&TextField=&TextAlso=T&FieldIndex=-1" & Chr(34) & ");" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            '' -------------------------------------------------------------------------------------          
            '' ----- Add Offer To Invoice -----------------------------------------------------------   
            sbScript.Append("   function AddOffer2Inv() {" & vbNewLine)
            sbScript.Append("       window.open(jRootPath + " & Chr(34) & "/PreSales/ProductOffer/ProductOfferHelp.aspx?OptionID=" & strOptionID & "" & _
                                    "&CustID=" & Chr(34) & " + GetValueByID('hdCustomerID','') + " & Chr(34) & "" & _
                                    "&CompanyID=" & Chr(34) & " + GetValueByID('hdCompanyID','') + " & Chr(34) & "" & _
                                    "&POID=" & Trim(strSampleInvoiceID) & "&IdField=&TextField=&TextAlso=T&FieldIndex=-1" & Chr(34) & ");" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            '' -------------------------------------------------------------------------------------      

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub
#End Region
    End Class


End Namespace
