Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class CashCollectionNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, DtHdr As DataTable

        Public strOptionID, strRemoveStatus, strParamString, strParamText, arrParamString(), strValue As String
        Public intDtFormat, intMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages, intCanDelete, ExpenceType As Integer

#Region " Page Load "
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim intLoop As Integer
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            '' -- Advance Search String -------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' ---------------------------------------------------------------

            ' ----- Work on Paging ------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ---------------------------------------------------------------
            ExpenceType = Val(cboExpenseype.SelectedValue)
            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            DtHdr = FillData()
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))

            '  btnHold.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to HOLD the selected Commission Note(s)?') ")
            '  btnCancel.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CANCEL the selected Commission Note(s)?') ")
            ' btnClose.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CLOSE the selected Commission Note(s)?')")
            ' btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the selected Commission Note(s)');")
            'btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected Commission Note(s)?')")
            ErrorCode2Msg()
            btnAddCompany.Attributes.Add("onclick", "OpenGenHelp(123,0)")
            btnAddAgent.Attributes.Add("onclick", "OpenGenHelp(123,0);")
            Me.Title = "Commission Note(s)"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            ' ----- Load Documents Menu ----------------------------------------
            BuildDocMenu()
            ' ------------------------------------------------------------------


            BuildClientSideScript()

        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, buttLookup.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String
            Select Case ExpenceType
                Case 0  ''=====For Company And Agent (All)

                    strSql = "Select Mst.pGenRowId,Isnull(Mst.MainDescr,'') as Descr,Isnull(FYr.YearName,'') as YearName, " & _
                          " '' as Company,Isnull(Agent.DisplayName,'') as Agent," & _
                          " Mst.numVal1 as Amount,Mst.dtVal1,1 IsAgent,Isnull(Mst.numVal2,1) as CurrConv,Isnull(Mst.chrVal4,'') as C_CurrencyID,C_CurrencyDS = Isnull((Case Isnull(C_CurrDS.Abbrv,'') When '' Then C_CurrDS.MainDescr Else C_CurrDS.Abbrv End),'') from GenMst Mst " & _
                          " Left Join FinancialYear FYr On FYr.pRowID=Mst.chrVal1 " & _
                          " left Join AssoHeader Agent On Agent.pRowId=Mst.chrVal2 and Agent.AssociateTypeId='21'" & _
                          " left Join GenMst C_CurrDS On C_CurrDS.pGenRowID=Isnull(Mst.chrVal4,'') and C_CurrDS.GenID='180' " & _
                          " where Mst.GenID='591'"
                    ' -- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                        strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                        strSql &= " And ( Isnull(Mst.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(FYr.YearName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(Agent.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' )"

                    End If

                    ' --------------------------------------------------------
                    strSql &= " Union "
                    ' ---------------------------------------------------------------------------
                    strSql &= "Select Mst.pGenRowId,Isnull(Mst.MainDescr,'') as Descr,Isnull(FYr.YearName,'') as YearName, " & _
                          " Isnull(Comp.DisplayName,'') as Company,Isnull(Agent.DisplayName,'') as Agent, " & _
                          " Mst.numVal1 as Amount,Mst.dtVal1 ,0 IsAgent,Isnull(Mst.numVal2,1) as CurrConv,Isnull(Mst.chrVal4,'') as C_CurrencyID,C_CurrencyDS = Isnull((Case Isnull(C_CurrDS.Abbrv,'') When '' Then C_CurrDS.MainDescr Else C_CurrDS.Abbrv End),'') from GenMst Mst " & _
                          " Left Join FinancialYear FYr On FYr.pRowID=Mst.chrVal1 " & _
                          " left Join AssoHeader Comp On comp.pRowId=Mst.chrVal3 and Comp.AssociateTypeId='91' " & _
                          " left Join AssoHeader Agent On Agent.pRowId=Mst.chrVal2 and Agent.AssociateTypeId='21' " & _
                          " left Join GenMst C_CurrDS On C_CurrDS.pGenRowID=Isnull(Mst.chrVal4,'') and C_CurrDS.GenID='180' " & _
                          " where Mst.GenID='590' "

                    ' -- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                        strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                        strSql &= " And ( Isnull(Mst.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(FYr.YearName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(Agent.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Comp.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%'  ) "
                    End If
                    ' --------------------------------------------------------


                    strSql &= " Order By Mst.pGenRowId Desc"
                    ' --------------------------------------------------------
                Case 1 ''============Agent

                    strSql = "Select Mst.pGenRowId,Isnull(Mst.MainDescr,'') as Descr,Isnull(FYr.YearName,'') as YearName, " & _
                          " '' as Company,Isnull(Agent.DisplayName,'') as Agent," & _
                          " Mst.numVal1 as Amount,Mst.dtVal1,1 IsAgent,Isnull(Mst.numVal2,1) as CurrConv,Isnull(Mst.chrVal4,'') as C_CurrencyID,C_CurrencyDS =Isnull((Case Isnull(C_CurrDS.Abbrv,'') When '' Then C_CurrDS.MainDescr Else C_CurrDS.Abbrv End),'') from GenMst Mst " & _
                          " Left Join FinancialYear FYr On FYr.pRowID=Mst.chrVal1 " & _
                          " left Join AssoHeader Agent On Agent.pRowId=Mst.chrVal2 and Agent.AssociateTypeId='21'" & _
                          " left Join GenMst C_CurrDS On C_CurrDS.pGenRowID=Isnull(Mst.chrVal4,'') and C_CurrDS.GenID='180' " & _
                          " where Mst.GenID='591'"
                    ' -- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                        strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                        strSql &= " And ( Isnull(Mst.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(FYr.YearName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(Agent.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' )"

                    End If
                    strSql &= " Order By Mst.pGenRowId Desc"
                    ' --------------------------------------------------------

                Case 2  ''===========Company

                    ' ---------------------------------------------------------------------------
                    strSql = "Select Mst.pGenRowId,Isnull(Mst.MainDescr,'') as Descr,Isnull(FYr.YearName,'') as YearName, " & _
                          " Isnull(Comp.DisplayName,'') as Company,Isnull(Agent.DisplayName,'') as Agent, " & _
                          " Mst.numVal1 as Amount,Mst.dtVal1,0 IsAgent,Isnull(Mst.numVal2,1) as CurrConv,Isnull(Mst.chrVal4,'') as C_CurrencyID,C_CurrencyDS = Isnull((Case Isnull(C_CurrDS.Abbrv,'') When '' Then C_CurrDS.MainDescr Else C_CurrDS.Abbrv End),'') from GenMst Mst " & _
                          " Left Join FinancialYear FYr On FYr.pRowID=Mst.chrVal1 " & _
                          " left Join AssoHeader Comp On comp.pRowId=Mst.chrVal3 and Comp.AssociateTypeId='91' " & _
                          " left Join AssoHeader Agent On Agent.pRowId=Mst.chrVal2 and Agent.AssociateTypeId='21' " & _
                          " left Join GenMst C_CurrDS On C_CurrDS.pGenRowID=Isnull(Mst.chrVal4,'') and C_CurrDS.GenID='180' " & _
                          " where Mst.GenID='590' "

                    ' -- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                        strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                        strSql &= " And ( Isnull(Mst.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(FYr.YearName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(Agent.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Comp.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%'  ) "
                    End If
                    ' --------------------------------------------------------


                    strSql &= " Order By Mst.pGenRowId Desc"
                    ' --------------------------------------------------------
                Case Else

                    strSql = "Select Mst.pGenRowId,Isnull(Mst.MainDescr,'') as Descr,Isnull(FYr.YearName,'') as YearName, " & _
                          " '' as Company,Isnull(Agent.DisplayName,'') as Agent," & _
                          " Mst.numVal1 as Amount,Mst.dtVal1,1 IsAgent,Isnull(Mst.numVal2,1) as CurrConv,Isnull(Mst.chrVal4,'') as C_CurrencyID,C_CurrencyDS = Isnull((Case Isnull(C_CurrDS.Abbrv,'') When '' Then C_CurrDS.MainDescr Else C_CurrDS.Abbrv End),'') from GenMst Mst " & _
                          " Left Join FinancialYear FYr On FYr.pRowID=Mst.chrVal1 " & _
                          " left Join AssoHeader Agent On Agent.pRowId=Mst.chrVal2 and Agent.AssociateTypeId='21'" & _
                          " left Join GenMst C_CurrDS On C_CurrDS.pGenRowID=Isnull(Mst.chrVal4,'') and C_CurrDS.GenID='180' " & _
                          " where Mst.GenID='591'"
                    ' -- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                        strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                        strSql &= " And ( Isnull(Mst.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(FYr.YearName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(Agent.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' )"

                    End If

                    ' --------------------------------------------------------
                    strSql &= " Union "
                    ' ---------------------------------------------------------------------------
                    strSql &= "Select Mst.pGenRowId,Isnull(Mst.MainDescr,'') as Descr,Isnull(FYr.YearName,'') as YearName, " & _
                          " Isnull(Comp.DisplayName,'') as Company,Isnull(Agent.DisplayName,'') as Agent, " & _
                          " Mst.numVal1 as Amount,Mst.dtVal1 ,0 IsAgent,Isnull(Mst.numVal2,1) as CurrConv,Isnull(Mst.chrVal4,'') as C_CurrencyID,C_CurrencyDS = Isnull((Case Isnull(C_CurrDS.Abbrv,'') When '' Then C_CurrDS.MainDescr Else C_CurrDS.Abbrv End),'') from GenMst Mst " & _
                          " Left Join FinancialYear FYr On FYr.pRowID=Mst.chrVal1 " & _
                          " left Join AssoHeader Comp On comp.pRowId=Mst.chrVal3 and Comp.AssociateTypeId='91' " & _
                          " left Join AssoHeader Agent On Agent.pRowId=Mst.chrVal2 and Agent.AssociateTypeId='21' " & _
                          " left Join GenMst C_CurrDS On C_CurrDS.pGenRowID=Isnull(Mst.chrVal4,'') and C_CurrDS.GenID='180' " & _
                          " where Mst.GenID='590' "

                    ' -- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                        strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                        strSql &= " And ( Isnull(Mst.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(FYr.YearName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(Agent.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Comp.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%'  ) "
                    End If
                    ' --------------------------------------------------------


                    strSql &= " Order By Mst.pGenRowId Desc"
                    ' --------------------------------------------------------

            End Select


            Dataset = CommonFxn.GetData(strSql)
            If Dataset Is Nothing Then
                FillData = Nothing
                Return FillData
            End If

            FillData = Dataset.Tables(0)

            ' --- To Compute Total Number of Pages --------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ----------------------------------------------------------
        End Function
        Public Sub FillGrid()


            If IsNothing(DtHdr) Then Exit Sub
            If DtHdr.Rows.Count < 1 Then Exit Sub

            Dim strSql, strValue, strAnchorCNEntry, strAnchorInvoiceEntry, strAnchorAWBEntry, strAnchorVesselEntry, strCNRowID As String
            Dim intLoop, intStartRow, j, k, intRework As Integer
            Dim blnApprove, blnDelete, blnCNRepeat As Boolean

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")


            '===========Expense Details===================================
            Response.Write("<td align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite'>&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Description</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Fiscal Year</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Compay</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Agent</td>")
            Response.Write("<td nowrap align='center' colspan='2' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Amount</td>")
            Response.Write("<td nowrap align='center' colspan='1' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Conversion Rate</td>")
            Response.Write("<td nowrap align='center' colspan='2' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Collection Amt<br>(In Local Currency)</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date</td>")
            If (blnApprove Or blnDelete) And DtHdr.Rows.Count > 0 Then
                Response.Write("<td  valign='middle' align='center' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
                Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '========================================================
            ' ----------------------------Column Value--------------------------------------------------------------
            strCNRowID = ""
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To DtHdr.Rows.Count - 1
                If j = 0 Then blnCNRepeat = True
                blnCNRepeat = DtHdr.Rows(j).Item("pGenRowID") = Trim(strCNRowID)

                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                strAnchorCNEntry = "javascript:OpenGenHelp(" & Chr(34) & Trim(DtHdr.Rows(j).Item("pGenRowID")) & Chr(34) & ", 1," & Chr(34) & Trim(DtHdr.Rows(j).Item("IsAgent")) & Chr(34) & ")"


                ' ------------------------------------------------------------------
                Response.Write("<tr>")

                ' Empty
                'strValue = FrontObject.PurchaseOrderStatus(Val(DtHdr.Rows(j).Item("Status")), FrontCommon.StatusType.Caption)
                Response.Write("<td nowrap   align='center' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver XXSmall'>")
                Response.Write("</td>")

                ' Descripton
                Response.Write("<td align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(DtHdr.Rows(j).Item("Descr")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Fiscal Year
                Response.Write("<td nowrap  align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(DtHdr.Rows(j).Item("YearName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Company
                Response.Write("<td nowrap  align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(DtHdr.Rows(j).Item("Company")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Agent
                Response.Write("<td nowrap  align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(DtHdr.Rows(j).Item("Agent")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Amount & CurrencyRate
                Response.Write("<td nowrap align='right' valign='top' class='BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(DtHdr.Rows(j).Item("C_CurrencyDS")) & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Math.Round(DtHdr.Rows(j).Item("Amount"), 2) & "</a>")
                Response.Write("&nbsp;</td>")

                'Conversion Rate
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Math.Round(DtHdr.Rows(j).Item("CurrConv"), 2) & "</a>")
                Response.Write("&nbsp;</td>")


                'After Conversion Amount & CurrencyRate
                Response.Write("<td nowrap align='right' valign='top' class='BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(CommonFxn.Company.Company("LCurrencyDs")) & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td nowrap align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Math.Round(Val(DtHdr.Rows(j).Item("Amount")) / Val(DtHdr.Rows(j).Item("CurrConv")), 2) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Date
                Response.Write("<td nowrap  align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & CommonFxn.DateCheck.DateToString(DtHdr.Rows(j).Item("dtVal1"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Remove Checkbox
                If Not blnCNRepeat And k = 0 Then
                    If (blnApprove Or blnDelete) Then
                        Response.Write("<td nowrap  align='center' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                        Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "' value='" & DtHdr.Rows(j).Item("pGenRowId") & "' />")
                        Response.Write("</td></tr>")
                    End If

                End If
                Response.Write("</tr>")

                strCNRowID = Trim(DtHdr.Rows(j).Item("pGenRowID"))
                'If Trim(DtHdr.Rows(j).Item("Status")) > 0 Then intRework += 1
            Next
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (22 + 0 + IIf(blnApprove Or blnDelete, 1, 0)) & "'>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & DtHdr.Rows.Count & "' /></td></tr>")
            Response.Write("</table>")

            Response.Write(" <table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<td nowrap align='left' class='questext2'>")
            'Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0) & "' />" _
            '                                       & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
            'Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20) & "' />" _
            '    & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
            'Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65) & "' />" _
            '    & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
            'Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50) & "' />" _
            '    & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")

            Response.Write("</td>")
            Response.Write("<td align='right' valign='top'>")

            'btnRework.Visible = intRework > 0 And blnApprove
            'btnHold.Visible = blnApprove
            'btnCancel.Visible = blnApprove
            'btnClose.Visible = blnApprove
            'btnRemove.Visible = blnDelete
            If blnDelete Then
                Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(7," & Chr(34) & "Remove" & Chr(34) & ");' />&nbsp;")
            End If


            Response.Write("&nbsp;")
            Response.Write("</td")
            Response.Write("</tr>")
            Response.Write(" </table>")


        End Sub
#End Region

        Private Sub BuildDocMenu()
            Dim strValue, strQuery As String
            Dim c1MenuItem As New C1MenuItem
            Dim blnIsAgent As Boolean = False

            mnuExpenseOption.Items.Clear()
            strQuery = " Select OptionID,OptionName from Optiontable " & _
           " where optionid in ('" & If(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "044"), Mid(strOptionID, 1, 6) & "044", "") & "', " & _
           " '" & If(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "055"), Mid(strOptionID, 1, 6) & "055", "") & "') "
            Dataset = CommonFxn.GetData(strQuery)
            ' --- Build Menu ---------------------------------------------------
            c1MenuItem = FrontObject.CreateC1MenuItem(0, "Add", DBNull.Value.ToString)
            mnuExpenseOption.Items.Add(c1MenuItem)
            If Dataset Is Nothing Then Exit Sub
            For i = 0 To Dataset.Tables(0).Rows.Count - 1
                blnIsAgent = Trim(Mid(strOptionID, 1, 6) & "055") = Trim(Dataset.Tables(0).Rows(i)("OptionID"))
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 100 + Val(Dataset.Tables(0).Rows(i)("OptionID")), Trim(Dataset.Tables(0).Rows(i)("OptionName").ToString()), "javascript:OpenGenHelp('123','0','" & IIf(blnIsAgent, 1, 0) & "')")
            Next

            ' ===================================================================================            

            mnuExpenseOption.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub

#Region " Delete, Cancel, Close, Rework "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction As Int16
            Dim strQry, arrCheck(), arrChk() As String
            strQry = ""
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            iAction = Val(Request("hdBulkActionType"))

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Then Continue For
                If iAction = 7 Then
                    strQry = POFxn.RemoveMonthlyExpenses(arrCheck(i))
                ElseIf iAction = 20 Or iAction = 0 Or iAction = 50 Or iAction = 65 Then
                    strQry = POFxn.SaveVendoDebitNoteStatus(arrCheck(i), iAction)
                End If

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                   & IIf(Trim(strQry) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(i), 3)


            Next
            DtHdr = FillData()
        End Sub
        'Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick, btnCancel.ServerClick, btnClose.ServerClick, btnHold.ServerClick, btnRework.ServerClick
        '    Dim strTemp, arrCheck() As String
        '    Dim i As Integer

        '    strTemp = Request("chkRemAdd")
        '    If Trim(strTemp) = "" Then Exit Sub
        '    arrCheck = Split(strTemp, ",")
        '    For i = 0 To arrCheck.Length - 1
        '        If UCase(sender.id) = "BTNREMOVE" Then
        '            strTemp = POFxn.RemoveDebitNote(arrCheck(i))
        '        Else
        '            strTemp = POFxn.SaveDebitNoteStatus(arrCheck(i), IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", IIf(UCase(sender.id) = "BTNHOLD", "20", "00"))))
        '        End If
        '        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '            & IIf(Trim(strTemp) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
        '    Next
        '    dtDtl = FillData()

        'End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('CashCollectionNav', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----- Global Variable Intialization for C1 Wondow Object ---------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '------------------------------------------------------------------------

            '----- Page Load ---------------------------------------------------------
            sbScript.Append("function pload()" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemAdd_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemAdd_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least one Expense.'); return; }" & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Expense(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" function CallEntry()" & vbNewLine)
            sbScript.Append("       {" & vbNewLine)
            sbScript.Append("       if(IsBlank(GetValueByID('txtInvNO'))) return;" & vbNewLine)
            sbScript.Append("           SetValueByID('txtAssoName','','');" & vbNewLine)
            sbScript.Append("           var strAssoID=GetValueByID('hdInvID');" & vbNewLine)
            sbScript.Append("        javascript:jsCallMasterForm(" & Chr(34) & "AGENTPAYMENT_ENTRY" & Chr(34) & "," & Chr(34) & Chr(34) & "," & "strAssoID" & "," & Chr(34) & strOptionID & Chr(34) & ")" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class

End Namespace