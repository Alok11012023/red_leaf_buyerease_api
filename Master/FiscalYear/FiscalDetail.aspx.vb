Namespace BuyerEaseBH

    Partial Class FiscalDetail
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public dtYear As DataTable
        Public Dataset As New DataSet()
        Public strQry As String
        Public intMode, intErrorcode, intdtFormat, intAction As Integer
        Public strOptionID, strpRowID, StrSearch, strRefURL As String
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
            Ajax.Utility.RegisterTypeForAjax(GetType(FiscalDetail))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            StrSearch = Trim(Request("Search"))
            intMode = Val(Request("Mode"))
            strpRowID = Trim(Request("pRowID"))
            intAction = 0

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intdtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            Me.Title = IIf(Trim(dtYear.Rows(0).Item("YearName")) = "", "New", Trim(dtYear.Rows(0).Item("YearName"))) & " Fiscal Year"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String
            Dim Drow As DataRow
            strQry = " Select pRowID, YearName, ISNULL(YearID,YearName) as YearID, FromDate,ToDate  " & _
                " From FinancialYear " & _
                " Where pRowID = '" & Trim(strpRowID) & "' "
            Dataset = CommonFxn.GetData(strQry)
            dtYear = Dataset.Tables(0)


            If dtYear.Rows.Count = 0 Then
                Drow = dtYear.NewRow()
                Drow.Item("pRowID") = ""
                Drow.Item("YearName") = ""
                Drow.Item("YearID") = ""
                dtYear.Rows.Add(Drow)
                intMode = 1
            Else : intMode = 0
            End If
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            End If
            btnUpdate.Visible = intMode > 0

            Return True
        End Function
#End Region

#Region " Save Data "
        Private Sub BtnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnUpdate.ServerClick
            Dim blnHdrDirty As Boolean
            Dim strYearOpen, strYearClose As String
            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = GetFormValuesToDataTables()
            strYearOpen = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtYear.Rows(0).Item("FromDate")))
            strYearClose = CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtYear.Rows(0).Item("ToDate")))
            ' -------------------------------------------------------------------------

            ' == Server Size Validation =================================================================================
            strQry = "Select YearName From FinancialYear " & _
                " Where ( " & _
                "           ( FromDate Between " & strYearOpen & " And " & strYearClose & " ) " & _
                "           Or ( ToDate Between " & strYearOpen & " And " & strYearClose & " ) " & _
                "           Or ( YearName = '" & Replace(Trim(dtYear.Rows(0).Item("YearName")), "'", "''") & "' ) " & _
                "       ) " & _
                " And pRowID <> '" & strpRowID & "' "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count > 0 Then
                If Trim(Dataset.Tables(0).Rows(0).Item("YearName")) = Trim(dtYear.Rows(0).Item("YearName")) Then
                    ErrorCode2Msg("Financial Year is already defined!")
                Else
                    ErrorCode2Msg("The year opening and/or closing period is operlapping with " & Dataset.Tables(0).Rows(0).Item("YearName") & "!")
                End If

                Exit Sub
            End If
            ' ===========================================================================================================

            ' == Save Data ==============================================================================================
            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then
                ErrorCode2Msg("DB Connectivity Failed!")
                Exit Sub
            End If

            If strpRowID = "" Then
                strpRowID = CommonFxn.GenerateNewID("FinancialYear")
                strQry = "Insert into FinancialYear (pRowID, LocID, YearName, YearID, FromDate, ToDate, recEnable, recDirty, recuser) " & _
                        " values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(dtYear.Rows(0).Item("YearName"), "'", "''") & "', " & _
                        " '" & Replace(dtYear.Rows(0).Item("YearID"), "'", "''") & "', " & _
                        "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtYear.Rows(0).Item("FromDate"))) & " , " & _
                        "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtYear.Rows(0).Item("ToDate"))) & " , " & _
                        " 1, 1, '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Fiscal Year") < 0 Then
                    strpRowID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could Not Insert New Financial Year!")
                    Exit Sub
                End If
            ElseIf blnHdrDirty Then
                strQry = "Update FinancialYear Set " & _
                    " YearName = '" & Replace(dtYear.Rows(0).Item("YearName"), "'", "''") & "'," & _
                    " YearID = '" & Replace(dtYear.Rows(0).Item("YearID"), "'", "''") & "'," & _
                    " FromDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtYear.Rows(0).Item("FromDate"))) & "," & _
                    " ToDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtYear.Rows(0).Item("ToDate"))) & "," & _
                    " recDirty = 1 , recEnable= 1 where pRowID='" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "Fiscal Master") < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Financial Year details")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
            ' ===========================================================================================================
            ErrorCode2Msg("")
            intAction = 1
        End Sub
        Private Sub ErrorCode2Msg(ByVal str0ErrMsg As String)
            lblErrorMsg.Text = Trim(str0ErrMsg)
            lblErrorMsg.Visible = Trim(str0ErrMsg) <> ""
        End Sub
        Private Function GetFormValuesToDataTables() As Boolean
            Dim blnDirty As Boolean

            ' -- Get Header Information ----------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtYear.Rows(0), "YearName", Trim(Request("txtYearname")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtYear.Rows(0), "YearID", Request("txtYearID"), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtYear.Rows(0), "FromDate", Trim(Request("txtFromDate")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtYear.Rows(0), "ToDate", Trim(Request("txtToDate")), blnDirty, "D")
            ' ------------------------------------------------------------

            If Trim(dtYear.Rows(0).Item("YearName")) = "" Then dtYear.Rows(0).Item("YearName") = Format(dtYear.Rows(0).Item("FromDate"), "yyyy") & "-" & Format(dtYear.Rows(0).Item("ToDate"), "yyyy")
            If blnDirty Then
                dtYear.Rows(0).Item("YearID") = Format(dtYear.Rows(0).Item("FromDate"), "yy") & "-" & Format(dtYear.Rows(0).Item("ToDate"), "yy")
            End If
            Return blnDirty
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.FiscalDetail,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('FISCALDETAIL', FiscalDetail, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   var oDate1, oDate2;" & vbNewLine)

            sbScript.Append("   oDate1 = GetObjectByID('txtFromDate');" & vbNewLine)
            sbScript.Append("   oDate2 = GetObjectByID('txtToDate');" & vbNewLine)

            sbScript.Append("   if(oDate1 != null && IsBlank(oDate1.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Year Opening Date.'); oDate1.focus(); return false; }" & vbNewLine)
            sbScript.Append("   if(oDate2 != null && IsBlank(oDate2.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Year Closing Date.'); oDate2.focus(); return false; }" & vbNewLine)

            sbScript.Append("   if(compareDateV5(oDate1.value, oDate2.value, 0) >= 0) " & vbNewLine)
            sbScript.Append("   { alert('Year Opening date cannot be equal or more than the year closing date.'); oDate1.focus(); return false; }" & vbNewLine)

            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intAction = 1 Then
                sbScript.Append("   SetParentValueByID('hdpRowID', '', '" & strpRowID & "');" & vbNewLine)
                sbScript.Append("   SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("   CloseME();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(480, 240, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
