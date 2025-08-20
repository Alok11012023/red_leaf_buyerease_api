Namespace BuyerEaseBH

    Partial Class MailingListEntry
        Inherits System.Web.UI.Page
#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As DataSet
        Public dtHdr, dtDtl As DataTable

        Public strOptionID, strMailingListID As String
        Public strAuditLog As String
        Public intMode, intDtFormat, intRefreshNAV As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnMailingList As Boolean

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

#End Region

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strMailingListID = Trim(Request("pRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            If Trim(Request("hdMailingListID")) <> "" Then strMailingListID = Trim(Request("hdMailingListID"))
            intSelectedPage = Val(Request("hdSelectedPage"))


            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return callSubmit()")

            Me.Title = "Mailing List"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            btnPageBack.Visible = intSelectedPage > 0
            btnPageNext.Visible = intSelectedPage < intTotalPages - 1
            BuildClientSideScript()
        End Sub
        Private Sub btnPageNext_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageNext.ServerClick
            If intSelectedPage < intTotalPages - 1 Then intSelectedPage += 1
        End Sub
        Private Sub btnPageBack_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageBack.ServerClick
            If intSelectedPage > 0 Then intSelectedPage -= 1
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strSql As String
            Dim drow As DataRow

            ' ==== Get Mailing List Details =======================================
            ' Load Header
            strSql = "Select ml.pRowID, ml.MailingListName, ml.MailingListSource, " & _
                " ml.recUser, ISNULL(um.UserName,'') as recUserName, ml.recDt, " & _
                " ml.recAddUser, ISNULL(umAdd.UserName,'') as recAddUserName, ml.recAddDt " & _
                " From CampaignMailingListHdr ml " & _
                " Left Join UserMaster um on um.pUserID = ml.recUser " & _
                " Left Join UserMaster umAdd on umAdd.pUserID = ml.recAddUser " & _
                " Where ml.pRowID = '" & strMailingListID & "' "
            ' Load Contacts
            strSql &= "         " & Chr(253) & "            " & _
                " Select mlD.pRowID, mlD.DisplayName, mlD.CompanyName, mlD.Phone, mlD.EmailID, " & _
                " mlD.Mobile, mlD.Fax, mlD.Address, mlD.Keywords, " & _
                " mlD.recEnable, 1 As IsSelected, 0 as recDirty " & _
                " From CampaignMailingListDtl mlD " & _
                " Where mlD.MailingListID = '" & strMailingListID & "' "

            Dataset = CommonFxn.GetData(strSql)
            dtHdr = Dataset.Tables(0)
            dtDtl = Dataset.Tables(1)
            ' ======================================================================

            If Dataset.Tables(0).Rows.Count < 1 Then        ' Add Mode
                intMode = 1
                strMailingListID = ""
                drow = dtHdr.NewRow()
                drow.Item("pRowID") = strMailingListID
                drow.Item("MailingListName") = ""
                drow.Item("MailingListSource") = ""
                drow.Item("recDt") = Format(Now, "dd/MMM/yyyy")
                drow.Item("recAddDt") = Format(Now, "dd/MMM/yyyy")
                drow.Item("recUserName") = CommonFxn.User.Name
                dtHdr.Rows.Add(drow)
            Else
                intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            ' ======================================================================

            blnMailingList = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            If intMode = 1 Then
                If Not blnMailingList Then Return False
            Else
                intMode = IIf(blnMailingList, 2, 0)
            End If
            ' ======================================================================

            btnUpdate.Visible = intMode > 0

            ' ==== Compute No. of Pages ===========================================
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtDtl.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ======================================================================

            Return True
        End Function

#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strSql, strParseFile As String
            Dim blnHdrDirty, blnDtlDirty As Boolean

            ' -- Get Form Values to Datatables ---------------------------
            blnHdrDirty = GetMailingListHeader()
            blnDtlDirty = GetMailingListDetails()
            ' ------------------------------------------------------------

            '  If Not blnHdrDirty And Not blnDtlDirty And Trim(strMailingListID) <> "" Then Exit Sub

            ' == Save Header Information ==============================================================================
            ' -- Server side Validations ---------------------------------
            strSql = " Select pRowID from CampaignMailingListHdr " & _
               " Where pRowID <> '" & Trim(strMailingListID) & "' " & _
               "    And MailingListName = '" & Replace(dtHdr.Rows(0).Item("MailingListName"), "'", "''") & "' "
            Dataset = CommonFxn.GetData(strSql)
            If Dataset.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Campaign already in user! Please choose another Mailing List Name.")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save DataTable to Database ------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save Header Information --------------------------------
            If blnHdrDirty Or Trim(strMailingListID) <> "" Then
                If Trim(strMailingListID) = "" Then
                    strMailingListID = CommonFxn.GenerateNewID("CampaignMailingListHdr")

                    'Inserting the Data
                    strSql = "Insert into CampaignMailingListHdr ( pRowID, LocID, MailingListName, MailingListSource, " & _
                        " recDirty, recEnable, recAddUser, recUser ) " & _
                        " Values ('" & strMailingListID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(dtHdr.Rows(0).Item("MailingListName"), "'", "''") & "', " & _
                        " '" & Replace(dtHdr.Rows(0).Item("MailingListSource"), "'", "''") & "', " & _
                        " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' ) "
                    If CommonFxn.ExecuteQuery(strSql, strMailingListID, "Insertion of Mailing List", "CampaignMailingListHdr") < 0 Then
                        strMailingListID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert Mailing List header record!")
                        Exit Sub
                    End If
                Else
                    strSql = " Update CampaignMailingListHdr set " & _
                        " MailingListName = '" & Replace(dtHdr.Rows(0).Item("MailingListName"), "'", "''") & "', " & _
                        " MailingListSource = '" & Replace(dtHdr.Rows(0).Item("MailingListSource"), "'", "''") & "', " & _
                        " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID='" & strMailingListID & "' "
                    If CommonFxn.ExecuteQuery(strSql, strMailingListID, "Updation of Mailing List", "CampaignMailingListHdr") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Mailing List header record!")
                        Exit Sub
                    End If
                End If
            End If
            ' ------------------------------------------------------------

            ' -- Save Contact Details ------------------------------------
            If blnDtlDirty Then
                If Not SaveContactDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' ===========================================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")

            ' -- Upload Contact Details ----------------------------------
            strParseFile = UploadFile()
            If Trim(strParseFile) <> "" Then
                Response.Redirect("MailingListMapping.aspx?OptionID=" & strOptionID & "&MailingListID=" & strMailingListID & "&ParseFile=" & strParseFile & "")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            intRefreshNAV = 1
            LoadData()
            ErrorCode2Msg("")
        End Sub
        Private Function GetMailingListHeader() As Boolean
            Dim blnAddrDirty As Boolean
            blnAddrDirty = GetOneValuesToOneField("MailingListName", Trim(Request("txtMailingListName")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("MailingListSource", Trim(Request("txtMailingListSource")), blnAddrDirty)
            GetMailingListHeader = blnAddrDirty
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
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
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Contact Details "
        Private Function SaveContactDetails() As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String

            For i = 0 To dtDtl.Rows.Count - 1
                If dtDtl.Rows(i).Item("recDirty") = 1 Then
                    If Trim(dtDtl.Rows(i).Item("pRowID")) = "" Then
                        If dtDtl.Rows(i).Item("IsSelected") <> 0 Then   ' Insert
                            strNewID = CommonFxn.GenerateNewID("CampaignMailingListDtl")
                            Qry = "Insert into CampaignMailingListDtl (pRowID, LocID, MailingListID, " & _
                                " DisplayName, CompanyName, EmailID, Phone, Mobile, Fax, " & _
                                " Address, Keywords, recEnable, recDirty, recUser, recAddUser) " & _
                                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strMailingListID & "', " & _
                                " '" & Trim(Replace(dtDtl.Rows(i).Item("DisplayName"), "'", "''")) & "', " & _
                                " '" & Trim(Replace(dtDtl.Rows(i).Item("CompanyName"), "'", "''")) & "', " & _
                                " '" & Trim(Replace(dtDtl.Rows(i).Item("EmailID"), "'", "''")) & "', " & _
                                " '" & Trim(Replace(dtDtl.Rows(i).Item("Phone"), "'", "''")) & "', " & _
                                " '" & Trim(Replace(dtDtl.Rows(i).Item("Mobile"), "'", "''")) & "', " & _
                                " '" & Trim(Replace(dtDtl.Rows(i).Item("Fax"), "'", "''")) & "', " & _
                                " '" & Trim(Replace(dtDtl.Rows(i).Item("Address"), "'", "''")) & "', " & _
                                " '" & Trim(Replace(dtDtl.Rows(i).Item("Keywords"), "'", "''")) & "', " & _
                                " " & dtDtl.Rows(i).Item("recEnable") & ", " & _
                                " 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not insert the Contact Details!")
                                Return False
                            End If
                        End If
                    Else
                        If dtDtl.Rows(i).Item("IsSelected") <> 0 Then   ' Update
                            Qry = "Update CampaignMailingListDtl Set " & _
                                " DisplayName = '" & Trim(Replace(dtDtl.Rows(i).Item("DisplayName"), "'", "''")) & "', " & _
                                " CompanyName = '" & Trim(Replace(dtDtl.Rows(i).Item("CompanyName"), "'", "''")) & "', " & _
                                " EmailID = '" & Trim(Replace(dtDtl.Rows(i).Item("EmailID"), "'", "''")) & "', " & _
                                " Phone = '" & Trim(Replace(dtDtl.Rows(i).Item("Phone"), "'", "''")) & "', " & _
                                " Mobile = '" & Trim(Replace(dtDtl.Rows(i).Item("Mobile"), "'", "''")) & "', " & _
                                " Fax = '" & Trim(Replace(dtDtl.Rows(i).Item("Fax"), "'", "''")) & "', " & _
                                " Address = '" & Trim(Replace(dtDtl.Rows(i).Item("Address"), "'", "''")) & "', " & _
                                " Keywords = '" & Trim(Replace(dtDtl.Rows(i).Item("Keywords"), "'", "''")) & "', " & _
                                " recEnable = " & dtDtl.Rows(i).Item("recEnable") & ", " & _
                                " recDirty = 1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                                " Where pRowID='" & dtDtl.Rows(i).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Update the Contact Details!")
                                Return False
                            End If
                        Else                                                    ' Delete
                            Qry = " Delete CampaignMailingListDtl where pRowID='" & dtDtl.Rows(i).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg("Could not Delete the Contact Details!")
                                Return False
                            End If
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetMailingListDetails() As Boolean
            Dim drDtl(), drDtlNew As DataRow
            Dim arr(), arrRow() As String
            Dim intCounter As Integer

            If Trim(Request("hdMailingListEntry_Save")) = "" Then Return False

            arrRow = Split(Trim(Request("hdMailingListEntry_Save")), "|~!")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 11 Then ReDim Preserve arrRow(10)
                drDtl = dtDtl.Select("pRowID='" & Trim(arr(0)) & "'")

                If drDtl.Length = 0 Then
                    drDtlNew = dtDtl.NewRow()
                    drDtlNew.Item("pRowID") = ""
                    drDtlNew.Item("DisplayName") = Trim(arr(1))
                    drDtlNew.Item("CompanyName") = Trim(arr(2))
                    drDtlNew.Item("EmailID") = Trim(arr(3))
                    drDtlNew.Item("Phone") = Trim(arr(4))
                    drDtlNew.Item("Mobile") = Trim(arr(5))
                    drDtlNew.Item("Fax") = Trim(arr(6))
                    drDtlNew.Item("Address") = Trim(arr(7))
                    drDtlNew.Item("Keywords") = Trim(arr(8))
                    drDtlNew.Item("recEnable") = Val(arr(9))
                    drDtlNew.Item("IsSelected") = Val(arr(10))
                    drDtlNew.Item("recDirty") = 1
                    dtDtl.Rows.Add(drDtlNew)
                    GetMailingListDetails = True
                Else
                    If drDtl(0).Item("DisplayName") <> Trim(arr(1)) _
                            Or drDtl(0).Item("DisplayName") <> Trim(arr(2)) _
                            Or drDtl(0).Item("EmailID") <> Trim(arr(3)) _
                            Or drDtl(0).Item("Phone") <> Trim(arr(4)) _
                            Or drDtl(0).Item("Mobile") <> Trim(arr(5)) _
                            Or drDtl(0).Item("Fax") <> Trim(arr(6)) _
                            Or drDtl(0).Item("Address") <> Trim(arr(7)) _
                            Or drDtl(0).Item("Keywords") <> Trim(arr(8)) _
                            Or drDtl(0).Item("recEnable") <> Val(arr(9)) _
                            Or drDtl(0).Item("IsSelected") <> Val(arr(10)) Then
                        drDtl(0).Item("DisplayName") = Trim(arr(1))
                        drDtl(0).Item("CompanyName") = Trim(arr(2))
                        drDtl(0).Item("EmailID") = Trim(arr(3))
                        drDtl(0).Item("Phone") = Trim(arr(4))
                        drDtl(0).Item("Mobile") = Trim(arr(5))
                        drDtl(0).Item("Fax") = Trim(arr(6))
                        drDtl(0).Item("Address") = Trim(arr(7))
                        drDtl(0).Item("Keywords") = Trim(arr(8))
                        drDtl(0).Item("recEnable") = Val(arr(9))
                        drDtl(0).Item("IsSelected") = Val(arr(10))
                        drDtl(0).Item("recDirty") = 1
                        GetMailingListDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Upload File "
        Private Function UploadFile() As String
            If IsNothing(inpfileup) Then Return ""
            If Not inpfileup.Visible Then Return ""

            Dim strFile, strFileName, xtr() As String
            strFile = inpfileup.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))
            If Trim(strFileName) = "" Then Return ""

            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & strFileName
            Try
                inpfileup.PostedFile.SaveAs(strFile)
                Return strFileName

            Catch ex As Exception
                ErrorCode2Msg("Could not upload the file to server")
                Return ""
            End Try
            Return ""
        End Function
#End Region

#End Region
#Region " Client Side Script "
        Protected Function BuildClientSideScript_ConfigureReport_MailingListEntry() As String
            Dim l, intStartRow As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "MailingListEntry_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Show Rows ------------------------------------------------------------------------
            intStartRow = (intSelectedPage * intPageSize)
            For l = intStartRow To dtDtl.Rows.Count - 1
                If l >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                strSomeScript &= "MailingListEntry_addItem('" & Trim(dtDtl.Rows(l).Item("pRowID")) & "'," _
                    & " " & (l + 1) & ",'" & Trim(dtDtl.Rows(l).Item("EmailID")) & "'," _
                    & " '" & Replace(Trim(dtDtl.Rows(l).Item("DisplayName")), "'", "&#39;") & "'," _
                    & " '" & Replace(Trim(dtDtl.Rows(l).Item("CompanyName")), "'", "&#39;") & "'," _
                    & " '" & Replace(Trim(dtDtl.Rows(l).Item("Phone")), "'", "&#39;") & "'," _
                    & " '" & Replace(Trim(dtDtl.Rows(l).Item("Mobile")), "'", "&#39;") & "'," _
                    & " '" & Replace(Trim(dtDtl.Rows(l).Item("Fax")), "'", "&#39;") & "'," _
                    & " '" & Replace(Trim(dtDtl.Rows(l).Item("Address")), "'", "&#39;") & "'," _
                    & " '" & Replace(Trim(dtDtl.Rows(l).Item("Keywords")), "'", "&#39;") & "'," _
                    & " " & Val(dtDtl.Rows(l).Item("recEnable")) & ", " _
                    & " " & Val(dtDtl.Rows(l).Item("IsSelected")) & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "MailingListEntry_SetIndex(MailingListEntry_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('MailingListEntry', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- Mailing List Entry ----------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("MailingListEntry_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MailCampaign/Scripts/MailingListEntry.js")
            sbScript.Append(BuildClientSideScript_ConfigureReport_MailingListEntry())
            '' ----------------------------------------------------------------------

            '' ---- Call Submit ------------------------------------------------------
            sbScript.Append("function callSubmit() {" & vbNewLine)
            sbScript.Append("   if(IsBlank(GetValueByID('txtMailingListName'))) {" & vbNewLine)
            sbScript.Append("       alert('Please specify Mailing List Name!');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtMailingListName', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if (!MailingListEntry_Save()) return false;" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intRefreshNAV = 1 Then
                sbScript.Append("   if (GetParentObjectByID('hdLoadUserID') != null) " & vbNewLine)
                sbScript.Append("       SetParentValueByID('hdCampaignID', '', '" & strMailingListID & "');" & vbNewLine)
                sbScript.Append("   SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If

            sbScript.Append("    SetAttributeByID('txtMailingListName', 'txt', 'focus', '');" & vbNewLine)

            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
