Namespace BuyerEaseBH

    Partial Class CampaignEntry
        Inherits System.Web.UI.Page
#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As DataSet
        Public dtDtl As DataTable

        Public strOptionID, strCampaignID As String
        Public strAuditLog As String
        Public intMode, intDtFormat, intRefreshNAV As Integer
        Public blnCampaign As Boolean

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
            strCampaignID = Trim(Request("pRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Trim(Request("hdCampaignID")) <> "" Then strCampaignID = Trim(Request("hdCampaignID"))

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return callSubmit()")

            Me.Title = "Mail Campaign"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strSql As String
            Dim drow As DataRow

            ' ==== Get Campaign Details ============================================
            strSql = "Select cl.pRowID, cl.CampaignTitle, cl.Subject,  cl.CampaignBody, cl.CampaignType, " & _
                " cl.recUser, ISNULL(um.UserName,'') as recUserName, cl.recDt, " & _
                " cl.recAddUser, ISNULL(umAdd.UserName,'') as recAddUserName, cl.recAddDt " & _
                " From CampaignList cl " & _
                " Left Join UserMaster um on um.pUserID = cl.recUser " & _
                " Left Join UserMaster umAdd on umAdd.pUserID = cl.recAddUser " & _
                " Where cl.pRowID = '" & strCampaignID & "' "
            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)
            ' ======================================================================

            If Dataset.Tables(0).Rows.Count < 1 Then        ' Add Mode
                intMode = 1
                strCampaignID = ""
                drow = dtDtl.NewRow()
                drow.Item("pRowID") = strCampaignID
                drow.Item("CampaignTitle") = ""
                drow.Item("Subject") = ""
                drow.Item("CampaignBody") = ""
                drow.Item("CampaignType") = 1
                drow.Item("recDt") = Format(Now, "dd/MMM/yyyy")
                drow.Item("recAddDt") = Format(Now, "dd/MMM/yyyy")
                drow.Item("recUserName") = CommonFxn.User.Name
                dtDtl.Rows.Add(drow)
            Else
                intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtDtl.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtDtl.Rows(0).Item("recAddDt") < dtDtl.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtDtl.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtDtl.Rows(0).Item("recUserName"))
            End If
            ' ======================================================================

            blnCampaign = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")

            If intMode = 1 Then
                If Not blnCampaign  Then Return False
            Else
                intMode = IIf(blnCampaign, 2, 0)
            End If

            If Not Page.IsPostBack Then
                FrontObject.Add2DropDown(cboCampaignType, "Text", "0")
                FrontObject.Add2DropDown(cboCampaignType, "HTML", "1")
                cboCampaignType.SelectedIndex = IIf(dtDtl.Rows(0).Item("CampaignType") = 1, 1, 0)
            End If
            ' ======================================================================

            cboCampaignType.Enabled = intMode > 0
            btnUpdate.Visible = intMode > 0
            Return True
        End Function

#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strSql As String
            Dim blnHdrDirty As Boolean

            ' -- Get Form Values to Datatables ---------------------------
            blnHdrDirty = GetFormValuesToDataTables()
            ' ------------------------------------------------------------

            If Not blnHdrDirty And Trim(strCampaignID) <> "" Then Exit Sub

            ' == Save Header Information ==============================================================================
            ' -- Server side Validations ---------------------------------
            strSql = " Select pRowID from CampaignList " & _
               " Where pRowID <> '" & Trim(strCampaignID) & "' " & _
               "    And CampaignTitle = '" & Replace(dtDtl.Rows(0).Item("CampaignTitle"), "'", "''") & "' "
            Dataset = CommonFxn.GetData(strSql)
            If Dataset.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Campaign already in user! Please choose another Campaign Name.")
                Exit Sub
            End If
            ' ------------------------------------------------------------

            ' -- Save DataTable to Database ------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Save Header Information --------------------------------
            If Trim(strCampaignID) = "" Then
                strCampaignID = CommonFxn.GenerateNewID("CampaignList")

                'Inserting the Data
                strSql = "Insert into CampaignList ( pRowID, LocID, CampaignTitle, Subject, CampaignBody, CampaignType, " & _
                    " recDirty, recEnable, recAddUser, recUser ) " & _
                    " Values ('" & strCampaignID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Replace(dtDtl.Rows(0).Item("CampaignTitle"), "'", "''") & "', " & _
                    " '" & Replace(dtDtl.Rows(0).Item("Subject"), "'", "''") & "', " & _
                    " '" & Replace(dtDtl.Rows(0).Item("CampaignBody"), "'", "''") & "', " & _
                    " " & dtDtl.Rows(0).Item("CampaignType") & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' ) "
                If CommonFxn.ExecuteQuery(strSql, strCampaignID, "Insertion of Campaign", "CampaignList") < 0 Then
                    strCampaignID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not insert Campaign record!")
                    Exit Sub
                End If
            Else
                strSql = " Update CampaignList set " & _
                    " CampaignTitle = '" & Replace(dtDtl.Rows(0).Item("CampaignTitle"), "'", "''") & "', " & _
                    " Subject = '" & Replace(dtDtl.Rows(0).Item("Subject"), "'", "''") & "', " & _
                    " CampaignBody = '" & Replace(dtDtl.Rows(0).Item("CampaignBody"), "'", "''") & "', " & _
                    " CampaignType = " & dtDtl.Rows(0).Item("CampaignType") & ", " & _
                    " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID='" & strCampaignID & "' "
                If CommonFxn.ExecuteQuery(strSql, strCampaignID, "Updation of Campaign", "CampaignList") < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Campaign record!")
                    Exit Sub
                End If
            End If
            ' ===========================================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")


            intRefreshNAV = 1
            LoadData()
            ErrorCode2Msg("")
        End Sub

        Private Function GetFormValuesToDataTables() As Boolean
            Dim blnAddrDirty As Boolean


            ' -- Get Header Information ----------------------------------
            blnAddrDirty = GetOneValuesToOneField("CampaignTitle", Trim(Request("txtCampaignTitle")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("Subject", Trim(Request("txtSubject")), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("CampaignBody", Replace(Replace(Replace(Trim(Request("txtCampaignBody")), "&amp;", "&"), "&gt;", ">"), "&lt;", "<"), blnAddrDirty)
            blnAddrDirty = GetOneValuesToOneField("CampaignType", IIf(cboCampaignType.SelectedIndex = 1, 1, 0), blnAddrDirty)

            GetFormValuesToDataTables = blnAddrDirty
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtDtl.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtDtl.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtDtl.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtDtl.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtDtl.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtDtl.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtDtl.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If Trim(dtDtl.Rows(0).Item(strFieldName)) <> Trim(strObjectValue) Then
                    dtDtl.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('CAMPAIGNENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
