Namespace BuyerEaseBH

    Partial Class AddDigitalImage
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public dsAssoEncl, dsTemp, dsContact As DataSet
        Public dtHdr, dtEnclosure As DataTable
        Public dr() As DataRow

        Public strOptionID, strpRowID, strContextID, strContextType As String
        Public strRemoveStatus, str2view, strProfile, strAuditLog, strAssoID, strTitle, strFilePath As String
        Public intDtFormat, intMode, intAction, intSaveSuccess, intErrorCode As Int16
        Public strfRowid, updated, strContextString, strFileDate As String
        Public strHdrID, strEnclID, strEnclRowID, strEnclType, strEnclTypeName, strEnclName As String
        Public blnHdrDirty As Boolean
        Dim dsStyle As DataSet
        Public intIsMandatory As Integer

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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strHdrID = Trim(Request("POID"))
            'strContextID = Trim(Request("ContextID"))
            strContextID = "DEL0005669"
            intMode = Val(Request("Mode"))
            strContextType = Trim(Request("ContextType"))
            strEnclType = Trim(Request("EnclType"))
            strpRowID = Trim(Request("pRowID"))
            intIsMandatory = Val(Request("IsMandatory"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            If Not Page.IsPostBack Then
                LoadFileCombo()
            End If

            btnUpload.Attributes.Add("onclick", "return CallSubmit()")
            Me.Title = "Digitals" & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString))
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadFileCombo() As Boolean
            Dim strQuery As String
            Dim ds As DataSet

            ' == Fill File Types Combo ================================================================

            strQuery = " Select SubID, SubDescr, MainDescr from SysData22 " & _
                " Where GenID ='11' And MainID = '" & strContextType & "' " & _
                " Order by SubID "

            ds = CommonFxn.GetData(strQuery)

            FrontObject.FillDropDown(cboFileType, ds.Tables(0))
            cboFileType.Visible = intMode > 0 And cboFileType.Items.Count > 1
            If strEnclRowID <> "" Then
                cboFileType.SelectedValue = dtEnclosure.Rows(0).Item("EnclType")
            Else
                cboFileType.SelectedValue = ds.Tables(0).Rows(0).Item("SubID")
            End If

            ' ===============================================================================================
            Return True
        End Function
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim drow As DataRow

            '--Load Encl -----------------------------------

            strQry = " Select ISNULL(E.pRowID,'') As pRowID, Isnull(E.EnclType,'') as EnclType, ISNULL(E.ImageName,'') As ImageName, " & _
            " ISNULL(E.ImageExtn,'') As ImageExtn, ISNULL(E.Title,'') As Title, " & _
            " ISNULL(FileName,'') as FileName, 0 as RemoveFlag, ISNULL(ImagePathID,'') As ImagePathID, " & _
            " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(E.ImageExtn)),'') As FileIcon " & _
            " from Enclosures E " & _
            " Where E.ContextID = '" & strContextID & "' and pRowID = '" & strpRowID & "' " & _
            " And IsMandatory = " & Val(intIsMandatory) & ""
            '-----------------------------------------------
            dsAssoEncl = CommonFxn.GetData(strQry)
            dtEnclosure = dsAssoEncl.Tables(0)

            If dtEnclosure.Rows.Count < 1 Then
                intMode = 1
                strEnclRowID = ""
                drow = dtEnclosure.NewRow()
                drow.Item("Title") = ""
                dtEnclosure.Rows.Add(drow)
                strFilePath = ""
            Else
                strEnclRowID = strpRowID
                'strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/Enclousers/" & Trim(dtEnclosure.Rows(0).Item("FileName")) & "." & Trim(dtEnclosure.Rows(0).Item("ImageExtn"))
                strFilePath = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(dtEnclosure.Rows(0).Item("ImagePathID"))) & "Enclousers/" & Trim(dtEnclosure.Rows(0).Item("FileName")) & "." & Trim(dtEnclosure.Rows(0).Item("ImageExtn"))
            End If

            inpfileup.Visible = intMode > 0
            btnUpload.Visible = intMode > 0
            Return True
        End Function
        Protected Sub btnUpload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpload.ServerClick
            Dim strFile, strFileName, strFileExtn, xtr() As String

            ' -- Get File Details ------------------------------------------------
            strFile = inpfileup.PostedFile.FileName
            ' strFileDate = IO.File.GetCreationTime(strFile)

            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then
                ErrorCode2Msg("Please specify the file to upload!")
                Exit Sub
            End If

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            ' --------------------------------------------------------------------
            intSaveSuccess = 0
            intSaveSuccess = IIf(SaveEnclDetails(strFileName, strFileExtn, xtr(0)), 1, 0)
        End Sub
        Private Function SaveEnclDetails(ByVal strFileName As String, ByVal strFileExtn As String, ByVal strActualName As String) As Boolean
            Dim strFile, strQry, strNewID As String

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Return False
            End If

            strNewID = strEnclRowID
            strTitle = Trim(Request("txtTitle"))
            If Trim(strEnclRowID) = "" Then
                strNewID = CommonFxn.GenerateNewID("Enclosures")
            End If

            ' -- Upload File to Server -------------------------------------------
            strFileName = strNewID & "." & strFileExtn
            strFile = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(CommonFxn.AlternateFilePathToken)) & "Enclousers\" & Trim(strFileName)
            Try
                inpfileup.PostedFile.SaveAs(strFile)

            Catch ex As Exception
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg(ex.Message)
                Return False
            End Try
            ' --------------------------------------------------------------------

            If Trim(strEnclRowID) = "" Then
                strQry = " Insert Into Enclosures ( pRowID, LocID, ContextID, ContextType, " & _
                    " EnclType, Title, IsMandatory, ImageName, ImageExtn, FileName, recUser, ImagePathID ) " & _
                    " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strContextID & "', '" & strContextType & "', " & _
                    " '" & cboFileType.SelectedValue & " ', '" & Replace(strTitle, "'", "''") & "', " & _
                    " " & intIsMandatory & ", " & _
                    " '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                    " '" & Replace(Trim(strFileExtn), "'", "''") & "', " & _
                    " '" & Replace(strActualName, "'", "''") & "', " & _
                    " '" & CommonFxn.User.ID & "', " & _
                    " " & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'") & _
                    " )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Insert Enclosure")
                    Return False
                End If
            Else
                strQry = " Update Enclosures Set " & _
                    " EnclType = '" & cboFileType.SelectedValue & "', " & _
                    " Title = '" & Replace(strTitle, "'", "''") & "', " & _
                    " ImageName = '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                    " ImageExtn = '" & Replace(Trim(strFileExtn), "'", "''") & "', " & _
                    " FileName = '" & Replace(strActualName, "'", "''") & "', " & _
                    " /*FileDate = '" & strFileDate & "', */ " & _
                     " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                    " Where ContextID = '" & strContextID & "' And ContextType = '" & strContextType & "' " & _
                    "       And pRowID = '" & strEnclRowID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update Enclosure")
                    Return False
                End If
            End If
            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ErrorCode2Msg("")
            strEnclRowID = strNewID

            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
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
            sbScript.Append(" InitJS('ADDDIGITALIMAGE', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace

