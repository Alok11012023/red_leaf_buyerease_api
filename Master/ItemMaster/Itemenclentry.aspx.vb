Namespace BuyerEaseBH

    Partial Class Itemenclentry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public dsAssoEncl, dsTemp, dsContact As DataSet
        Public dtHdr, dtEnclosure As DataTable
        Public dr() As DataRow

        Public strOptionID, strpRowID, strContextID, strContextType As String
        Public strRemoveStatus, str2view, strProfile, strAuditLog, strAssoID, strTitle, strFilePath As String
        Public intDtFormat, intMode, intAction, intSaveSuccess, intErrorCode As Int16
        Public strfRowid, updated, strContextString, strFileDate, strcontext As String
        Public strHdrID, strEnclID, strEnclRowID, strEnclType, strEnclTypeName, strEnclName As String
        Public blnHdrDirty As Boolean
        Dim dsStyle As DataSet
        Public intIsMandatory, inumVal, intcontext As Integer
        Public str() As String
       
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
            strContextID = Trim(Request("ContextID"))


            Dim str() As String = strContextID.Split("~")
            strcontext = ""
            For intcontext = 0 To str.Length - 1
                strcontext += "'" + str(intcontext) + "',"
            Next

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
            Me.Title = "Enclosures " & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString))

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
            Dim strcontext As String = ""
            Dim drow As DataRow
            Dim intSzLoop As Integer
            Dim str() As String = strContextID.Split("~")
            For intSzLoop = 0 To str.Length - 1
                strcontext += "'" + str(intSzLoop) + "'"
            Next
            '--Load Encl -----------------------------------

            strQry = " Select ISNULL(E.pRowID,'') As pRowID, Isnull(E.EnclType,'') as EnclType, ISNULL(E.ImageName,'') As ImageName, " & _
            " ISNULL(E.ImageExtn,'') As ImageExtn, ISNULL(E.Title,'') As Title, " & _
            " ISNULL(FileName,'') as FileName, 0 as RemoveFlag, ISNULL(ImagePathID,'') As ImagePathID, " & _
            " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(E.ImageExtn)),'') As FileIcon, ISNULL(numVal1, 0) As numVal1 " & _
            " from Enclosures E " & _
            " Where E.ContextID in (" & strcontext & ") and pRowID = '" & strpRowID & "' " & _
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
                inumVal = 1
            Else
                strEnclRowID = strpRowID
                'strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/Enclousers/" & Trim(dtEnclosure.Rows(0).Item("FileName")) & "." & Trim(dtEnclosure.Rows(0).Item("ImageExtn"))
                strFilePath = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(dtEnclosure.Rows(0).Item("ImagePathID"))) & "Enclousers/" & Trim(dtEnclosure.Rows(0).Item("FileName")) & "." & Trim(dtEnclosure.Rows(0).Item("ImageExtn"))
                inumVal = Val(dtEnclosure.Rows(0).Item("numVal1"))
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
            Dim strFile, strQry, strNewID, newContextID() As String
            Dim arrloop As Integer

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Return False
            End If

            strNewID = strEnclRowID
            strTitle = Trim(Request("txtTitle"))
            inumVal = Val(Request("chkNumVal1"))

            newContextID = strContextID.Split("~")
            For arrloop = 1 To newContextID.Length - 1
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
                        " EnclType, Title, IsMandatory, ImageName, ImageExtn, FileName, numVal1, recUser, ImagePathID ) " & _
                        " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & newContextID(arrloop) & "', '" & strContextType & "', " & _
                        " '" & cboFileType.SelectedValue & " ', '" & Replace(strTitle, "'", "''") & "', " & _
                        " " & intIsMandatory & ", " & _
                        " '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                        " '" & Replace(Trim(strFileExtn), "'", "''") & "', " & _
                        " '" & Replace(strActualName, "'", "''") & "', " & _
                        " " & inumVal & "," & _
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
                        " numVal1 = " & inumVal & "," & _
                         " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where ContextID = '" & newContextID(arrloop) & "' And ContextType = '" & strContextType & "' " & _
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

            Next
            strEnclRowID = strNewID
            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder


            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('ENCLENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class

End Namespace
