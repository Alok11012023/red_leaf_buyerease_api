Namespace BuyerEaseBH

    Partial Class ImageEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public dsImage As DataSet
        Public dtImage As DataTable

        Public strOptionID, strSRID, strImageRowID, strContextString As String
        Public intMode, intSaveSuccess As Int16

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
            strSRID = Trim(Request("SRID"))
            strImageRowID = Trim(Request("ImageRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpload.Attributes.Add("onclick", "return CallSubmit()")
            Me.Title = "Images" & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString))
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim blnEdit As Boolean

            '-- Load Image ----------------------------------
            strQry = "Select SR.CustRefNo, ItemMst.ItemNo, ISNULL(SR.SRImageRowID,'') As SRImageRowID, SR.Status, " & _
                " ISNULL(SRI.pRowID,'') As ImageRowID, ISNULL(SRI.Title,'') As Title,  " & _
                " ISNULL(SRI.ImageName,'') As ImageName, ISNULL(SRI.ImageExtn,'') As ImageExtn, " & _
                " ISNULL(GenColor.MainDescr,'') As ColorDescr, "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " (Case ISNULL(SR.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " (Case ISNULL(SR.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode "
            Else
                strQry &= " ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' " & _
                    "               Or UserTeams.SubTeamID in (SR.TeamID, SR.MRTeam, ISNULL(SR.QRID, ''), ISNULL(SR.QPAID,''), ISNULL(SR.LRID, '')) ) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode "
            End If

            strQry &= " From SampleRqstHdr SR " & _
                " Left Join ItemMst ItemMst On ItemMst.pRowID = SR.ItemID " & _
                " Left Join SampleRqstImage SRI on SRI.SRID = SR.pRowID And SRI.pRowID = '" & strImageRowID & "' " & _
                " Left Join GenMst GenColor On GenColor.pGenRowID = SR.ColorID " & _
                " Where SR.pRowID = '" & strSRID & "' "
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " And SR.CustomerID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And SR.CustBuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " And SR.VendorID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And SR.VenMerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            End If

            dsImage = CommonFxn.GetData(strQry)
            dtImage = dsImage.Tables(0)
            If dtImage.Rows.Count < 1 Then Return False
            If Val(dtImage.Rows(0).Item("TeamMode")) < 0 Then Return False
            '-----------------------------------------------

            strImageRowID = dtImage.Rows(0).Item("ImageRowID")
            strContextString = "Sample Request " & FrontObject.removeZeros(strSRID, 3) _
                & "/" & IIf(Trim(dtImage.Rows(0).Item("CustRefNo")) = "", FrontObject.removeZeros(dtImage.Rows(0).Item("ItemNo"), 2), dtImage.Rows(0).Item("CustRefNo")) _
                & " " & Trim(dtImage.Rows(0).Item("ColorDescr"))

            '-- Set Mode -----------------------------------
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            If Trim(dtImage.Rows(0).Item("ImageRowID")) = "" Then
                If Not blnEdit Then Return False
                intMode = 1
            ElseIf Val(dtImage.Rows(0).Item("Status")) > 0 Then       ' 20 - Approved, 50 - Closed; 65 - Cancelled
                intMode = 0
            Else
                intMode = IIf(blnEdit, 2, 0)
            End If
            '-----------------------------------------------
            inpfileup.Visible = intMode > 0
            btnUpload.Visible = intMode > 0
            Return True
        End Function
#End Region

#Region " Save Data "
        Protected Sub btnUpload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpload.ServerClick
            Dim strQry, strFile, strFileName, strFileExtn, xtr() As String

            dtImage.Rows(0).Item("Title") = Trim(Request("txtTitle"))

            If Trim(strImageRowID) = "" And IsNothing(inpfileup.PostedFile.FileName) Then
                ErrorCode2Msg("Please specify the file to upload!")
                Exit Sub
            End If

            ' -- Get File Details ------------------------------------------------
            strFileName = "" : strFileExtn = ""
            If Trim(inpfileup.PostedFile.FileName) <> "" Then
                strFile = inpfileup.PostedFile.FileName
                xtr = Split(strFile, "\")
                strFileName = Trim(xtr(UBound(xtr)))
                xtr = Split(strFileName, ".")
                If Trim(dtImage.Rows(0).Item("Title")) = "" Then dtImage.Rows(0).Item("Title") = Trim(xtr(0))
                strFileExtn = Trim(xtr(UBound(xtr)))
            End If
            ' --------------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            If Trim(strImageRowID) = "" Then
                strImageRowID = CommonFxn.GenerateNewID("SampleRqstImage")
                strQry = " Insert Into SampleRqstImage ( pRowID, LocID, SRID, Title, " & _
                    " " & IIf(Trim(strFileName) = "", "", " ImageName, ImageExtn, ") & " " & _
                    " recUser, recAddUser) " & _
                    " Values ( '" & strImageRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strSRID & "', '" & Replace(dtImage.Rows(0).Item("Title"), "'", "''") & "', " & _
                    " " & IIf(Trim(strFileName) = "", "", "'" & Trim(strImageRowID) & "." & Trim(strFileExtn) & "', '" & Trim(strFileExtn) & "', ") & " " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Insert Sample Image")
                    Exit Sub
                End If
            Else
                strQry = " Update SampleRqstImage Set Title = '" & Replace(dtImage.Rows(0).Item("Title"), "'", "''") & "', " & _
                    " " & IIf(Trim(strFileName) = "", "", "ImageName = '" & Trim(strImageRowID) & "." & Trim(strFileExtn) & "', ImageExtn = '" & Trim(strFileExtn) & "', ") & " " & _
                    " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & strImageRowID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update Sample Image")
                    Exit Sub
                End If
            End If

            If Val(Request("chkDefault")) > 0 Then
                strQry = " Update SampleRqstHdr Set SRImageRowID = '" & strImageRowID & "' " & _
                    " Where pRowID = '" & strSRID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update Sample Image")
                    Exit Sub
                End If
                'strQry = " Update SampleRqstHdr Set SRImageRowID = " & IIf(Val(Request("chkDefault")) > 0, "'" & Trim(strImageRowID) & "'", "Null") & " " & _
                '    " Where pRowID = '" & strSRID & "' "
                'If CommonFxn.ExecuteQuery(strQry) < 0 Then
                '    CommonFxn.ExecuteQuery("RollBack Tran")
                '    ErrorCode2Msg("Could not Update Sample Image")
                '    Exit Sub
                'End If
            End If
            ' -- Upload Image ----------------------------------------------------
            If Trim(inpfileup.PostedFile.FileName) <> "" Then
                strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "SRImage\" & strImageRowID & "." & strFileExtn
                On Error GoTo errFlg
                inpfileup.PostedFile.SaveAs(strFile)
                On Error GoTo 0
            End If
            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg("")
            Exit Sub

errFlg:
            CommonFxn.ExecuteQuery("RollBack Tran")
            ErrorCode2Msg(Err.Description)
        End Sub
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
            sbScript.Append(" InitJS('IMAGEENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
