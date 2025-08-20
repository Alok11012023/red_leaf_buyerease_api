Namespace BuyerEaseBH

    Partial Class EDIFileLog
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl As DataTable

        Public strOptionID As String
        Public strRemoveStatus, strEDIType, strEDITypeDs, strProfileID, strProfileDs, strProfileFileType, strProfileFileExtn As String
        Public intDtFormat, intOpenMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages, iWorkType As Integer
        Public blnImport, blnAutoMap, blnProcess, blnSkip, blnSR_Spiral As Boolean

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIFileLog))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))
            strEDIType = Trim(Request("EDIType"))
            strProfileID = Trim(Request("ProfileID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            blnImport = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnAutoMap = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
            If Not blnProcess Then blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
            blnSkip = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")
            inpfileup.Visible = blnImport

            ' ----- Work on Paging ----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()

            If Trim(strEDITypeDs) = "" Or Trim(strProfileDs) = "" Then Response.Redirect(CommonFxn.GErrorPage)

            blnSR_Spiral = (Trim(strProfileID) = "DEL0000015")
            btnSkip.Visible = blnSR_Spiral AndAlso blnSkip
            btnAutoMap.Visible = blnSR_Spiral AndAlso blnAutoMap
            btnAutoProcess.Visible = blnSR_Spiral AndAlso blnProcess

            btnSkip.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to SKIP the selected EDI File(s)?')")
            btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected EDI File(s)?')")
            btnAutoMap.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to AUTO MAP?')")
            btnAutoProcess.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to AUTO PROCESS?')")
            ErrorCode2Msg()
            Me.Title = "EDI File Log"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strEDITable As String

            If strEDIType = "SR" Then
                strEDITable = "EDIImportFileDataSR0"
            ElseIf strEDIType = "VS" Then
                strEDITable = "EDI_DSR0"
            Else : strEDITable = "EDIImportFileData0"
            End If
            ' ------- Load Profile Details ----------------------------------------------
            strSql = "Select sys.MainDescr as EDITypeDs, ediProfile.ProfileName, ediProfile.FileType, ediProfile.FileExtn,Isnull(ediProfile.WORKTYPE,0) As WORKTYPE " & _
                " From EDIProfileHdr ediProfile " & _
                " Inner Join sysData22 sys On sys.GenID = '61' And sys.MainID = ediProfile.EDIType " & _
                " Where ediProfile.pRowID = '" & strProfileID & "' "
            ' ---------------------------------------------------------------------------

            ' ------- Load List of Files already Uploaded -------------------------------
            strSql &= "             " & Chr(253) & "            " & _
                " Select ediFile.pRowID, ediFile.EDIFileName, ediFile.EDIFileExtn, " & _
                " ediFile.EDIFileCreationDate, ediFile.EDIFileModificationDate, ediFile.EDIFileSize, " & _
                " ISNULL((Select Count(*) from " & strEDITable & " d0 " & _
                "               Where d0.EDIFileID = ediFile.pRowID),0) As recTotal, " & _
                " ISNULL((Select Count(*) from " & strEDITable & " d0 " & _
                "               Where d0.EDIFileID = ediFile.pRowID And recSkipDt is not null),0) As recSkipped, " & _
                " ISNULL((Select Count(*) from " & strEDITable & " d0 " & _
                "               Where d0.EDIFileID = ediFile.pRowID And recProcessDt is not null),0) As recProcessed, " & _
                " ISNULL((Select Count(*) from " & strEDITable & " d0 " & _
                "               Where d0.EDIFileID = ediFile.pRowID And recProcessDt is null " & _
                "                       And recSkipDt is null And IsMapped>0),0) As recMapped, " & _
                " ISNULL((Select Count(*) from " & strEDITable & " d0 " & _
                "               Where d0.EDIFileID = ediFile.pRowID And recProcessDt is null " & _
                "                       And recSkipDt is null And IsMapped=0),0) As recPending, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft " & _
                "               Where ft.FileExtn = Upper(ediFile.EDIFileExtn)),'') As FileIcon, " & _
                " ediFile.ImportDt, ediFile.recUser, ISNULL(um.UserName,'') as recUserName, ediFile.recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, 0 as recDirty " & _
                " From EDIUploadFileLog ediFile " & _
                " Left Join UserMaster um On um.pUserID = ediFile.recUser " & _
                " Where 1=1 AND ediFile.EDIProfileID='" & strProfileID & "' "
            If strList <> "" Then strSql &= " And " & strList

            If Trim(txtSearch.Value) <> "" Then
                strSql &= " And (ediFile.FileName like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') "
            End If
            strSql &= " Order by ediFile.pRowID Desc "
            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(1)

            ' --- Set Profile Value ----------------------------------
            If Dataset.Tables(0).Rows.Count > 0 Then
                strEDITypeDs = Dataset.Tables(0).Rows(0).Item("EDITypeDs")
                strProfileDs = Dataset.Tables(0).Rows(0).Item("ProfileName")
                strProfileFileType = Dataset.Tables(0).Rows(0).Item("FileType")
                strProfileFileExtn = Dataset.Tables(0).Rows(0).Item("FileExtn")
                iWorkType = Val(Dataset.Tables(0).Rows(0).Item("WORKTYPE"))
            End If
            ' --------------------------------------------------------

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(1).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Function

        Public Sub FillGrid()
            btnImport.Visible = blnImport : btnRemove.Visible = False : btnSkip.Visible = False : btnAutoMap.Visible = False : btnAutoProcess.Visible = False
            If IsNothing(dtDtl) OrElse dtDtl.Rows.Count < 1 Then Exit Sub
            Dim j As Integer
            Dim strValue, strValue2, strAnchorEDIFile, strAnchorEDINav As String

            ' ---------------- Set Button Visibility ---------------------------------------------------
            btnRemove.Visible = blnImport : btnSkip.Visible = blnSR_Spiral AndAlso blnSkip
            btnAutoMap.Visible = blnSR_Spiral AndAlso blnAutoMap : btnAutoProcess.Visible = blnSR_Spiral AndAlso blnProcess
            '-------------------------------------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='3' rowspan='2' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomSilver'>File Name</td>")
            Response.Write("<td colspan='5' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomWhite'>File Statistics</td>")
            Response.Write("<td colspan='6' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomWhite'>Data Statistics</td>")
            If blnImport OrElse btnSkip.Visible OrElse btnAutoMap.Visible OrElse btnAutoProcess.Visible Then
                Response.Write("<td rowspan='2' valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRightSilver BorderBottomSilver'>Select")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Size</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Date Created</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Date Modified</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Uploaded On</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Uploaded By</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Imported On</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Total</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Not Mapped</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Mapped</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Processed</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderBottomSilver'>Skipped</td>")
            Response.Write("</tr>")
            '-------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorEDIFile = "EDI_ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/EDI/" _
                    & Trim(dtDtl.Rows(j).Item("pRowID")) & "." & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & Chr(34) & ")"
                strAnchorEDINav = "EDI_ViewNav(" & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ",##STAT##)"
                Response.Write("<tr>")

                ' File Status
                strValue = "" : strValue2 = ""
                Response.Write("<td width='1%' class='BorderLeftSilver BorderBottom' align=left valign=top noWrap>")
                If Val(dtDtl.Rows(j).Item("recProcessed")) < 1 AndAlso Val(dtDtl.Rows(j).Item("recSkipped")) = Val(dtDtl.Rows(j).Item("recTotal")) Then ' No Process But Skipped - Cross
                    strValue = "cross.gif" : strValue2 = "No Process But All Skipped"
                ElseIf Val(dtDtl.Rows(j).Item("recProcessed")) > 0 AndAlso Val(dtDtl.Rows(j).Item("recSkipped")) > 0 Then
                    strValue = "accept_red.gif" : strValue2 = Val(dtDtl.Rows(j).Item("recProcessed")) & " Processed And " & Val(dtDtl.Rows(j).Item("recSkipped")) & " Skipped"
                ElseIf Val(dtDtl.Rows(j).Item("recProcessed")) > 0 AndAlso Val(dtDtl.Rows(j).Item("recTotal")) = Val(dtDtl.Rows(j).Item("recProcessed")) Then
                    strValue = "accept.gif" : strValue2 = dtDtl.Rows(j).Item("recProcessed") & " Processed."
                ElseIf Val(dtDtl.Rows(j).Item("recPending")) > 0 Then
                    strValue = "hourglass.gif" : strValue2 = "Pending"
                End If

                If Trim(strValue) <> "" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/" & strValue
                    Response.Write("<img alt='" & strValue2 & "' src='" & strValue & "' />")
                End If
                Response.Write("&nbsp;</td>")

                ' File Icon
                strValue = ""
                Response.Write("<td width='1%' class='BorderBottom' align=left valign=top noWrap>")
                If Trim(dtDtl.Rows(j).Item("EDIFileName")) <> "" Then
                    If Trim(dtDtl.Rows(j).Item("FileIcon")) <> "" Then
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                            & "images/" & Trim(dtDtl.Rows(j).Item("FileIcon"))
                    Else
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                    End If
                    Response.Write("<img style='cursor: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strAnchorEDIFile & "' />")
                End If
                Response.Write("&nbsp;</td>")

                ' EDI FIle Name
                Response.Write("<td align='left' valign='top' class='BorderBottom questext2'>")
                Response.Write("<a class='AncHomePage' href='javascript:" & strAnchorEDIFile & "'>" & Trim(dtDtl.Rows(j).Item("EDIFileName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' File Size
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2'>")
                Response.Write("" & Format(dtDtl.Rows(j).Item("EDIFileSize"), "##,##0") & " KB")
                Response.Write("&nbsp;</td>")

                ' Date Created
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("EDIFileCreationDate"), intDtFormat, True, False) & "")
                Response.Write("&nbsp;</td>")

                ' Date Modified 
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("EDIFileModificationDate"), intDtFormat, True, False) & "")
                Response.Write("&nbsp;</td>")

                ' Uploaded On 
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recDt"), intDtFormat, True, False) & "")
                Response.Write("&nbsp;</td>")

                ' Uploaded by
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("recUserName")) & "")
                Response.Write("&nbsp;</td>")

                ' Imported by
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2'>")
                If blnImport And IsDBNull(dtDtl.Rows(j).Item("ImportDt")) Then
                    Response.Write("<a class='AncHomePage'  href='javascript:ImportFile(" & Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34) & ")'>Import</a>")
                Else
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ImportDt"), intDtFormat, True, True) & "")
                End If
                Response.Write("&nbsp;</td>")

                ' Total
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2'>")
                If Val(dtDtl.Rows(j).Item("recTotal")) > 0 Then
                    Response.Write("<a class='questions'  href='javascript:" & Replace(strAnchorEDINav, "##STAT##", "99") & "'>")
                    Response.Write("" & Format(Val(dtDtl.Rows(j).Item("recTotal")), "##,###") & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Pending
                strValue = ""
                If Not blnSR_Spiral AndAlso blnAutoMap AndAlso dtDtl.Rows(j).Item("recPending") > 0 Then
                    strValue = "title='header=[Mapping] body=[Click the count to try and automatically map the values]'"
                End If
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2' " & strValue & ">")
                If Not blnSR_Spiral AndAlso blnAutoMap Then
                    Response.Write("<a class='AncHomePage'  href='javascript:MapFile(" & Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34) & "," & Chr(34) & strEDIType & Chr(34) & "," & Chr(34) & strProfileID & Chr(34) & ")'>")
                ElseIf Val(dtDtl.Rows(j).Item("recPending")) > 0 Then
                    Response.Write("<a class='questions'  href='javascript:" & Replace(strAnchorEDINav, "##STAT##", "2") & "'>")
                End If
                Response.Write("" & Format(dtDtl.Rows(j).Item("recPending"), "##,###") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Mapped
                strValue = ""
                If Not blnSR_Spiral AndAlso blnProcess AndAlso dtDtl.Rows(j).Item("recMapped") > 0 Then
                    strValue = "title='header=[Process] body=[Click the count to process mapped records]'"
                End If
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2' " & strValue & ">")
                If Not blnSR_Spiral AndAlso blnProcess Then
                    Response.Write("<a class='AncHomePage'  href='javascript:ProcessFile(" & Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34) & ")'>")
                ElseIf Val(dtDtl.Rows(j).Item("recMapped")) > 0 Then
                    Response.Write("<a class='questions'  href='javascript:" & Replace(strAnchorEDINav, "##STAT##", "3") & "'>")
                End If
                Response.Write("" & Format(dtDtl.Rows(j).Item("recMapped"), "##,###") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Processed
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2'>")
                If Val(dtDtl.Rows(j).Item("recProcessed")) > 0 Then
                    Response.Write("<a class='questions'  href='javascript:" & Replace(strAnchorEDINav, "##STAT##", "4") & "'>")
                    Response.Write("" & Format(dtDtl.Rows(j).Item("recProcessed"), "##,###") & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Skipped
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom questext2'>")
                If Val(dtDtl.Rows(j).Item("recSkipped")) > 0 Then
                    Response.Write("<a class='questions'  href='javascript:" & Replace(strAnchorEDINav, "##STAT##", "15") & "'>")
                    Response.Write("" & Format(dtDtl.Rows(j).Item("recSkipped"), "##,###") & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                If blnImport OrElse btnSkip.Visible OrElse btnAutoMap.Visible OrElse btnAutoProcess.Visible Then
                    Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom BorderRightSilver questext2'>")
                    Response.Write("<input type=checkbox id='chkRemAdd' name='chkRemAdd' value='" & dtDtl.Rows(j).Item("pRowID") & "!~|" & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & "'>")
                    Response.Write("&nbsp;</td>")
                End If
            Next

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & 14 + IIf(blnImport OrElse btnSkip.Visible OrElse btnAutoMap.Visible OrElse btnAutoProcess.Visible, 1, 0) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")


        End Sub
#End Region

#Region " Upload File "
        Protected Sub btnUpload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpload.ServerClick
            Dim strQry, strNewID, strFile, strFileName, strFileExtn, xtr() As String
            Dim dblFileSize As Double
            Dim dtCreation, dtModified As Date

            ' -- Get File Details ------------------------------------------------
            strFile = inpfileup.PostedFile.FileName
            dtCreation = IO.File.GetCreationTime(strFile)
            If IO.File.GetCreationTime(strFile) < "1-1-1900" Then
                dtCreation = Now.Date()
            Else
                dtCreation = IO.File.GetCreationTime(strFile)
            End If

            If IO.File.GetLastWriteTime(strFile) < "1-1-1900" Then
                dtModified = Now.Date()
            Else
                dtModified = IO.File.GetLastWriteTime(strFile)
            End If

            dblFileSize = inpfileup.PostedFile.ContentLength / 1024

            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then
                ErrorCode2Msg("Please specify the file to upload!")
                Exit Sub
            End If

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            If InStr("__" & Trim(LCase(strProfileFileExtn)) & "__" & Trim(LCase(strProfileFileExtn)) & "x__", "_" & Trim(LCase(strFileExtn)) & "_") < 1 Then ' Trim(LCase(strFileExtn)) <> Trim(LCase(strProfileFileExtn)) Then
                ErrorCode2Msg("Please specify " & strProfileFileType & " file having '" & strProfileFileExtn & "' extension.")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' -- Server-side Validation ------------------------------------------
            strQry = " Select ediFile.pRowID, ediFile.EDIFileName, ediFile.EDIFileExtn, " & _
                " ediFile.EDIFileCreationDate, ediFile.EDIFileModificationDate, ediFile.EDIFileSize, " & _
                " ediFile.ImportDt, ediFile.recUser, ISNULL(um.UserName,'') as recUserName, ediFile.recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, 0 as recDirty " & _
                " From EDIUploadFileLog ediFile " & _
                " Left Join UserMaster um On um.pUserID = ediFile.recUser " & _
                " Where ediFile.EDIFileName = '" & Trim(Replace(Trim(strFileName), "'", "''")) & "' "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("EDI File had already been uploaded " & _
                    " by " & Dataset.Tables(0).Rows(0).Item("recUserName") & " " & _
                    " on " & CommonFxn.DateCheck.GetStringToDate(Dataset.Tables(0).Rows(0).Item("recDt"), intDtFormat, True) & " ")
                Exit Sub
            End If
            ' --------------------------------------------------------

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Insert EDI Import File Log")
                Exit Sub
            End If
            ' --------------------------------------------------------------------


            ' -- Save File Log ---------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            strNewID = CommonFxn.GenerateNewID("EDIUploadFileLog")
            strQry = " Insert Into EDIUploadFileLog ( pRowID, LocID, EDIProfileID, " & _
                " EDIFileName, EDIFileExtn, EDIFileSize, EDIFileCreationDate, EDIFileModificationDate, " & _
                " ImportDt, recDirty, recEnable, recUser, recDt ) " & _
                " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strProfileID & "', '" & Trim(Replace(Trim(strFileName), "'", "''")) & "', " & _
                " '" & Trim(Replace(Trim(strFileExtn), "'", "''")) & "', " & dblFileSize & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtCreation, intDtFormat), intDtFormat) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtModified, intDtFormat), intDtFormat) & ", " & _
                " null, 1, 1, '" & CommonFxn.User.ID & "', getdate() ) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Insert EDI Import File Log")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' -- Upload File to Server -------------------------------------------
            strFileName = strNewID & "." & strFileExtn
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "EDI\" & Trim(strFileName)
            Try
                inpfileup.PostedFile.SaveAs(strFile)

            Catch ex As Exception
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg(ex.Message)
                Exit Sub
            End Try
            ' --------------------------------------------------------------------

            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ErrorCode2Msg("")

            ' -- Import Data ----------------------------------------------------
            ImportFile(strNewID)
            ' --------------------------------------------------------------------

            ' -- Refresh Data ----------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Delete & Skip File "
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strQry, arrRow(), arrCheck() As String
            Dim i, intError As Integer

            strQry = Request("chkRemAdd")
            If Trim(strQry) = "" Then Exit Sub
            arrRow = strQry.Split(",")
            For i = 0 To arrRow.Length - 1

                arrCheck = Split(arrRow(i), "!~|")

                intError = CommonFxn.ExecuteQuery("Begin Tran")
                ' -- Delete EDI FIle Log ---------------------------------------------
                If intError >= 0 Then
                    strQry = " Delete EDIUploadFileLog Where  pRowID = '" & arrCheck(0) & "' "
                    intError = CommonFxn.ExecuteQuery(strQry)
                End If
                ' --------------------------------------------------------------------
                ' -- Delete EDI FIle -------------------------------------------------
                If intError >= 0 Then
                    Try
                        strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                            & "EDI\" & arrCheck(0) & "." & arrCheck(1)
                        IO.File.Delete(strQry)
                    Catch ex As Exception
                        intError = -1
                    End Try
                End If
                ' --------------------------------------------------------------------

                If intError >= 0 Then
                    CommonFxn.ExecuteQuery("COMMIT TRAN")
                Else
                    CommonFxn.ExecuteQuery("RollBack Tran")
                End If

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intError >= 0, 1, 0) & "`" & FrontObject.removeZeros(arrCheck(0), 3)
            Next

            ' -- Refresh Data ----------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------
        End Sub

        Protected Sub btnSkip_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSkip.ServerClick
            If Not blnSR_Spiral Then Exit Sub
            Dim strQry, arrRow(), arrCheck() As String
            Dim i, intError As Integer

            strQry = Request("chkRemAdd")
            If Trim(strQry) = "" Then Exit Sub
            arrRow = strQry.Split(",")
            For i = 0 To arrRow.Length - 1

                arrCheck = Split(arrRow(i), "!~|")

                intError = CommonFxn.ExecuteQuery("Begin Tran")
                ' -- Skip EDI FIle Log ----------------------------------------------
                If intError >= 0 Then
                    strQry = " UPDATE EDIUploadFileLog SET recSkipUser = '" & CommonFxn.User.ID & "', recSkipDt = GetDate() " & _
                        " WHERE pRowID = '" & arrCheck(0) & "' "
                    intError = CommonFxn.ExecuteQuery(strQry)
                End If
                ' --------------------------------------------------------------------

                ' -- Skip EDIImportFileDataSR0 ---------------------------------------
                If intError >= 0 Then
                    strQry = " UPDATE EDIImportFileDataSR0 SET recSkipDt = GetDate() " & _
                        " WHERE EDIFileID = '" & arrCheck(0) & "' " & _
                        "       AND recProcessDt IS NULL AND recSkipDt IS NULL "
                    intError = CommonFxn.ExecuteQuery(strQry)
                End If
                If intError >= 0 Then
                    CommonFxn.ExecuteQuery("COMMIT TRAN")
                Else
                    CommonFxn.ExecuteQuery("RollBack Tran")
                End If
                ' --------------------------------------------------------------------

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intError >= 0, 1, 0) & "`" & FrontObject.removeZeros(arrCheck(0), 3)
            Next

            ' -- Refresh Data ----------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------
        End Sub
#End Region

#Region " Import File "
        Protected Sub btnImport_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnImport.ServerClick
            Dim strImportRowID As String

            strImportRowID = Trim(Request("hdImportRowID"))
            If Trim(strImportRowID) = "" Then
                ErrorCode2Msg("Please specify the file to Import!")
                Exit Sub
            End If

            ' -- Fetch File Details ----------------------------------------------
            ImportFile(strImportRowID)
            ' --------------------------------------------------------------------

            ' -- Refresh Data ----------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------
        End Sub

        Private Sub ImportFile(ByVal strImportRowID As String)
            If Trim(strImportRowID) = "" Then Return

            ' -- Fetch File Details ----------------------------------------------
            Dim EDIFxn As New EDIFileImport(CommonFxn)
            EDIFxn.ImportFile(strImportRowID)
            ErrorCode2Msg(EDIFxn.ErrorMessage)
            ' --------------------------------------------------------------------

            ' -- Auto Map File Details -------------------------------------------
            If blnSR_Spiral Then
                AutoMap_SR()
                'AutoProcess_SR()
            End If

            ' --------------------------------------------------------------------
        End Sub
#End Region

#Region " Map File "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetListToMap(ByVal strMapRowID As String, ByVal sEdiType As String, ByVal sProfileID As String) As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")

            Dim strSQL, strTableName As String
            Dim intLoop As Integer
            Dim ds0 As DataSet
            strTableName = ""
            ' ----- Load File Data -----------------------------------------------

            If sEdiType = "SR" AndAlso sProfileID = "DEL0000015" Then
                strTableName = "EDIImportFileDataSR0"
            ElseIf sEdiType = "VS" Then
                strTableName = "EDI_DSR0"
            Else
                strTableName = "EDIImportFileData0"
            End If

            strSQL = " Select pl.EDIType, d0.pRowID As EDIpRowID " & _
                " From " & strTableName & " d0 " & _
                " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
                " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
                " Where fl.pRowID = '" & strMapRowID & "' And d0.recProcessDt is null And d0.recSkipDt is null "

            ds0 = CommonFxn.GetData(strSQL)
            ' --------------------------------------------------------------------

            ' -- Map File Data ---------------------------------------------------
            strSQL = ""
            For intLoop = 0 To ds0.Tables(0).Rows.Count - 1
                strSQL &= IIf(Trim(strSQL) = "", "", "|") _
                    & Trim(ds0.Tables(0).Rows(intLoop).Item("EDIType")) & "~" & Trim(ds0.Tables(0).Rows(intLoop).Item("EDIpRowID"))
            Next
            ' --------------------------------------------------------------------
            Return strSQL
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function AutoMapAPO(ByVal strEDIType As String, ByVal strData0RowID As String, ByVal sProfileID As String) As Int16
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            Dim EDIFxn As New EDIImport(CommonFxn)
            If Not EDIFxn.MapEDIData(strEDIType, strData0RowID, sProfileID) Then Return -1
            Return 1
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetSRListToMap(ByVal strMapRowID As String) As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")

            Dim strSQL As String
            Dim intLoop As Integer
            Dim ds0 As DataSet

            ' ----- Load File Data -----------------------------------------------
            strSQL = " Select pl.EDIType, d0.pRowID As EDIpRowID " & _
                " From EDIImportFileDataSR0 d0 " & _
                " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
                " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
                " Where fl.pRowID = '" & strMapRowID & "' And d0.recProcessDt is null And d0.recSkipDt is null "
            ds0 = CommonFxn.GetData(strSQL)
            ' --------------------------------------------------------------------

            ' -- Map File Data ---------------------------------------------------
            strSQL = ""
            For intLoop = 0 To ds0.Tables(0).Rows.Count - 1
                strSQL &= IIf(Trim(strSQL) = "", "", "|") _
                    & Trim(ds0.Tables(0).Rows(intLoop).Item("EDIType")) & "~" & Trim(ds0.Tables(0).Rows(intLoop).Item("EDIpRowID"))
            Next
            ' --------------------------------------------------------------------
            Return strSQL
        End Function

        Protected Sub btnAutoMap_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnAutoMap.ServerClick
            If Not blnSR_Spiral Then Return

            AutoMap_SR()
            ' -- Refresh Data ----------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------
        End Sub

        Private Sub AutoMap_SR()
            Dim strQry As String

            ' -- Refresh Data ----------------------------------------------------
            strQry = "EXEC EDIX_AutoMap @ProfileID = 'S', @recUser = '" & CommonFxn.User.ID & "', @LocID = '" & CommonFxn.ApplicationValues.Item("Location") & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Error while Auto Map data. Please try after some time.")
            End If
            ' --------------------------------------------------------------------
            AutoMapSRMultipleImages_Spiral()

        End Sub

        Private Sub AutoMapSRMultipleImages_Spiral()
            Dim strQry, strMultipleImage, arrMultipleImage(), strMultipleImageAction As String
            Dim iLoop, iInnerLoop, iArrLength As Integer
            Dim dt As DataTable

            strQry = ""
            iLoop = 0 : iInnerLoop = 0

            strQry = "SELECT md.pRowID, md.ProductPictureMultiple " & _
                " FROM EDIImportFileDataSR0 md " & _
                " INNER JOIN EDIUploadFileLog fl on fl.pRowID = md.EDIFileID   " & _
                " WHERE fl.EDIProfileID = 'DEL0000015'  " & _
                " AND ISNULL(ProductPictureMultiple,'') <> '' " & _
                " AND md.recProcessDt IS NULL AND md.recSkipDt IS NULL " & _
                " AND md.IsMapped = 1"

            Dataset = CommonFxn.GetData(strQry)

            If IsNothing(Dataset) OrElse Dataset.Tables.Count < 1 Then Exit Sub
            dt = Dataset.Tables(0)
            If dt.Rows.Count < 1 Then Exit Sub

            For iLoop = 0 To dt.Rows.Count - 1
                strMultipleImageAction = ""
                strMultipleImage = Trim(dt.Rows(iLoop).Item("ProductPictureMultiple"))
                arrMultipleImage = Split(strMultipleImage, "|")

                iArrLength = Val(arrMultipleImage.Length)
                If iArrLength < 1 Then Continue For

                For iInnerLoop = 0 To iArrLength - 1
                    strMultipleImageAction &= IIf(Trim(strMultipleImageAction) <> "", "|", "") & "0"
                Next

                If Trim(strMultipleImageAction) = "" Then Continue For

                strQry = " UPDATE EDIImportFileDataSR0 SET ProductPictureMultipleAction = '" & strMultipleImageAction & "' " & _
                    " WHERE pRowID = '" & Trim(dt.Rows(iLoop).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    Continue For
                End If
            Next

        End Sub

        Protected Sub btnAutoProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnAutoProcess.ServerClick
            AutoProcess_SR()
        End Sub

        Private Sub AutoProcess_SR()
            Dim EDIFxn As New EDIUpdatePO(CommonFxn, strOptionID)
            If Not blnSR_Spiral Then Return
            EDIFxn.AutoProcessSRHdr_Spiral()
            dtDtl = FillData()
        End Sub

#End Region

#Region " Process File "
        Protected Sub btnProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick
            Dim strMapRowID As String

            strMapRowID = Trim(Request("hdImportRowID"))
            If Trim(strMapRowID) = "" Then
                ErrorCode2Msg("Please specify the file to Process!")
                Exit Sub
            End If

            ' -- Fetch File Details ----------------------------------------------
            ProcessFile(strMapRowID, strProfileID)
            ' --------------------------------------------------------------------

            ' -- Refresh Data ----------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------
        End Sub

        Private Sub ProcessFile(ByVal strMapRowID As String, ByVal strProfileID As String)
            If Trim(strMapRowID) = "" Then Return
            Dim strMsg As String

            ' -- Map File Data ---------------------------------------------------
            Dim EDIFxn As New EDIUpdatePO(CommonFxn, strOptionID)
            strMsg = EDIFxn.ProcessEDIFile(strMapRowID, strProfileID, Me.iWorkType)
            ErrorCode2Msg(strMsg)
            ' --------------------------------------------------------------------
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIFileLog,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EDIFILELOG', EDIFileLog, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- On Page Load -----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
