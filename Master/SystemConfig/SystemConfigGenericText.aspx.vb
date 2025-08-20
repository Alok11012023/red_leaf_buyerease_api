Namespace BuyerEaseBH

    Partial Class SystemConfigGenericText
        Inherits System.Web.UI.Page
#Region " Class level variables "
        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public dtGenericText As DataTable
        Public dsQuery As DataSet

        Public strOptionID, strConfigID, strConfigMainID, strConfigDescr, strCompanyID, strAuditLog, strPLoadFx, strInfo, sC1Win, strPosition, sTitle As String
        Public intDtFormat, intMode, intAction, intSaveSuccess, intErrorCode As Int16
        Public blnItemDirty, blnCanSave As Boolean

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
            strConfigID = Trim(Request("ConfigID"))
            strConfigMainID = Trim(Request("ConfigMainID"))
            intMode = Val(Request("Mode"))
            strInfo = Trim(Request("Info"))
            sC1Win = Trim(Request("__gsC1Win"))
            strPosition = FrontObject.FixURL(Trim(Request("Position")))


            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strConfigID), 2, 0)

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Trim(strCompanyID) = "" Then strCompanyID = FrontObject.RetrieveInfo("CompanyMaster", "1=1", "ISNULL(MIN(pRowID),'')")

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)

            sTitle = "Generic Text"
            Me.Title = sTitle

            ErrorCode2Msg()
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQuery As String

            strQuery = ""

            strQuery &= "   SELECT " & _
                "   sysGT.pRowID, ISNULL(sysGT.SectionID,'') As SubID, " & _
                "   ISNULL(sysGT.SeqNo,0) As SeqNo, ISNULL(sysGT.chrVal1,'') As TextValue, " & _
                "   0 as recDirty, 1 as IsSelected " & _
                "   " & _
                "   FROM userDataGenericText66 sysGT " & _
                "   WHERE sysGT.DocumentID ='" & Trim(strConfigMainID) & "'" & _
                "   ORDER BY sysGT.SectionID, sysGT.SeqNo "

            dsQuery = CommonFxn.GetData(strQuery)
            If IsNothing(dsQuery) OrElse dsQuery.Tables.Count < 1 Then Return False
            dtGenericText = dsQuery.Tables(0)

            Return True
        End Function
#End Region

#Region " Load Table "
        Public Sub DisplayTable()
            ' -- Column Heading -------------------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='GroupHead' height='22px'>")
            Response.Write("<td noWrap width='90%' colspan='2' align='left' valign='center' class='Bold'>&nbsp;Generic Text (" & Trim(strInfo) & ")</td>")
            Response.Write("<td noWrap width='5%' colspan='1' align='right' valign='center' class='Bold'>")
            If intMode > 0 Then Response.Write("<input type='button' id='btnSaveJS' name='btnSaveJS' value='Update' onclick='javascript:callSubmit()' class='InputTopButton' style='width: 60px; height: 20px' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='5%' colspan='1' align='right' valign='center' class='Bold'>")
            Response.Write("&nbsp;<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='width: 60px; height: 20px'  onclick=javascript:jsC1Window_Hide('" & sC1Win & "') />")
            Response.Write("</td>")
            Response.Write("</tr>")

            'Response.Write("<tr><td noWrap colspan='4' class='FourPX'>&nbsp;</td></tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='3' align='right' valign='middle' height'22px' class='silver'>")
            Response.Write("&nbsp;<a href='javascript:SystemConfigGenericText_AddComments()' class='AncHomePage'>Add</a>&nbsp;&nbsp;&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' rowspan='2' nowrap valign='top' align='center' bgColor='white'>")
            If intMode > 0 Then
                Response.Write("<input type='button' disabled id='btnSystemConfigGenericText_Shuffle_Top' name='btnSystemConfigGenericText_Shuffle_Top' onclick='SystemConfigGenericText_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='width:40px'>")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnSystemConfigGenericText_Shuffle_Up' name='btnSystemConfigGenericText_Shuffle_Up' onclick='SystemConfigGenericText_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='width:40px'>")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnSystemConfigGenericText_Shuffle_Dn' name='btnSystemConfigGenericText_Shuffle_Dn' onclick='SystemConfigGenericText_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:40px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnSystemConfigGenericText_Shuffle_Last' name='btnSystemConfigGenericText_Shuffle_Last' onclick='SystemConfigGenericText_ShuffleRow(100)' value='Bottom' class='InputButtonBorder XXSmall' style='width:40px' />")
                Response.Write("<span class='NinePX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnSystemConfigGenericText_Shuffle_MoveTo' name='btnSystemConfigGenericText_Shuffle_MoveTo' onclick='SystemConfigGenericText_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='width:60px' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td noWrap width='100%' colspan='3' align='center' valign='center'>")
            Response.Write("<table id='SystemConfigGenericText_Table' name='SystemConfigGenericText_Table' cellspacing='0' cellpadding='2' width='100%' border='0'></table>")
            Response.Write("</td>")
            
            Response.Write("</tr>")
            Response.Write("</table>")

            ' -------------------------------------------------------------------------------------

        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnItemDirty = GetGenericText()
            ' -------------------------------------------------------------------------
            ' -- Save Data ------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                blnCanSave = False
                Exit Sub
            End If

            If blnItemDirty Then
                If Not SaveGenericText() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Generic Text Details!")
                    blnCanSave = False
                    Exit Sub
                End If
            End If

            ' ------------------------------Save Item Details  ------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            LoadDataTables()
        End Sub

        Private Function GetGenericText() As Boolean
            Dim arrItemDtl(), arrOneItemDtl() As String
            Dim dr(), drnew As DataRow
            Dim i As Integer

            If Trim(Request("hdSystemConfigGenericText_Save")) = "" Then Return False
            arrItemDtl = Split(Trim(Request("hdSystemConfigGenericText_Save")), "|~!")
            If IsNothing(arrItemDtl) Then Return False

            For i = 0 To arrItemDtl.Length - 1
                If arrItemDtl(i) = "" Then Continue For
                arrOneItemDtl = Split(arrItemDtl(i), "!~|")
                If arrOneItemDtl.Length < 4 Then ReDim Preserve arrOneItemDtl(3)

                dr = dtGenericText.Select("pRowID='" & Trim(arrOneItemDtl(0)) & "'")
                If dr.Length > 0 Then
                    dr(0)("pRowID") = Trim(arrOneItemDtl(0))
                    dr(0)("SubID") = Trim(arrOneItemDtl(1))
                    dr(0)("TextValue") = Trim(arrOneItemDtl(2))
                    dr(0)("SeqNo") = i
                    dr(0)("recDirty") = 1
                    dr(0)("IsSelected") = IIf(Trim(arrOneItemDtl(2)) = "" OrElse Val(arrOneItemDtl(3)) = 0, 0, 1)
                    dtGenericText.AcceptChanges()
                    GetGenericText = True
                Else
                    drnew = dtGenericText.NewRow()
                    drnew("pRowID") = ""
                    drnew("SubID") = arrOneItemDtl(1)
                    drnew("TextValue") = arrOneItemDtl(2)
                    drnew("SeqNo") = i
                    drnew("recDirty") = 1
                    drnew("IsSelected") = IIf(Trim(arrOneItemDtl(2)) = "" OrElse Val(arrOneItemDtl(3)) = 0, 0, 1)
                    dtGenericText.Rows.Add(drnew)
                    dtGenericText.AcceptChanges()
                    GetGenericText = True
                End If
            Next
            Return GetGenericText
        End Function

        Private Function SaveGenericText() As Boolean
            Dim strpNewRowID, strQuery As String
            Dim intLoop As Integer
            Dim blnSrRate, bNew As Boolean

            strpNewRowID = "" : strQuery = ""
            blnSrRate = False : bNew = False

            For intLoop = 0 To dtGenericText.Rows.Count - 1
                If Trim(dtGenericText.Rows(intLoop).Item("pRowID")) = "" Then
                    If Val(dtGenericText.Rows(intLoop).Item("IsSelected")) > 0 Then
                        strpNewRowID = CommonFxn.GenerateNewID("userDataGenericText66")
                        strQuery = " INSERT INTO  userDataGenericText66 " & _
                        "   (pRowID, LocID, DocumentID, SectionID, SeqNo, chrVal1, recAddDt, recAddUser, recUser)" & _
                        "   VALUES" & _
                        "   ('" & Trim(strpNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & Trim(strConfigMainID) & "', " & _
                        "   '" & Trim(dtGenericText.Rows(intLoop).Item("SubID")) & "'," & _
                        "   " & Val(dtGenericText.Rows(intLoop).Item("SeqNo")) & "," & _
                        "   '" & Replace(Trim(dtGenericText.Rows(intLoop).Item("TextValue")), "'", "''") & "'," & _
                        "   getDate(),'" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQuery) < 0 Then Return False
                    End If
                Else
                    If Val(dtGenericText.Rows(intLoop).Item("IsSelected")) > 0 Then
                        strQuery = " UPDATE userDataGenericText66 " & _
                       "   SET " & _
                       "   SectionID = '" & Trim(dtGenericText.Rows(intLoop).Item("SubID")) & "'," & _
                       "   SeqNo = " & Val(dtGenericText.Rows(intLoop).Item("SeqNo")) & "," & _
                       "   chrVal1 = '" & Replace(Trim(dtGenericText.Rows(intLoop).Item("TextValue")), "'", "''") & "'," & _
                       "   recDt = getDate(), recUser = '" & CommonFxn.User.ID & "'" & _
                       "   WHERE pRowID = '" & Trim(dtGenericText.Rows(intLoop).Item("pRowID")) & "'"
                        If CommonFxn.ExecuteQuery(strQuery) < 0 Then Return False
                    Else
                        strQuery = " Delete userDataGenericText66 " & _
                            " Where pRowID = '" & Trim(dtGenericText.Rows(intLoop).Item("pRowID")) & "'"
                        If CommonFxn.ExecuteQuery(strQuery) < 0 Then Return False
                    End If
                End If
            Next

            Return True
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region "Client Side Code"
        Protected Function BuildClientSideScript_SystemConfigGenericText() As String
            Dim iLoop As Integer
            Dim strSomeScript, strComboValue As String

            strSomeScript = "" : strComboValue = ""

            strComboValue = FrontObject.GetDataTableToString("SELECT ISNULL(SubID,'') As ID, ISNULL(SubDescr,'') As Descr  " & _
                                                             "FROM SysData22 " & _
                                                             "WHERE GenID = '66' AND MainID = '" & Trim(strConfigMainID) & "' " & _
                                                             "ORDER BY numVal1 ")

            '' ---------- Initialize Grid ------------------------------------------------------------------
            strSomeScript &= "SystemConfigGenericText_setVars(" & intMode & ",'" & strComboValue & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtGenericText.Rows.Count - 1
                strSomeScript &= "SystemConfigGenericText_addItem('" & Trim(dtGenericText.Rows(iLoop).Item("pRowID")) & "'," & _
                    "'" & Trim(dtGenericText.Rows(iLoop).Item("SubID")) & "'," & _
                    "" & Val(dtGenericText.Rows(iLoop).Item("SeqNo")) & "," & _
                    "'" & Replace(Replace(Replace(Trim(dtGenericText.Rows(iLoop).Item("TextValue")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "'," & _
                    "" & Val(dtGenericText.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
            Next
            ' Replace(Replace(Replace(Trim(dtGenericText.Rows(iLoop).Item("TextValue")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n")
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add a Default Row ----------------------------------------------------------------
            If dtGenericText.Rows.Count < 1 Then strSomeScript &= "SystemConfigGenericText_AddComments();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "SystemConfigGenericText_SetIndex(SystemConfigGenericText_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SystemConfigGenericText,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("GenericTextJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/SystemConfig/Scripts/SystemConfigGenericText.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            'sbScript.Append("InitJS('SYSTEMCONFIGGENERICTEXT', SystemConfigGenericText, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------


            ' ---- System Config Generic Text --------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("GenericTextJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/SystemConfig/Scripts/SystemConfigGenericText.js")
            sbScript.Append(BuildClientSideScript_SystemConfigGenericText())
            ' ----------------------------------------------------------------------

            ' ---- On Page Load -----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)

            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '1000~400'); " & vbNewLine)
                    If (Trim(strPosition) <> "") Then : sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'position', '" & Trim(strPosition) & "'); " & vbNewLine)
                    Else : sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    End If
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & sTitle & "'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(1000, 400, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            ''========================= Save ========================================
            '' ---- Call Submit -----------------------------------------------------
            sbScript.Append("function callSubmit() {" & vbNewLine)
            sbScript.Append("   if(!SystemConfigGenericText_SaveGenericText()) return;" & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   GetObjectByID('btnUpdate').click();" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------
            ''=======================================================================



            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace
