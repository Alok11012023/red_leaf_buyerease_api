Namespace BuyerEaseBH

    Partial Class FormConfigShuffle
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public dtFormContent, dtFormConfig As DataTable
        Public strOptionID, sC1Win, sPostActionButton, strFormID, strContentPref, strFormDs As String
        Public intMode As Integer

#Region " Page Load "
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(FormConfigShuffle))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strFormID = Trim(Request("FormID"))
            strContentPref = Trim(Request("ContentID"))
            sPostActionButton = Trim(Request("PostActionButton"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            ' --- Load Form Contents ----------------------------------------------------
            dtFormContent = FrontObject.GetFormConfig(strFormID, _
                "sys.IsApplicable > 0" & IIf(Trim(strContentPref) <> "", " And ContentID like '" & Trim(strContentPref) & "%'", ""))
            If dtFormContent.Rows.Count > 0 Then strFormDs = Trim(dtFormContent.Rows(0).Item("FormDs"))

            If Not IsNothing(dtFormContent) Then If dtFormContent.Rows.Count > 1 Then intMode = 2
            '----------------------------------------------------------------------------

            Me.Title = strFormDs
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("FormConfigShuffle")
            BuildClientSideScript()
        End Sub
#End Region

#Region " Display And Reset "
        Public Sub DisplayContents()
            Response.Write("<table cellpadding='2' cellspacing='0' border='0' align='center' width='100%'>")

            ' --- Form Caption ---------------------------------------
            Response.Write("<tr class='GroupHead' style='height:22'>")
            Response.Write("<td colspan='2'>&nbsp;Configure&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right'>")
            Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:jsC1Window_Hide(" & Chr(34) & Trim(sC1Win) & Chr(34) & ")' tabindex='94' />&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' --- Form Data ------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='2' align='left' valign='top' class='BorderLeftSilver BorderBottomSilver questext2'>")
            Response.Write("<table name='FormConfigShuffle_Table' id='FormConfigShuffle_Table' width='100%' font='Arial' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            If intMode > 0 Then
                Response.Write("<td width='1%' nowrap align='right' class='BorderRightSilver BorderBottomSilver'>")
                Response.Write("<span class='NinePX'><br /></span>")
                Response.Write("<input type='button' disabled id='btnFormConfigShuffle_Shuffle_Top' name='btnFormConfigShuffle_Shuffle_Top' onclick='FormConfigShuffle_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='width:60px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnFormConfigShuffle_Shuffle_Up' name='btnFormConfigShuffle_Shuffle_Up' onclick='FormConfigShuffle_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='width:60px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnFormConfigShuffle_Shuffle_Dn' name='btnFormConfigShuffle_Shuffle_Dn' onclick='FormConfigShuffle_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:60px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnFormConfigShuffle_Shuffle_Last' name='btnFormConfigShuffle_Shuffle_Last' onclick='FormConfigShuffle_ShuffleRow(100)' value='Last' class='InputButtonBorder XXSmall' style='width:60px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("<input type='button' disabled id='btnFormConfigShuffle_Shuffle_MoveTo' name='btnFormConfigShuffle_Shuffle_MoveTo' onclick='FormConfigShuffle_ShuffleRow(0)' value='Move To' class='InputButtonBorder XXSmall' style='width:60px' />")
                Response.Write("<span class='FourPX'><br /><br /></span>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            ' --------------------------------------------------------

            ' --- Save Option ----------------------------------------
            If intMode > 0 Then
                Response.Write("<tr>")
                Response.Write("<td colspan='2' align='left' valign='top' class=''>")
                Response.Write("<input type='button' name='btnReset' id='btnReset' value='Load Defaults' class='InputButtonBorder XXSmall' style='WIDTH: 120px; HEIGHT: 20px' onclick='FormConfigShuffle_ResetConfig()' />")
                Response.Write("&nbsp;</td>")
                Response.Write("<td width='1%' nowrap align='right'>")
                Response.Write("<input type='button' name='btnSave' id='btnSave' value='Update' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' onclick='FormConfigShuffle_Save()' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' --------------------------------------------------------

            Response.Write("</table>")
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ResetFormContent(ByVal str0FormID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.ResetFormConfig(str0FormID, "ContentID like 'CS%'")
            Return ""
        End Function
#End Region

#Region " Save "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormContent(ByVal str0FormID As String, ByVal strSaveString As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            Dim intSvLoop As Integer
            Dim strQry, arrSaveString(), arrSaveVal() As String
            Dim dsSFC As DataSet

            If Trim(strSaveString) = "" Then Return ""
            arrSaveString = Split(strSaveString, "|")

            If Not CommonFxn.User.LoggedIn Then Return "Session Expired"

            For intSvLoop = 0 To arrSaveString.Length - 1
                arrSaveVal = Split(arrSaveString(intSvLoop), "~")
                If arrSaveVal.Length > 2 Then
                    strQry = "Select ContentID From userFormConfig " & _
                        " Where FormID = '" & Trim(Replace(str0FormID, "'", "''")) & "' " & _
                        "       And ContentID = '" & Trim(Replace(arrSaveVal(1), "'", "''")) & "' " & _
                        "       And pUserID = '" & Trim(CommonFxn.User.ID) & "' "
                    dsSFC = CommonFxn.GetData(strQry)

                    If dsSFC.Tables(0).Rows.Count < 1 Then  ' Insert
                        strQry = "insert Into userFormConfig (pUserID, FormID, ContentID, ShowNoShow, SeqNo) " & _
                            " Values ('" & Trim(CommonFxn.User.ID) & "', " & _
                            " '" & Trim(Replace(str0FormID, "'", "''")) & "', " & _
                            " '" & Trim(Replace(arrSaveVal(1), "'", "''")) & "', " & _
                            " " & Val(arrSaveVal(2)) & ", " & Val(arrSaveVal(0)) & ") "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Error"
                    Else                                    ' Update
                        strQry = "Update userFormConfig set " & _
                            " ShowNoShow = " & Val(arrSaveVal(2)) & ", " & _
                            " SeqNo = " & Val(arrSaveVal(0)) & " " & _
                            " Where FormID = '" & Trim(Replace(str0FormID, "'", "''")) & "' " & _
                            "           And ContentID = '" & Trim(Replace(arrSaveVal(1), "'", "''")) & "' " & _
                            "           And pUserID = '" & Trim(CommonFxn.User.ID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Error"
                    End If
                End If
            Next
            Return ""
        End Function
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_FormConfigShuffle() As String
            Dim intLoopCount As Integer
            Dim strSomeScript, strContentDs, strShowNoShow, strContentID As String


            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("FormConfigShuffleJS", "Scripts/FormConfigShuffle.js")
            strSomeScript &= "FormConfigShuffle_setVars(2, " & CommonFxn.User.ScreenType & ",'" & strFormID & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data -------------------------------------------
            For intLoopCount = 0 To dtFormContent.Rows.Count - 1
                strContentDs = Replace(Trim(dtFormContent.Rows(intLoopCount).Item("ContentDs")), "'", "&#39;")
                strShowNoShow = Format(dtFormContent.Rows(intLoopCount).Item("ShowNoShow"), "0")
                strContentID = Replace(Trim(dtFormContent.Rows(intLoopCount).Item("ContentID")), "'", "&#39;")

                strSomeScript &= "FormConfigShuffle_addItem('" & strContentDs & "', '" & strShowNoShow & "', '" & strContentID & "');" & vbNewLine
            Next
            ' --------------------------------------------------------            

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "FormConfigShuffle_SetIndex(FormConfigShuffle_Heading_Rows);" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('FORMCONFIGSHUFFLE', FormConfigShuffle, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '--- Form Configuration Shuffle --------------------------------------
            sbScript.Append(BuildClientSideScript_FormConfigShuffle())
            '---------------------------------------------------------------------

            '---------- Post Action ---------------------------------------------
            sbScript.Append("function PostAction() {" & vbNewLine)
            If Trim(sPostActionButton) <> "" Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("       SetParentWindowAttributeByID('" & sPostActionButton & "','','click','');" & vbNewLine)
                Else
                    sbScript.Append("       SetParentAttributeByID('" & sPostActionButton & "','','click','');" & vbNewLine)
                End If
            End If
            sbScript.Append("   jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '------------------------------------------------------------------

            '----------Page Load-----------------------------------------------
            sbScript.Append(" function jsContentPageLoad(){ " & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '600~400'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & FrontObject.FixJSText(Trim(strFormDs)) & "...'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(600, 400, true); " & vbNewLine)
                End If
            End If
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace

