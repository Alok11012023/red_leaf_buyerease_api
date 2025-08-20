Namespace BuyerEaseBH

    Partial Class GenLeftN
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public GenTable As DataTable
        Public strGenTypeID, strOptionID, strGenID, strMainID, strpRowID, strGenTypeDescr As String
        Public intPosition, intOpenMode As Integer
        Public IsMRPEnable As Boolean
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
            Dim Dataset As New DataSet()

            Dim strQry As String
            Dim intGenLevel As Integer
            Dim drGenLevel() As DataRow

            CommonFxn = Session("CommonFxn")
            strGenTypeID = Request("GenTypeID")

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Request("OpenMode")

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            strQry = "Select Gen.IsPrivilege, Gen.GenLevel, Gen.GenID, gd.GenTypeDescr, Gen.GenDescr, Gen.SubDescr, Gen.MainID " & _
                " from GenDefExploded Gen " & _
                " Inner join GenDef gd on  gd.GenID = Gen.GenID  "

            '----- Rules & Policy by MRP Applicable if IsMRPEnabled = false then Supplier, processor, jobworker not show in AssociateNav Dropdownlist--------'
            IsMRPEnable = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~46")) > 0 '----- Added by vivek singh --- on 26-jun-2015-- For GMAX

            '----- Added by vivek singh --- on 26-jun-2015-- For GMAX
            If IsMRPEnable = False Then
                strQry = strQry & "And mainid not in ('16','17','18') "
            End If
            '----- End by vivek singh
            strQry = strQry & " Inner join UserRight Ur on  Ur.ExtraParam = Gen.GenID+'|' " & _
                "           And Ur.OptionID= '" & strOptionID & "' and Ur.UserID= '" & CommonFxn.User.ID & "'" & _
                " where Gen.GenTypeID = '" & strGenTypeID & "' and  gd.genid not in ('585','586','590','591') " & _
                "	        And " & IIf(CommonFxn.User.ContactType = 2, "Gen.IsPrivilege in (2,3)", IIf(CommonFxn.User.ContactType = 1, "Gen.IsPrivilege in (1,3)", "1=1")) & " " & _
                " order by Gen.GenDescr, gd.genid, Gen.SubDescr, Gen.MainID "
            Dataset = CommonFxn.GetData(strQry)
            GenTable = Dataset.Tables(0)

            If GenTable.Rows.Count < 1 Then Response.Redirect(CommonFxn.GErrorPage)

            strGenTypeDescr = Dataset.Tables(0).Rows(0).Item("GenTypeDescr")
            strGenID = IIf(Request("GenID") Is Nothing, GenTable.Rows(0).Item("GenID"), Request("GenID"))

            drGenLevel = GenTable.Select("GenID = '" & strGenID & "'")
            intGenLevel = drGenLevel(0).Item("GenLevel")

            If intGenLevel = 3 Then
                strMainID = IIf(IsNothing(Request("MainID")), Trim(GenTable.Rows(0).Item("MainID")), Trim(Request("MainID")))
            ElseIf intGenLevel = 1 Then
                strMainID = ""
            Else
                strGenID = ""
            End If

            strpRowID = IIf(Request("pRowID") Is Nothing, "", Request("pRowID"))
            Me.Title = "GenLeft"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender

            BuildClientSideScript()
        End Sub
        Public Sub DisplayGenDefTree()
            Dim intLoop As Integer
            Dim strGenID, strMainID As String
            Dim blnExpand As Boolean

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            intLoop = 0
            While intLoop < GenTable.Rows.Count
                strGenID = Trim(GenTable.Rows(intLoop).Item("GenID"))
                strMainID = Trim(GenTable.Rows(intLoop).Item("MainID"))
                ' ---- Put a Node -------------------------------------
                Response.Write("<tr>")
                Response.Write("<td width='1%' align='right' valign='middle'>")
                Response.Write("&nbsp;<img style='cursor: pointer; " & IIf(Trim(strMainID) = "", "visibility: hidden", "") & "' " & _
                        " onclick='ShowTree(" & Chr(34) & strGenID & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImg" & strGenID & "' id='exImg" & strGenID & "' />")
                Response.Write("</td>")
                Response.Write("<td width='99%' nowrap align='left' valign='middle'>")
                If Trim(strMainID) <> "" Then
                    Response.Write("&nbsp;<a id='anc" & strGenID & "' name='anc" & strGenID & "' " _
                        & " href='javascript:ShowTree(" & Chr(34) & strGenID & Chr(34) & ")' " _
                        & " class='questions Bold'>")
                Else
                    Response.Write("&nbsp;<a id='anc" & strGenID & "' name='anc" & strGenID & "' " _
                        & " href='javascript:LoadRight(" & Chr(34) & strGenID & Chr(34) & ", " _
                               & " " & Chr(34) & "" & Chr(34) & ", " _
                               & " " & Chr(34) & "" & Chr(34) & ", " _
                               & " " & intLoop & ", " & GenTable.Rows(intLoop).Item("IsPrivilege") & ")' " _
                        & " class='questions'>")
                End If
                Response.Write(Trim(GenTable.Rows(intLoop).Item("GenDescr")) & "</a>")
                Response.Write("</td>")
                Response.Write("</tr>")
                ' -----------------------------------------------------

                ' ---- Start Subtree ----------------------------------
                If Trim(strMainID) <> "" Then
                    Response.Write("<tr name='ex" & strGenID & "' id='ex" & strGenID & "' " _
                        & " style='display: " & IIf(blnExpand, "", "none") & ";'>")
                    Response.Write("<td width='1%' align='right' valign='middle'>&nbsp;</td>")
                    Response.Write("<td width='99%' align='left' valign='middle'>")
                    Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                End If
                ' -----------------------------------------------------

                Do While intLoop < GenTable.Rows.Count
                    If strGenID <> Trim(GenTable.Rows(intLoop).Item("GenID")) Then Exit Do
                    strMainID = Trim(GenTable.Rows(intLoop).Item("MainID"))

                    ' ---- Put a Node -------------------------------------
                    If Trim(strMainID) <> "" Then
                        Response.Write("<tr>")
                        Response.Write("<td width='1%' nowrap align='right' valign='middle'>&nbsp;&nbsp;&nbsp;</td>")
                        Response.Write("<td width='99%' nowrap align='left' valign='middle'>")
                        Response.Write("&nbsp;<a id='anc" & strGenID & "' name='anc" & strGenID & "' " _
                                & " href='javascript:LoadRight(" & Chr(34) & strGenID & Chr(34) & ", " _
                                       & " " & Chr(34) & strMainID & Chr(34) & ", " _
                                       & " " & Chr(34) & "" & Chr(34) & ", " _
                                       & " " & intLoop & ", " & GenTable.Rows(intLoop).Item("IsPrivilege") & ")' " _
                                & " class='questions'>")
                        Response.Write(Trim(GenTable.Rows(intLoop).Item("SubDescr")) & "</a>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                    End If
                    ' -----------------------------------------------------
                    intLoop += 1
                Loop

                ' ---- Close Subtree ----------------------------------
                If Trim(strMainID) <> "" Then
                    Response.Write("</td></tr>")
                    Response.Write("</table>")
                End If
                ' -----------------------------------------------------
            End While
            Response.Write("</table>")

            'drNode = dtOption.Select("Trim(OptionID1)+Trim(OptionID3)+Trim(OptionID2) = '" & strOptionID & "'")
            'drChild = dtOption.Select("Trim(ParentID1)+Trim(ParentID3)+Trim(ParentID2) = '" & strOptionID & "'")
            'IsSelected = drNode(0).Item("Selected")
            'If IsSelected < 1 Then
            '    IsSelected = dtOption.Select("Trim(ParentID1)+Trim(ParentID3)+Trim(ParentID2) = '" & strOptionID & "' And Selected > 0").Length
            'End If
            'blnExpand = True

            '' ===== Put a Node ==========================================================
            'Response.Write("<tr>")
            'Response.Write("<td width='1%' align='right' valign='middle'>")
            'If drChild.Length > 0 Then
            '    Response.Write("<img style='cursor: pointer' alt='' " & _
            '        " onclick='ShowTree(trL" & intLevelID & strOptionID & ", imgL" & intLevelID & strOptionID & ")' " & _
            '        " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
            '        " name='imgL" & intLevelID & strOptionID & "' id='imgL" & intLevelID & strOptionID & "' />")
            'Else : Response.Write("&nbsp;")
            'End If
            'Response.Write("</td>")
            'Response.Write("<td width='1%' align='right' valign='middle'>")
            'Response.Write("<input type='checkbox' name='chkL" & intLevelID & strOptionID & "' id='chkL" & intLevelID & strOptionID & "'" & _
            '    " value='" & strOptionID & "' " & _
            '    " " & IIf(drNode(0).Item("Selected") > 0, "checked", "") & " />")
            'Response.Write("</td>")

            'Response.Write("<td colspan='5' align='left' valign='middle'>")
            'Response.Write("<a class='questext " & IIf(intLevelID < 2, "Bold", "") & "' href='javascript:ShowTree(trL" & intLevelID & strOptionID & ", imgL" & intLevelID & strOptionID & ")'>" & _
            '    "" & Trim(drNode(0).Item("OptionName")) & "</a>")
            'Response.Write("<input type='hidden' id='hdOptionID' name='hdOptionID' value='" & strOptionID & "' />")
            'Response.Write("</td>")
            'Response.Write("</tr>")
            '' ===========================================================================

            'If drChild.Length < 1 Or intLevelID > 0 Then Exit Sub

            '' ===== Put Subtree =========================================================
            'Response.Write("<tr id='trL" & intLevelID & strOptionID & "' name='trL" & intLevelID & strOptionID & "' style='display: " & IIf(blnExpand, "", "none") & "'>")
            'Response.Write("<td width='2%' colspan='2' align='right' valign='top'>&nbsp;</td>")
            'Response.Write("<td colspan='5'><table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            'For intLoop = 0 To drChild.Length - 1
            '    DisplayFeatureTree(Trim(drChild(intLoop).Item("OptionID1")) & Trim(drChild(intLoop).Item("OptionID3")) & Trim(drChild(intLoop).Item("OptionID2")), intLevelID + 1)
            'Next
            'Response.Write("</table></td></tr>")

        End Sub
        Public Sub Filltree()
            Dim key, pkey, xstring, lastadded As String
            Dim intloop As Integer
            Dim strparam As String
            lastadded = "." : key = "" : xstring = ""

            Response.Write("foldersTree=gFld('" & IIf(Trim(strGenTypeDescr) = "", "General Definitions", strGenTypeDescr) & "', '');" & vbNewLine)
            Response.Write("foldersTree.treeID='GenDefs';" & vbNewLine)

            'strparam = Chr(34) & "GenRight.aspx?GenID=" & GenTable.Rows(intloop).Item("GenID") & "&MainID=" & GenTable.Rows(intloop).Item("MainID") & "&pRowID=''&GenTypeID=" & strGenTypeID & "&OptionID=" & strOptionID & Chr(34)
            For intloop = 0 To GenTable.Rows.Count - 1
                If lastadded <> GenTable.Rows(intloop).Item("GenLevel") & "X" & GenTable.Rows(intloop).Item("GenID") Then
                    key = GenTable.Rows(intloop).Item("GenLevel") & "X" & GenTable.Rows(intloop).Item("GenID")
                    pkey = ""
                    strparam = Chr(34) & "javascript:LoadRight(\\\'" & GenTable.Rows(intloop).Item("GenID") & "\\\',\\\'\\\',\\\'\\\'," & intloop & ", " & GenTable.Rows(intloop).Item("IsPrivilege") & ")" & Chr(34)
                    If GenTable.Rows(intloop).Item("GenLevel") = 3 Then
                        Response.Write("aj" & key & "=insFld(" & IIf(xstring = "aj" & pkey Or pkey = "R" Or pkey = "", "foldersTree", "aj" & pkey) & ", gFld('" & GenTable.Rows(intloop).Item("GenDescr") & "','' )," & 1 & ",'" & key & "');" & Chr(13))
                    Else
                        Response.Write("insDoc(" & IIf(xstring = "aj" & pkey Or pkey = "R" Or pkey = "", "foldersTree", "aj" & pkey) & ", gLnk('S','" & GenTable.Rows(intloop).Item("GenDescr") & "<input type=button style=width:0px;height:0px name=Gen" & GenTable.Rows(intloop).Item("GenID") & ">'," & strparam & " ));" & Chr(13))
                    End If
                    lastadded = key
                End If
            Next
            For intloop = 0 To GenTable.Rows.Count - 1
                If Trim(GenTable.Rows(intloop).Item("MainID")) <> "" Then
                    pkey = GenTable.Rows(intloop).Item("GenLevel") & "X" & GenTable.Rows(intloop).Item("GenID")
                    key = Trim(GenTable.Rows(intloop).Item("GenLevel") & "X" & GenTable.Rows(intloop).Item("GenID") & "X" & GenTable.Rows(intloop).Item("MainID"))
                    strparam = Chr(34) & "javascript:LoadRight(\\\'" & GenTable.Rows(intloop).Item("GenID") & "\\\',\\\'" & Trim(GenTable.Rows(intloop).Item("MainID")) & "\\\',\\\'\\\'," & intloop & ", " & GenTable.Rows(intloop).Item("IsPrivilege") & ")" & Chr(34)
                    If GenTable.Rows(intloop).Item("GenLevel") = 3 Then
                        Response.Write("insDoc(" & IIf(xstring = "aj" & pkey Or pkey = "R" Or pkey = "", "foldersTree", "aj" & pkey) & ", gLnk('S','" & Replace(GenTable.Rows(intloop).Item("SubDescr"), "'", "&#39;") & "<input type=button style=width:0px;height:0px name=Gen" & GenTable.Rows(intloop).Item("GenID") & "_" & GenTable.Rows(intloop).Item("MainID") & ">'," & strparam & " ));" & Chr(13))
                    End If
                End If
            Next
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
            sbScript.Append(" InitJS('GenLeftN', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
