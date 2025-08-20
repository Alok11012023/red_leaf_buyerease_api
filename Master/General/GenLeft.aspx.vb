Namespace BuyerEaseBH

    Partial Class GenLeft
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public GenTable As DataTable
        Public strGenTypeID, strOptionID, strGenID, strMainID, strpRowID, strGenTypeDescr As String
        Public intPosition, intOpenMode As Integer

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
            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Request("OpenMode")

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            strQry = "Select Gen.IsPrivilege, Gen.GenLevel, Gen.GenID, gd.GenTypeDescr, Gen.GenDescr, Gen.SubDescr, Gen.MainID " & _
                " from GenDefExploded Gen " & _
                " Inner join GenDef gd on  gd.GenID = Gen.GenID " & _
                " Inner join UserRight Ur on  Ur.ExtraParam = Gen.GenID+'|' " & _
                "           And Ur.OptionID= '" & strOptionID & "' and Ur.UserID= '" & CommonFxn.User.ID & "'" & _
                " where Gen.GenTypeID = '" & strGenTypeID & "' " & _
                "	        And " & IIf(CommonFxn.User.ContactType = 2, "Gen.IsPrivilege in (2,3)", IIf(CommonFxn.User.ContactType = 1, "Gen.IsPrivilege in (1,3)", "1=1")) & " " & _
                " order by gd.genid, gd.GenTypeDescr, Gen.GenDescr, Gen.GenID, Gen.MainID, Gen.SubDescr "
            Dataset = CommonFxn.GetData(strQry)
            GenTable = Dataset.Tables(0)

            If GenTable.Rows.Count < 1 Then Response.Redirect(CommonFxn.GErrorPage)

            strGenTypeDescr = Dataset.Tables(0).Rows(0).Item("GenTypeDescr")
            strGenID = IIf(Request("GenID") Is Nothing, GenTable.Rows(0).Item("GenID"), Request("GenID"))

            drGenLevel = GenTable.Select("GenID = '" & strGenID & "'")
            intGenLevel = drGenLevel(0).Item("GenLevel")

            If intGenLevel = 3 Then
                strMainID = IIf(Request("MainID") Is Nothing, Trim(GenTable.Rows(0).Item("MainID")), Request("MainID"))
            ElseIf intGenLevel = 1 Then
                strMainID = ""
            Else
                strGenID = ""
            End If

            strpRowID = IIf(Request("pRowID") Is Nothing, "", Request("pRowID"))
            Me.Title = "User Right"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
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
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('GenLeft', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
