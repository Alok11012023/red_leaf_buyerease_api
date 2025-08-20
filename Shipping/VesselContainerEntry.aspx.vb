Namespace BuyerEaseBH

    Partial Class VesselContainerEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public Dataset As DataSet
        Public dtHdr, dtContCartonDtl As DataTable
        Public strOptionID, strpRowID, strVesselHdrID, strAuditLog, strRemoveStatus As String
        Public intMode, intDtFormat, intSaveSuccess, intSailedout As Integer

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

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strVesselHdrID = Trim(Request("HdrID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Trim(Request("hdRowID")) <> "" Then strpRowID = Trim(Request("hdRowID"))

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            Me.Title = "Container Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            ' ================= Load Header ==================================================================== 
            strQry = " Select ISNULL(VH.pRowID,'') as VesselRowID, ISNULL(VH.VesselDescr,'') as VesselDescr, " & _
                " ISNULL(VH.LRTeamID,'') as LRTeamID, ISNULL(shLR.UserName,'') as LR, " & _
                " ISNULL(VH.ShipViaID,'') as ShipViaID, ISNULL(GMShip.numVal1,0) as ShipMode, ISNULL(GMShip.MainDescr,0) as ShipModeDescr, " & _
                " ISNULL(VH.PortLoadingID,'') as PortLoadingID, ISNULL(GMLoad.MainDescr,'') as PortofLoading, " & _
                " ISNULL(VH.PortDischargeID,'') as PortDischargeID, ISNULL(GMDisc.MainDescr,'') as PortofDischarge, " & _
                " VH.ETD, VH.ETA, VH.ActETD, VH.ActETA, " & _
                " ISNULL(Con.pRowID,'') as pRowID, ISNULL(Con.ContainerNo,'') as ContainerNo, " & _
                " ISNULL(Con.ContainerTypeID,'') as ContainerTypeID, ISNULL(GMconType.MAinDescr,'') as ContTypeDecsr, " & _
                " ISNULL(GMconType.numVal1,0) as CBM, ISNULL(GMconType.numVal2,0) as Weight, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Con.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Con.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(umAdd.UserName,'') As recAddUserName " & _
                " From VesselHeader VH " & _
                " Left join VesselContainerDtl Con On Con.VesselHdrID = VH.pRowID And Con.pRowID = '" & strpRowID & "' " & _
                " Left join SubTeamHeader shLR On shLR.pRowID = VH.LRTeamID " & _
                " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = VH.ShipViaID " & _
                " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = VH.PortLoadingID " & _
                " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = VH.PortDischargeID " & _
                " Left join GenMst GMconType On GMconType.GenID = '325' And GMconType.pGenRowID = Con.ContainerTypeID " & _
                " Left outer join UserMaster um On um.pUserID = Con.recUser " & _
                " Left outer join UserMaster umAdd On umAdd.pUserID = Con.recAddUser " & _
                " Where VH.pRowID = '" & strVesselHdrID & "' "
            Dataset = CommonFxn.GetData(strQry)
            dtHdr = Dataset.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False

            If Trim(dtHdr.Rows(0).Item("pRowID")) = "" Then
                intMode = 1
            Else
                intMode = 0
                ''-- Audit Trail -----------------------------------------------------
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                    strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                End If
            End If
            ' ================================================================================================== 

            '--- Set Mode ------------------------------------------------------------
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            Else
                If Not IsDBNull(dtHdr.Rows(0).Item("ActETD")) Then
                    intMode = 0
                Else
                    intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
                End If
            End If
            '-------------------------------------------------------------------------
            btnUpdate.Visible = intMode > 0

            ' -- Load AWB, Invoice & Packing Details ------------------------------
            strQry = " Select ISNULL(AWBDtl.pRowID,'') as AWBRowID, ISNULL(AWBDtl.AWBNo,'') as AWBNo, AWBDtl.AWBDate, " & _
                " ISNULL(InvHdr.pRowID,'') as InvoiceRowID, ISNULL(InvHdr.InvNo,'') InvNo, InvHdr.InvDt,  ISNULL(InvHdr.BoxDimnUnit,'') BoxDimnUnit, " & _
                " ISNULL(InvPack.pRowID,'') as InvPackRowID, " & _
                " ISNULL(InvPack.CarDemLength,0) as Length, ISNULL(InvPack.CarDemWidth,0) as Width, ISNULL(InvPack.CarDemHeight,0) as Height, " & _
                " ISNULL(InvPack.NoOfCarton,0) as PackCarton, ISNULL(InvPack.PerCartonSeries,0) as CartonSeries, " & _
                " ISNULL(InvPack.CBMPerCarton,0) as CBMPerCarton, ISNULL(InvPack.GrossWtPerCarton,0) as GrossWtPerCarton, " & _
                " ISNULL(ContDtl.pRowID,'') as ContainerRowID, " & _
                " ISNULL(CartonDtl.pRowID,'') as pRowID, ISNULL(CartonDtl.NoOfCarton,0) as NoofCarton, " & _
                " ISNULL((Select SUM(NoOfCarton) from VesselContainerCartonsDtl " & _
                "       Where InvoicePackRowID = InvPack.pRowID " & _
                "       And VesselContainerRowID <> '" & strpRowID & "' ),0) as LoadedCarton " & _
                " From VesselHeader VHdr " & _
                " Inner Join VesselAWBDtl AWBDtl On AWBDtl.VesselHdrID = VHdr.pRowID " & _
                " Inner Join InvoiceHdr InvHdr On InvHdr.AWBNo = AWBDtl.pRowID " & _
                " Inner Join InvoicePack InvPack On InvPack.InvHdrID = InvHdr.pRowID " & _
                " " & IIf(intMode > 0, " Left ", " Inner") & " Join VesselContainerDtl ContDtl " & _
                "           On ContDtl.VesselHdrID = VHdr.pRowID And ContDtl.pRowID = '" & strpRowID & "' " & _
                " " & IIf(intMode > 0, " Left ", " Inner") & " Join VesselContainerCartonsDtl CartonDtl " & _
                "           On CartonDtl.VesselContainerRowID = ContDtl.pRowID And CartonDtl.InvoicePackRowID = InvPack.pRowID " & _
                " Where VHdr.pRowID='" & strVesselHdrID & "' " & _
                " And ISNULL(InvPack.NoOfCarton,0) <> ISNULL((Select SUM(NoOfCarton) " & _
                "                                       From VesselContainerCartonsDtl " & _
                "                                       Where InvoicePackRowID = InvPack.pRowID " & _
                "                                       And VesselContainerRowID <> '" & Trim(strpRowID) & "'),0) "

            If CommonFxn.User.ContactType = 1 Then      ' Customer
                strQry &= " And AWBDtl.CustomerID = '" & CommonFxn.User.ContactID & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
                strQry &= " And AWBDtl.VendorID = '" & CommonFxn.User.ContactID & "' "
            End If

            strQry &= " Order by AWBNo, InvNo, Length, Width, Height "

            Dataset = CommonFxn.GetData(strQry)
            dtContCartonDtl = Dataset.Tables(0)
            ' ---------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Fill AWB, Invoice, Pack And Carton Detail Grid "

        Public Sub FillCartonGrid()

            If Trim(dtHdr.Rows(0).Item("pRowID")) = "" Then Exit Sub

            ' == Put Table Title ======================================================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            Response.Write("<tr height='20'>")
            Response.Write("<td nowrap class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold SmallCaps' align='left' colspan='15'>")
            Response.Write("&nbsp;Carton Details&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            ' == Put Column Heading ===================================================================================
            ' Row 2
            Response.Write("<tr>")
            Response.Write("<td nowrap valign=middle align=center colspan='3' class='silver bold XXSmall BorderLeftSilver BorderTopWhite BorderRightWhite'>" & IIf(Val(dtHdr.Rows(0).Item("ShipMode")) = 0, "Airway Bill", "Bill of Lading") & "</td>")
            Response.Write("<td nowrap valign=middle align=center colspan='3' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Invoice</td>")
            Response.Write("<td nowrap valign=middle align=center colspan='6' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Cartons</td>")
            Response.Write("<td nowrap valign=middle align=center colspan='3' class='silver bold XXSmall BorderRightSilver BorderTopWhite'>This Container</td>")
            Response.Write("</tr>")

            ' Row 2
            Response.Write("<tr>")
            Response.Write("<td nowrap valign=middle align=center colspan='2' class='silver bold XXSmall BorderLeftSilver BorderRightWhite BorderTopWhite'>Number</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Date</td>")

            Response.Write("<td nowrap valign=middle align=center colspan='2' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Number</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Date</td>")

            Response.Write("<td nowrap valign=middle align=center colspan='2' class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Dimension<br />L x W x H</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>No. of<br />Cartons</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Cartons<br />Loaded</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>CBM</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>Gross<br />Weight</td>")

            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>No. of<br />Cartons</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderTopWhite'>CBM</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightSilver BorderTopWhite'>Gross<br />Weight</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            Dim j As Integer
            Dim strAWBRowID, strInvoiceRowID, strValue As String
            Dim blnAWB, blnInvoice As Boolean
            Dim dblNoOfCarton, dblCalCBM, dblCalWeight As Double

            strAWBRowID = "" : strInvoiceRowID = "" : dblNoOfCarton = 0 : dblCalCBM = 0 : dblCalWeight = 0
            For j = 0 To dtContCartonDtl.Rows.Count - 1
                blnAWB = dtContCartonDtl.Rows(j).Item("AWBRowID") = Trim(strAWBRowID)
                blnInvoice = dtContCartonDtl.Rows(j).Item("InvoiceRowID") = Trim(strInvoiceRowID)

                dblNoOfCarton += dtContCartonDtl.Rows(j).Item("NoofCarton")
                dblCalCBM += dtContCartonDtl.Rows(j).Item("CBMPerCarton") * dtContCartonDtl.Rows(j).Item("NoofCarton")
                dblCalWeight += dtContCartonDtl.Rows(j).Item("GrossWtPerCarton") * dtContCartonDtl.Rows(j).Item("NoofCarton")

                Response.Write("<tr>")

                ' --- AWB / BL Details -----------------------------------------------------
                ' AWB Checkbox
                Response.Write("<td width='1%' nowrap align='left' valign='top' class='BorderLeftSilver " & IIf(blnAWB, "", "BorderTop") & " questext2 XXSmall'>&nbsp;")
                If Not blnAWB Then
                    Response.Write("<input type=checkbox id=chkAWB name=chkAWB value='" & Trim(dtContCartonDtl.Rows(j).Item("AWBRowID")) & "' onclick='CheckAwbChildren(" & Chr(34) & Trim(dtContCartonDtl.Rows(j).Item("AWBRowID")) & Chr(34) & ", this.checked)' " & IIf(intMode > 0, "", " disabled ") & ">")
                End If
                Response.Write("&nbsp;</td>")

                ' AWB No.
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnAWB, "", "BorderTop") & " questext2 XXSmall'>")
                If Not blnAWB Then
                    Response.Write("<a class='questext' href='javascript:CallForm(" & Chr(34) & "AWBENT" & Chr(34) & "," & Chr(34) & Trim(dtContCartonDtl.Rows(j).Item("AWBRowID")) & Chr(34) & "," & Chr(34) & Trim(strVesselHdrID) & Chr(34) & ")'>")
                    Response.Write(Replace(Trim(dtContCartonDtl.Rows(j).Item("AWBNo")), "'", "&#39;"))
                End If
                Response.Write("</a>&nbsp;</td>")

                ' AWB Date
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnAWB, "", "BorderTop") & " questext2 XXSmall'>")
                If Not blnAWB Then
                    Response.Write("<a class='questext' href='javascript:CallForm(" & Chr(34) & "AWBENT" & Chr(34) & "," & Chr(34) & Trim(dtContCartonDtl.Rows(j).Item("AWBRowID")) & Chr(34) & "," & Chr(34) & Trim(strVesselHdrID) & Chr(34) & ")'>")
                    Response.Write(CommonFxn.DateCheck.DateToString(dtContCartonDtl.Rows(j).Item("AWBDate"), intDtFormat, True))
                End If
                Response.Write("</a>&nbsp;</td>")
                ' --------------------------------------------------------------------------


                'If dtContCartonDtl.Rows(j).Item("PackCarton") <> dtContCartonDtl.Rows(j).Item("LoadedCarton") Then
                ' --- Invoice Details ------------------------------------------------------
                ' Invoice Checkbox
                Response.Write("<td width='1%' nowrap align='left' valign='top' class='" & IIf(blnInvoice, "", "BorderTop") & " questext2 XXSmall'>&nbsp;")
                If Not blnInvoice Then
                    Response.Write("<input type=checkbox id=chkInvoice name=chkInvoice value='" & Trim(dtContCartonDtl.Rows(j).Item("AWBRowID")) & "|" & Trim(dtContCartonDtl.Rows(j).Item("InvoiceRowID")) & "' onclick='CheckInvChildren(" & Chr(34) & Trim(dtContCartonDtl.Rows(j).Item("InvoiceRowID")) & Chr(34) & ", this.checked, 2)' " & IIf(intMode > 0, "", " disabled ") & ">&nbsp;")
                End If
                Response.Write("</td>")

                ' Invoice No.
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnInvoice, "", "BorderTop") & " questext2 XXSmall'>")
                If Not blnInvoice Then
                    Response.Write("<a class='questext' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtContCartonDtl.Rows(j).Item("InvoiceRowID")) & Chr(34) & ")'>")
                    Response.Write(Replace(Trim(dtContCartonDtl.Rows(j).Item("InvNo")), "'", "&#39;"))
                End If
                Response.Write("</a>&nbsp;</td>")

                ' Invoice Date
                Response.Write("<td align='left' valign='top' class='BorderRight " & IIf(blnInvoice, "", "BorderTop") & " questext2 XXSmall'>")
                If Not blnInvoice Then
                    Response.Write("<a class='questext' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtContCartonDtl.Rows(j).Item("InvoiceRowID")) & Chr(34) & ")'>")
                    Response.Write(CommonFxn.DateCheck.DateToString(dtContCartonDtl.Rows(j).Item("InvDt"), intDtFormat, True))
                End If
                Response.Write("</a>&nbsp;</td>")
                ' --------------------------------------------------------------------------

                ' --- Carton Details -------------------------------------------------------
                ' Carton Checkbox
                Response.Write("<td width='1%' nowrap align='left' valign='top' class='BorderTop questext2 XXSmall'>&nbsp;")
                Response.Write("<input type='checkbox' name='chkCarton' id='chkCarton' value='" & Trim(dtContCartonDtl.Rows(j).Item("AWBRowID")) & "|" & Trim(dtContCartonDtl.Rows(j).Item("InvoiceRowID")) & "|" & Trim(dtContCartonDtl.Rows(j).Item("InvPackRowID")) & "' " & IIf(dtContCartonDtl.Rows(j).Item("NoofCarton") = 0, "", " checked ") & " " & IIf(intMode > 0, " onclick='LoadCartonBalance(" & Chr(34) & j & Chr(34) & ",2)' ", " disabled ") & "/>")
                Response.Write("<input type='hidden' name='hdCartonID' id='hdCartonID' value='" & Trim(dtContCartonDtl.Rows(j).Item("InvPackRowID")) & "'>")
                Response.Write("</td>")

                ' Carton Dimensions
                strValue = ""
                If dtContCartonDtl.Rows(j).Item("Length") > 0 Then strValue &= IIf(Trim(strValue) = "", "", " x ") & Format(dtContCartonDtl.Rows(j).Item("Length"), "0.##") & IIf(dtContCartonDtl.Rows(j).Item("BoxDimnUnit") = 1, Chr(34), "cm")
                If dtContCartonDtl.Rows(j).Item("Width") > 0 Then strValue &= IIf(Trim(strValue) = "", "", " x ") & Format(dtContCartonDtl.Rows(j).Item("Width"), "0.##") & IIf(dtContCartonDtl.Rows(j).Item("BoxDimnUnit") = 1, Chr(34), "cm")
                If dtContCartonDtl.Rows(j).Item("Height") > 0 Then strValue &= IIf(Trim(strValue) = "", "", " x ") & Format(dtContCartonDtl.Rows(j).Item("Height"), "0.##") & IIf(dtContCartonDtl.Rows(j).Item("BoxDimnUnit") = 1, Chr(34), "cm")
                If Trim(strValue) = "" Then strValue = "Consolidated"
                'strValue = Format(dtContCartonDtl.Rows(j).Item("Length"), "0.##") & IIf(dtContCartonDtl.Rows(j).Item("BoxDimnUnit") = 1, Chr(34), "cm") _
                '    & " x " & Format(dtContCartonDtl.Rows(j).Item("Width"), "0.##") & IIf(dtContCartonDtl.Rows(j).Item("BoxDimnUnit") = 1, Chr(34), "cm") _
                '    & " x " & Format(dtContCartonDtl.Rows(j).Item("Height"), "0.##") & IIf(dtContCartonDtl.Rows(j).Item("BoxDimnUnit") = 1, Chr(34), "cm")
                Response.Write("<td align='left' nowrap valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write(strValue)
                Response.Write("<input id='hdPackRowID' name='hdPackRowID' type='hidden' value='" & Trim(dtContCartonDtl.Rows(j).Item("InvPackRowID")) & "'>")
                Response.Write("<input id='hdpRowID' name='hdpRowID' type='hidden' value='" & Trim(dtContCartonDtl.Rows(j).Item("pRowID")) & "'>")
                Response.Write("&nbsp;</td>")

                ' No.of Cartons
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtPackCarton' name='txtPackCarton' value='" & Format(dtContCartonDtl.Rows(j).Item("PackCarton"), "0") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' Loaded Carton
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtLoadedCarton' name='txtLoadedCarton' value='" & Format(dtContCartonDtl.Rows(j).Item("LoadedCarton"), "0") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' CBM
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtCBMPerCarton' name='txtCBMPerCarton' value='" & Format(dtContCartonDtl.Rows(j).Item("CBMPerCarton"), "0.###") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' Gross Weight
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtGrossWtPerCarton' name='txtGrossWtPerCarton' value='" & Format(dtContCartonDtl.Rows(j).Item("GrossWtPerCarton"), "0.###") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")
                ' --------------------------------------------------------------------------

                ' --- This Container -------------------------------------------------------
                ' Loaded Carton
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtNoofCarton' name='txtNoofCarton' value='" & Format(dtContCartonDtl.Rows(j).Item("NoofCarton"), "0") & "' " & IIf(intMode > 0, "", " readonly ") & " maxlength = '8' class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' onblur='CalValues()'>")
                Response.Write("</td>")

                ' CBM
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtCalCBM' name='txtCalCBM' value='" & Format(dtContCartonDtl.Rows(j).Item("CBMPerCarton") * dtContCartonDtl.Rows(j).Item("NoofCarton"), "0.###") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")

                ' Gross Weight
                Response.Write("<td align='left' valign='top' class='BorderRightSilver BorderTop questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtCalWeight' name='txtCalWeight' value='" & Format(dtContCartonDtl.Rows(j).Item("GrossWtPerCarton") * dtContCartonDtl.Rows(j).Item("NoofCarton"), "0.###") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%;text-align:right' />")
                Response.Write("</td>")
                ' --------------------------------------------------------------------------
                'End If 'End Here By Ashish
                Response.Write("</tr>")

                strInvoiceRowID = Trim(dtContCartonDtl.Rows(j).Item("InvoiceRowID"))
                strAWBRowID = Trim(dtContCartonDtl.Rows(j).Item("AWBRowID"))
            Next

            ' -- Put Summary -----------------------------------------------------------
            Response.Write("<tr class='yellow'>")
            Response.Write("<td nowrap colspan='12' align='right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold XXSmall'>&nbsp;Summary&nbsp;</td>")

            ' Cartons
            Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtTotalNoofCarton' name='txtTotalNoofCarton' value='" & Format(dblNoOfCarton, "0") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;text-align:right' /'>")
            Response.Write("</td>")

            ' CBM
            strValue = IIf(dblCalCBM > dtHdr.Rows(0).Item("CBM"), "color:#ef5518;", "")
            Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtTotalCalCBM' name='txtTotalCalCBM' value='" & Format(dblCalCBM, "0.###") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;" & strValue & "text-align:right' /'>")
            Response.Write("</td>")

            ' Gross Weight
            strValue = IIf(dblCalWeight > dtHdr.Rows(0).Item("Weight"), "color:#ef5518;", "")
            Response.Write("<td align='left' valign='top' class='BorderRightSilver BorderTop questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtTotalCalWeight' name='txtTotalCalWeight' value='" & Format(dblCalWeight, "0.###") & "' readonly class='InputNoBorder yellow questext2 Bold XXSmall' style='width:100%;" & strValue & "text-align:right' /'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------

            ' -- Put Capacity ----------------------------------------------------------
            Response.Write("<tr class='silver'>")
            Response.Write("<td nowrap colspan='13' align='right' valign='top' class='BorderLeftSilver BorderRightWhite BorderTop questext2 Bold XXSmall'>&nbsp;Container Capacity&nbsp;</td>")
            ' CBM
            Response.Write("<td align='left' valign='top' class='BorderRightWhite BorderTop questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtCBM' name='txtCBM' value='" & Format(dtHdr.Rows(0).Item("CBM"), "0.###") & "' readonly class='InputNoBorder silver questext2 Bold XXSmall' style='width:100%;text-align:right' /'>")
            Response.Write("</td>")

            ' Gross Weight
            Response.Write("<td align='left' valign='top' class='BorderRightSilver BorderTop questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtWeight' name='txtWeight' value='" & Format(dtHdr.Rows(0).Item("Weight"), "0.###") & "' readonly class='InputNoBorder silver questext2 Bold XXSmall' style='width:100%;text-align:right' /'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------------------------
            Response.Write("<tr><td class='NinePX BorderTopSilver' colspan='15'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry As String
            Dim blnHdrDirty, blnCartonDtlDirty As Boolean

            ' -- Get Form Values to Datatables ------------------------
            blnHdrDirty = GetHeaderDetails()
            If Trim(strpRowID) <> "" Then
                blnCartonDtlDirty = GetCartonDetails()
            End If
            '----------------------------------------------------------

            '-- Server side Validations -------------------------------
            strQry = " Select pRowID from VesselContainerDtl " & _
                " Where ContainerNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ContainerNo")), "'", "''") & "' " & _
                " And VesselHdrID = '" & Trim(strVesselHdrID) & "' " & _
                " And pRowID <> '" & strpRowID & "' "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Container Number already in use for the vessel!")
                Exit Sub
            End If
            ' ----------------------------------------------------------

            ' -- Begin Trans -------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            '-- Save Header Information --------------------------------
            If blnHdrDirty Then
                If strpRowID = "" Then
                    strpRowID = CommonFxn.GenerateNewID("VesselContainerDtl")
                    If dtHdr.Rows(0).Item("ShipModeDescr").ToString().ToUpper = "AIR" Then
                        strQry = "Insert into VesselContainerDtl ( pRowID, LocID, " & _
                    " VesselHdrID, ContainerNo, ContainerTypeID, " & _
                    " recEnable, recDirty, recAddUser, recUser ) " & _
                    " Values ( '" & Trim(strpRowID) & "', " & _
                    " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strVesselHdrID) & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("ContainerNo")), "'", "''") & "', " & _
                    "null, " & _
                    " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"

                    Else
                        strQry = "Insert into VesselContainerDtl ( pRowID, LocID, " & _
                       " VesselHdrID, ContainerNo, ContainerTypeID, " & _
                       " recEnable, recDirty, recAddUser, recUser ) " & _
                       " Values ( '" & Trim(strpRowID) & "', " & _
                       " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                       " '" & Trim(strVesselHdrID) & "', " & _
                       " '" & Replace(Trim(dtHdr.Rows(0).Item("ContainerNo")), "'", "''") & "', " & _
                       " '" & Trim(dtHdr.Rows(0).Item("ContainerTypeID")) & "', " & _
                       " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                    End If
                   
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Container") < 0 Then
                        strpRowID = ""
                        ErrorCode2Msg("Could not insert the header record!")
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                Else
                    strQry = " Update VesselContainerDtl set " & _
                        " ContainerNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ContainerNo")), "'", "''") & "', " & _
                        " ContainerTypeID = '" & Trim(dtHdr.Rows(0).Item("ContainerTypeID")) & "', " & _
                        " recDt = getdate(), " & _
                        " recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Header ", "Container") < 0 Then
                        ErrorCode2Msg("Could not update the header record!")
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
            End If
            '-- End Header --------------------------------------------

            '-- Save Carton Detail Information ------------------------
            If blnCartonDtlDirty Then
                If Not SaveCartonDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            '-- End Carton Detail -------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) & Trim(strRemoveStatus) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode) _
                & IIf(Trim(str0ErrCode) <> "" And Trim(strRemoveStatus) <> "", " PLUS ", "") _
                & IIf(Trim(strRemoveStatus) <> "", "Some of the record(s) could not be removed", "")
        End Sub

#Region " Get Header "
        Private Function GetHeaderDetails() As Boolean
            Dim blnDirty As Boolean
            ' -- Get Header Information ----------------------------------
            blnDirty = GetOneValuesToOneField("ContainerNo", Trim(Request("txtContanier")), blnDirty)
            blnDirty = GetOneValuesToOneField("ContTypeDecsr", Trim(Request("txtContType")), blnDirty)
            blnDirty = GetOneValuesToOneField("ContainerTypeID", Trim(Request("hdContID")), blnDirty)
            Return blnDirty
            ' --------------------------------------------------------------------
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
                If dtHdr.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
#End Region

#Region " Get & Save Container Details Header "
        Private Function SaveCartonDetails() As Boolean
            Dim i As Integer
            Dim strQry, strNewID As String
            For i = 0 To dtContCartonDtl.Rows.Count - 1
                If Trim(dtContCartonDtl.Rows(i).Item("pRowID")) = "" Then 'Insert
                    If Val(dtContCartonDtl.Rows(i).Item("NoofCarton")) > 0 Then 'Insert or Update
                        strNewID = CommonFxn.GenerateNewID("VesselContainerCartonsDtl")
                        strQry = "Insert Into VesselContainerCartonsDtl ( pRowID, LocID, " & _
                            " VesselContainerRowID, InvoicePackRowID, NoOfCarton, " & _
                            " recEnable, recDirty, recAddUser, recUser) " & _
                            " values ( '" & strNewID & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " '" & Trim(dtContCartonDtl.Rows(i).Item("InvPackRowID")) & "', " & _
                            " " & Val(dtContCartonDtl.Rows(i).Item("NoofCarton")) & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry, strNewID, "Insertion", "VesselContainerCartonsDtl") < 0 Then
                            ErrorCode2Msg("Could not insert the Detail record(s)!")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtContCartonDtl.Rows(i).Item("NoofCarton")) > 0 Then 'Insert or Update
                        strQry = "Update VesselContainerCartonsDtl set " & _
                            " NoOfCarton = " & Val(dtContCartonDtl.Rows(i).Item("NoofCarton")) & ", " & _
                            " recDirty = 1, recDt = getdate(), " & _
                            " recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtContCartonDtl.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry, dtContCartonDtl.Rows(i).Item("pRowID"), "Updation", "VesselContainerCartonsDtl") < 0 Then
                            ErrorCode2Msg("Could not Update the Detail record(s)!")
                            Return False
                        End If
                    Else
                        strQry = "Delete VesselContainerCartonsDtl " & _
                            " Where pRowID='" & Trim(dtContCartonDtl.Rows(i).Item("pRowID")) & "'"
                        If CommonFxn.ExecuteQuery(strQry, dtContCartonDtl.Rows(i).Item("pRowID"), "Deletion of VesselContainerCartonsDtl", "Vessel") < 0 Then
                            ErrorCode2Msg("Could not Delete the Detail record(s)!")
                            Return False
                        End If

                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetCartonDetails() As Boolean
            Dim drDetail() As DataRow
            Dim arr(), arrRow() As String
            Dim intCounter As Integer

            If Trim(Request("hdCartonDtl")) = "" Then Return False
            arrRow = Split(Request("hdCartonDtl"), "|~!")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 3 Then ReDim Preserve arr(2)
                drDetail = dtContCartonDtl.Select("InvPackRowID='" & Trim(arr(1)) & "' ")

                If drDetail.Length > 0 Then
                    If drDetail(0).Item("NoofCarton") <> Val(arr(2)) Then
                        drDetail(0).Item("NoofCarton") = Val(arr(2))
                        GetCartonDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#End Region

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VESSELCONTAINERENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

    End Class

End Namespace
