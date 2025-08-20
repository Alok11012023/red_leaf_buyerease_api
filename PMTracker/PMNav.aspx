<%@ Page Language="VB" AutoEventWireup="false" CodeFile="PMNav.aspx.vb" Inherits="BuyerEaseBH.PMNav" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Window" TagPrefix="cw1" %>

<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml" >
<head id="hdrPMNav" runat ="server"  >
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
    <link  id="cssLink" runat="server" rel="stylesheet" type="text/css" />
    <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
<body onload="pload()" style="margin-bottom :0; margin-left :0; margin-right :0; margin-top :0">
<div runat ="server">
<script type="text/javascript" language="javascript">
       
        function Home()
			{
				parent.location="<%=CommonFxn.GMainPage%>";
			}
        
        function checkAll()
		    {
			    var I ;		
			    if(document.Form1.chkSelect == null) return;
			    if (document.Form1.chkSelect.length == undefined)
					    document.Form1.chkSelect.checked = document.Form1.chkAll.checked;
			    else					
				    for (I=0;I<document.Form1.chkSelect.length;I++)
					    document.Form1.chkSelect(I).checked = document.Form1.chkAll.checked;
		    }
		
		function ShowCriteria(jType)
		    {
			    //Adv Search
			    window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/SelectionCriteria.aspx?OptionID=<%=strOptionID%>&ParamInfo="+jType+"&setDefValue=&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=");
		    }
		
		function ShowTracker(jRptType)
		    {
		        window.open("../PMTracker/PMTrackerList.aspx?ParamInfo="+jRptType+"&OptionID=<%=strOptionID%>&CommunityID=&setDefValue=&SetText=&SearchID=&SearchText=&MoreCriteria=&NavSearch="+document.Form1.txtSearch.value+"&EntryMode=1");
		        //parent.location="../PMTracker/PMTrackerList.aspx?ParamInfo="+jRptType+"&OptionID=<%=strOptionID%>&CommunityID=&setDefValue=&SetText=&SearchID=&SearchText=&MoreCriteria=&NavSearch="+document.Form1.txtSearch.value+"&EntryMode=1";
		    }    
        function CallForm(jRowID)
	        {
	            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PMTracker/PMEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jRowID+"");
	            //parent.location="<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/PMTracker/PMEntry.aspx?OptionId=<%=strOptionID%>&Mode=&pRowID="+jRowID+"";
            }
  	
		function AddPM(jMode,pRowID)
			{
			    window.open("PMEntry.aspx?OptionID=<%=strOptionID%>&intmode="+jMode+"&pRowID="+pRowID+"");
			    //parent.location="PMEntry.aspx?OptionID=<%=strOptionID%>&intmode="+jMode+"&pRowID="+pRowID+"";
			}
		
		function pload()
		    {
             InitJS('PMNav', null, '<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>');
		        <%
                    If Trim(strRemoveStatus) <> "" Then
                        Response.Write(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                    End If
                %>
		    }	
		    
		//Lalit     24-May-2008     Addition
		function OpenComment(jGenID,jRowID, jType, jType2)
			{
			    switch (jGenID) {
			        case 'COM':
                            window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Comment/CommentNav.aspx?OptionID=<%=strOptionID%>&ContextID="+jRowID+"&ContextType="+jType+"&ContextString="+jType2+"&Mode=2&ParentID=0","_blank","toolbar=no, status=yes, scrollbars, width=700, height=450");                            
            				break;
            		}
			}
		//--------------------------------------------------
		
    </script>
</div>
    <form id="Form1" method='post' runat='server'>
      <asp:ScriptManager ID = "smCategory" runat="server"></asp:ScriptManager>

        <%
            Dim blnAdd, blnDelete As Boolean
            blnAdd = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "001")
            blnDelete = CommonFxn.Getoption(trim(Mid(strOptionID,1,6))& "021")
        %>
        <table cellspacing="0" cellpadding="0" width="100%" border="0">
            <tr class='GroupHead ' style="height:24px">
                <td colspan='4' style="font-size:small">&nbsp;Product Development Group - Tracker</td>
            </tr>
            <tr style="height:24">
                <td noWrap align='left' style="font-size:small; width :30%">&nbsp;
                    Search
                    <input id="txtSearch" class="InputText" type="text" style="width: 80px;height: 18px;Font-Size:small " name="txtSearch" runat="server" />
                    <input id="btnSearchGo" class="InputButtonBorder " style="width: 24px;height: 20px;" type="button" value="Go" name="btnSearchGo" runat="server" />
                    <input id="ButtMore" class="InputButtonBorder " style="width: 80px;height: 20px;" type="button" value="Adv Search" name="ButtMore" onclick="javascript:ShowCriteria('PM001')" />
                </td >
                 <td noWrap align='left' style='font-size:small'>&nbsp;
					    <%if cboPage.Items.Count > 1 then %>
						    &nbsp;&nbsp;&nbsp;&nbsp;Page No.&nbsp;
						    <asp:dropdownlist id="cboPage" runat="server" Height="22" Width="200px" Font-Size="X-Small"></asp:dropdownlist>
						    <input id="btnPageGo" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="Go" name="btnPageGo" runat="server" />
						    <input id="btnPageBack" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value="<" name="btnPageBack" runat="server" />
						    <input id="btnPageNext" class="InputButtonBorder XXSmall" style="width: 24px;height: 20px" type="button" value=">" name="btnPageNext" runat="server" />
						<%end if%>
				</td>
                
                <td noWrap align="left" style=" width :70%">
                    &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
                    <%
                    If blnAdd Then
                        Response.Write("<input id='btnPM' class='InputButtonBorder' style='width:50px; height:22' onclick='AddPM(1," & Chr(34) & Chr(34) & ")' type='button' value='Add' name='btnPM'>")
                    End If
                    %>	
                    &nbsp;
                    <input id="btnTracker" class="InputButtonBorder " style="width: 70px;height: 20px;" type="button" value="Tracker" name="btnTracker" onclick="javascript:ShowTracker('PM001')" />
                </td>
                
            </tr>
        </table>
            <%
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            
            ' ---------------- Heading -----------------------------------------------------------------
            
            
            'Lalit      26-May-2008     Declaration of column for comemnts
            Response.Write("<td nowrap align='center' valign='top' class='silver BorderLeftSilver BorderTopSilver Bold BorderLeftWhite'>")
            Response.Write("Comments")
            Response.Write("</td>")
            '-------------------------------------------------------------
            
            Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:15%' valign='middle' class='silver BorderLeftSilver BorderTopSilver Bold BorderLeftWhite'>")
            Response.Write("Customer")
            Response.Write("</td>")
            
            Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:15%' valign='middle' class='silver BorderLeftSilver BorderTopSilver Bold BorderLeftWhite'>")
            Response.Write("Buyer")
            Response.Write("</td>")
                        
            Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:10%' valign='middle' class='silver BorderLeftSilver BorderTopSilver Bold BorderLeftWhite'>")
            Response.Write("Project")
            Response.Write("</td>")
            
            Response.Write("<td align='center' style='Font-Size:X-Small; width:5%' valign='middle' class='silver BorderLeftSilver BorderTopSilver Bold  BorderLeftWhite'>")
            Response.Write("Target<br/>Date")
            Response.Write("</td>")
            
            Response.Write("<td align='center' style='Font-Size:X-Small; width:20%' valign='middle' class='silver BorderLeftSilver BorderTopSilver Bold  BorderLeftWhite'>")
            Response.Write("Project<br/>Lead")
            Response.Write("</td>")
            
            Response.Write("<td align='center' style='Font-Size:X-Small; width:30%' valign='middle' class='silver BorderLeftSilver BorderTopSilver Bold  BorderLeftWhite '>")
            Response.Write("Vendor<br/>Participating")
            Response.Write("</td>")
            
            Response.Write("<td align='center' style='Font-Size:X-Small; width:5%' valign='middle' class='silver BorderLeftSilver BorderTopSilver Bold  BorderLeftWhite BorderRightWhite'>")
            Response.Write("Select")
            if blnDelete And dtDtl.Rows.Count > 1 then
                Response.Write("<br /><input type=checkbox id=chkAll name=chkAll " & iif(intMode<>0,"","readonly") & " value='1' onclick='checkAll()'>")
            End if
            Response.Write("</td>")
            
            '------------------Column Value-------------------------------------'
            Dim strAnchorPMEntry as String 
            
             'Lalit      16-May-2008     Declaration of variables used by comemnt coulumn
		     Dim strValue, strValue1, strValue2 as String
		     Dim intAllCommentCount , intUnreadCommentCount as Integer
		     '--------------------------------
            
            If dtDtl.Rows.Count > 0 then
                For j = 0 To dtDtl.Rows.Count - 1
                    strAnchorPMEntry="javascript:CallForm("& Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ")"
                    Response.Write("<tr height='24'>")
                    
                    'Lalit      26-May-2008     Addition of Comemnt Feild
			        'Comment
			        Response.Write("<td nowrap align='center' valign='top' class='BorderLeft BorderBottom'>&nbsp;")
                    strValue = "javascript:OpenComment(" & Chr(34) & "COM" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "91" & chr(34) & "," & chr(34) & Replace(Trim(dtDtl.Rows(j).Item("ProjectDescr")), "'", "&#39;") & Chr(34) & ")"
                    intAllCommentCount = 0 : intUnreadCommentCount = 0
                    strValue1 = POFxn.GetCommentIcon("91", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                    strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                        Response.Write("&nbsp;<img style='CURSOR: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                    Response.Write("&nbsp;</td>")    
			        '----------------------------------------------------
			        			        
                    
                    'Customer
                    Response.Write("<td align='left' valign='middle' class='BorderLeft BorderRight BorderTop'>")
                    Response.Write("<a class='questions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtDtl.Rows(j).Item("Customer")),"'","&#39") & "</a>")
                    Response.Write("&nbsp;</td>")
                    
                    'Buyer
                    Response.Write("<td align='left' valign='middle' class='BorderRight BorderTop '>")
                    Response.Write("<a class='questions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtDtl.Rows(j).Item("BuyerContact")),"'","&#39") & "</a>")
                    Response.Write("&nbsp;</td>")
                    
                    'Project 
                    Response.Write("<td align='left' valign='middle' class='BorderRight BorderTop '>")
                    Response.Write("<a class='questions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtDtl.Rows(j).Item("ProjectDescr")),"'","&#39") & "</a>")
                    Response.Write("</td>")
               
                    'Targate Date
                    Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop'>")
                    Response.Write("<a class='questions ' href='" & strAnchorPMEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TargetDate"), intDtFormat) & "</a>")
                    Response.Write("&nbsp;</td>")
                    
                    'Project lead
                    Response.Write("<td align='left' valign='middle' class='BorderRight BorderTop'>")
                    Response.Write("<a class='questions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtDtl.Rows(j).Item("ProjectLead")),"'","&#39") & "<br/>" & Replace(Trim(dtDtl.Rows(j).Item("Team")),"'","&#39") & "</a>")
                    Response.Write("&nbsp;</td>")
                    
                    'Vendor Participating
                    Response.Write("<td align='left' valign='middle' class='BorderRight  BorderTop'>")
                    Response.Write("<a class='questions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtDtl.Rows(j).Item("VendorParticipating")),"'","&#39") & "</a>")
                    Response.Write("&nbsp;</td>")
                    
                    'Select ChkBox
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop'>")
                    if blnDelete then
                        Response.Write("<input type=checkbox id=chkSelect name=chkSelect " & iif(intMode<>0,"","readonly") & " value='" & Trim(dtDtl.Rows(j).item("pRowID")) & "|" & Trim(dtDtl.Rows(j).item("ProjectDescr")) & "'>")
                    Else
                        Response.Write("&nbsp;")
                    End if
                    Response.Write("</td>")
                    Response.Write("</tr>")
                next
              '----------------------------------------------------------------------------------'
              'Lalit      26-May-2008     Incrase in colspane by 1 because of comment feild added
               ''Response.Write("<tr><td class='FourPX BorderTop' colspan='7'>&nbsp;</td></tr>")
               Response.Write("<tr><td class='FourPX BorderTop' colspan='8'>&nbsp;</td></tr>")
              '-------------------------------------------------------------------
                Response.Write("</table>")
            End if   
                '---------------------------------------------------------------------------------'
            %>
            
            <table cellspacing="0" cellpadding="0" width="100%" border="0">
                
                <tr>
                    <td colspan='6'>&nbsp;</td>
                    <td align="right"  >
                    <%if blnDelete And dtDtl.Rows.Count > 0 Then %>
                        <input id='btnDelete' class='InputButtonBorder XXSmall' style='width: 50px;height: 20px' type="button" value='Delete' name='btnDelete' runat='server' />                    
                    <%End if %>
                        &nbsp;&nbsp;&nbsp;
                    </td>
                </tr>
            </table>
           

		   <!-- --------------C1 Window--------------------------------------------------- -->
            <cw1:C1Window ID="c1WinControl" runat="server" StartPosition="Manual" AllowMove="True" OnEscPressedClose="True">
                <CaptionButtons>
                    <CollapseExpandButton Visible="False"></CollapseExpandButton>
                    <CloseButton Visible="True"></CloseButton>
                    <Icon Visible="False"></Icon>
                    <MaximizeButton Visible="False"></MaximizeButton>
                    <MinimizeButton Visible="False"></MinimizeButton>
                    <PinButton Visible="False"></PinButton>
                    <ReloadButton Visible="False"></ReloadButton>
                </CaptionButtons>
            </cw1:C1Window>
            <!-- -------------------------------------------------------------------------- -->

    </form>
</body>
</html>
