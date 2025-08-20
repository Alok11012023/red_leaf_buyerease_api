<%@ Page Language="vb" AutoEventWireup="false" Inherits="BuyerEaseBH.PMGroupSeqEntry" CodeFile="PMGroupSeqEntry.aspx.vb" %>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">

<html xmlns="http://www.w3.org/1999/xhtml">
<head id="hdrPMGroupSeqEntry" runat="server">
     <link id="Link1" runat="server" rel="shortcut icon" href="~/favicon.ico" type="image/x-icon" />
    <link id="Link2" runat="server" rel="icon" href="~/favicon.ico" type="image/ico" />
        <link id="cssLink" runat="server" rel="stylesheet" type="text/css"/>
        <meta http-equiv="X-UA-Compatible" content="IE=9" />
</head>
	<body onload="pLoad()" style="margin:0">
    <div runat="server">
    <script type="text/javascript" language="javascript">
 
        function Close()
            {
	            window.close();
            }
        
        //---Form Submit --------------------------------------------------------    
        function callSubmit()
            {
                if(!SaveGroupActivity()) return false;       
                return true;          
            }
        //-----------------------------------------------------------------------        
        
        //-----HTC Related Fxns--------------------------------------------------        
            function LoadGroupActivity()
                {
                    <%
                        Dim p As Integer
    	                Dim strActivityRowID, strActivityRowDescr as string

    	                '' -- Put Column Headings ------------------------
    	                strActivityRowDescr = "S No." _
					        & "|Group Activity"
					    response.write("tblGrpAct.heading = '" & strActivityRowDescr & "';" & vbnewline) 
    	                '' -----------------------------------------------

    	                '' -- Put Row Details ----------------------------
    				        for p = 0 to dtGroupActivity.Rows.count-1
				            strActivityRowID = Iif(Trim(dtGroupActivity.rows(p).item("pRowID"))="", "New " & p, Trim(dtGroupActivity.rows(p).item("pRowID")))
				            strActivityRowDescr = "'" & dtGroupActivity.rows(p).item("SeqNo") _
				                & "|" & Replace(dtGroupActivity.rows(p).item("GroupActivity"),"'", "&#39;") & "'"
						    Response.Write("tblGrpAct.addItem(" & strActivityRowDescr & ", '" & strActivityRowID & "', " & intMode & ");" & vbnewline)
				            next
    	                '' -----------------------------------------------
				    %>
				    if(tblGrpAct.records > 0) tblGrpAct.listIndex=1;
                }
            
            function SetBtn()
			    {
				    if(document.Form1.btnUp != null)
					    document.Form1.btnUp.disabled = (tblGrpAct.records < 1 || tblGrpAct.listIndex < 2);

				    if(document.Form1.btnDn != null)
					    document.Form1.btnDn.disabled = (tblGrpAct.records < 1 || tblGrpAct.listIndex < 1 || tblGrpAct.listIndex >= tblGrpAct.records);

				    if(document.Form1.btnTop != null)
					    document.Form1.btnTop.disabled = (tblGrpAct.records < 1 || tblGrpAct.listIndex < 2);

				    if(document.Form1.btnBottom != null)
					    document.Form1.btnBottom.disabled = (tblGrpAct.records < 1 || tblGrpAct.listIndex < 1 || tblGrpAct.listIndex >= tblGrpAct.records);

			    }	
	        function MoveUp()
			    {
				    var xyz;
				    var ii;
				    var curIdx;
				    var idtemp;
				    var Idx;
				    Idx=parseInt(tblGrpAct.listIndex);
				    curIdx= Idx-1;

				    if(Idx>-1 && Idx<=parseInt(tblGrpAct.records))
				    {
					    xyz=tblGrpAct.item(Idx);
    				    idtemp=tblGrpAct.itemData(Idx);

					    tblGrpAct.editItem(tblGrpAct.item((Idx-1)),tblGrpAct.itemData((Idx-1)),Idx);
					    tblGrpAct.editItem(xyz,idtemp,curIdx);
					    tblGrpAct.listIndex=curIdx;
				    }
			    }
    		     			
		    function MoveDown()
			    {
				    var xyz;
				    var ii;
				    var curIdx;
				    var idtemp;
				    var Idx;
				    Idx=parseInt(tblGrpAct.listIndex);
				    curIdx= Idx+1;
				    if(curIdx>parseInt(tblGrpAct.records)) return;

				    if(Idx>-1 && curIdx<=parseInt(tblGrpAct.records))
				    {
					    xyz=tblGrpAct.item(Idx);
    				    idtemp=tblGrpAct.itemData(Idx);

					    tblGrpAct.editItem(tblGrpAct.item((Idx+1)),tblGrpAct.itemData((Idx+1)),Idx );
					    tblGrpAct.editItem(xyz,idtemp,curIdx);
					    tblGrpAct.listIndex=curIdx;
				    }
			    }	

             function MakeTop()
	                {
	                    var ii;
				        for(ii=parseInt(tblGrpAct.listIndex);ii>1;ii--) MoveTop();
	                }   			
            function MoveTop()
			        {
				        var xyz;
				        var ii;
				        var curIdx;
				        var idtemp;
				        var Idx;
				        Idx=parseInt(tblGrpAct.listIndex);
				        curIdx= Idx-1;
				        idtemp=tblGrpAct.itemData(Idx);
				        if(Idx>-1 && Idx<=parseInt(tblGrpAct.records))
				        {
					        xyz=tblGrpAct.item(Idx);
					        tblGrpAct.editItem(tblGrpAct.item((Idx-1)),tblGrpAct.itemData((Idx-1)),Idx );
					        tblGrpAct.editItem(xyz,idtemp,curIdx);
					        tblGrpAct.listIndex=curIdx;
				        }
			        }  			
	        function MakeBottom()
	            {
	                var ii;
				    for(ii=parseInt(tblGrpAct.records);ii>1;ii--) MoveBottom();
	            } 			
		    function MoveBottom()
			    {
				    var xyz;
				    var ii;
				    var curIdx;
				    var idtemp;
				    var Idx;
				    Idx=parseInt(tblGrpAct.listIndex);
				    curIdx= Idx+1;
				    if(curIdx>parseInt(tblGrpAct.records)) return;

				    if(Idx>-1 && curIdx<=parseInt(tblGrpAct.records))
				    {
					    xyz=tblGrpAct.item(Idx);
    				    idtemp=tblGrpAct.itemData(Idx);

					    tblGrpAct.editItem(tblGrpAct.item((Idx+1)),tblGrpAct.itemData((Idx+1)),Idx );
					    tblGrpAct.editItem(xyz,idtemp,curIdx);
					    tblGrpAct.listIndex=curIdx;
				    }
			    }	
		    function SaveGroupActivity()
		        {
			        var i, str = '';

			        if (document.Form1.txtActivity == null) return true;
			        if (document.Form1.txtActivity.length == null)
			                {
					                str = str + ((str=='') ? "" : "|~!") + 
						                1 +'|'+ tblGrpAct.itemData(1) + '|' +
						                document.Form1.txtActivity.value + '|' +
						                document.Form1.txtRowID.value + '|' +
						                document.Form1.hdSeqNo.value ;
			                }
			            else
			                {
				                for(i=1;i<=tblGrpAct.records;i++)
					                {
						                str=str + ((str=='') ? "" : "|~!") + 
							                i +'|'+ tblGrpAct.itemData(i) + '|' +
							                document.Form1.txtActivity[i-1].value + '|' +
							                document.Form1.txtRowID[i-1].value + '|' +
							                document.Form1.hdSeqNo[i-1].value;
					                }
			                }
                        //alert(str);
		  	            document.Form1.hdSaveActivity.value=str;
			           return true;     
		        }	    	    
        //-----------------------------------------------------------------------        
                
        //---pLoad --------------------------------------------------------------        
        function pLoad()
		    {
		        if(<%=Iif(blnRefresh,1,0)%>==1 && window.opener != null) 
		            {
		                if(window.opener.document.Form1 != null && window.opener.document.Form1.btnSubmit != null)
							{
								window.opener.document.Form1.btnSubmit.click();
								window.close();
							}	
					}
	
                <%
	                If Not Page.IsPostBack Then
        	            Response.Write("   jsSetWindowPosition(700, screen.availHeight - 100, true);" & vbNewLine)
	                End If
                %>
			}
		//-----------------------------------------------------------------------        	
        </script>
    </div>
		<form id='Form1' method='post' runat='server'>
	    <!--============== PM Header =================================================-->
			<table cellpadding='2' cellspacing='0' width='100%' border='0'>
				<tr class='GroupHead' style="height:22">
					<td nowrap align='left' colspan='3'>
					    <a id='Top' class='GroupHead'>&nbsp;
					    <%=iif(Trim(dtHdr.Rows(0).Item("TeamID"))="","Product Development Group",Trim(dtHdr.Rows(0).Item("Team"))) %>
					    </a>
					</td>
					<td noWrap align="right">
						<input type="button" id="btnbck" name="btnbck" value="Exit" class="InputTopButton" style="WIDTH: 60px; HEIGHT: 20px" onclick="javascript:Close()"/>&nbsp;
					</td>
				</tr>

				<tr style="height:26">
					    		    
					    <td align="right" colspan="4" nowrap class="BorderRight BorderBottom">&nbsp;
						    <input type="submit" name="btnSubmit" id="btnSubmit" value="Update" runat="server" class="InputButtonBorder XXSmall" style="WIDTH: 60px; HEIGHT: 20px" tabindex='72'/>
					    </td>
			    </tr>
			    <%If lblErrorMsg.Visible Then%>
			        <tr>
			            <td align="left" colspan="4" valign="top" class="BorderLeft BorderBottom BorderRight">
			                <asp:label id="lblErrorMsg" Runat="server" Font-Bold="True" Font-Size="XX-Small" ForeColor="Red"></asp:label>&nbsp;
			            </td>
			        </tr>
			    <%End if %>
		    </table>
		
		    <table cellspacing="0" cellpadding="0" width="100%" border="0">
	            <tr style="height:24">
   	                <td nowrap colspan="6" align="left" valign="middle" class='BorderTopSilver BorderLeftSilver BorderRightSilver silver'>&nbsp;
   	                     <a id ="GrpAct" class="Questions Bold SmallCaps" href="#Top">Group Activity(s)</a>
   	                </td>
   	                <td class='BorderLeft BorderTop BorderRightSilver '>&nbsp;</td>
	            </tr>
			    <tr>
			        <td colspan="6" valign="top" class="BorderLeftSilver BorderRightSilver BorderBottomSilver silver">
			            <table class="MultiListBox" name="tblGrpAct" ID="tblGrpAct" onload="LoadGroupActivity()" onRowChange="SetBtn()" WIDTH="100%" font="Arial" cellpadding="2" cellspacing="0" border="1" bordercolor="silver">
			            </table>
			        </td>
			        <td width="1%" nowrap valign='middle' align="center" class="BorderLeft BorderRightSilver BorderBottom" colspan="1">
				        <%If intMode > 0 Then%>
				        <span class="FourPX"><br />&nbsp;</span>
				        <input type="button" disabled id="btnTop" name="btnTop" onclick='MakeTop()' value='Top'  class='InputButtonBorder XXSmall' style='width:48px'/>
				        <span class="FourPX">&nbsp;<br /><br /></span>
				        <input type="button" disabled id="btnUp" name="btnUp" onclick='MoveUp()' value='Up'  class='InputButtonBorder XXSmall' style='width:48px' />
				        <span class="FourPX"><br /><br /></span>
				        <input type="button" disabled id="btnDn" name="btnDn" onclick='MoveDown()' value='Down' class='InputButtonBorder XXSmall' style='width:48px' />
				        <span class="FourPX"><br /><br /></span>
				        <input type="button" disabled id="btnBottom" name="btnBottom" onclick='MakeBottom()' value='Bottom' class='InputButtonBorder XXSmall' style='width:48px' />
				        <%End if%>
					</td>
		        </tr>
		        <tr>
			        <td colspan="7" class='BorderBigSepBottom'>&nbsp;</td>
		        </tr>	    
		    </table>
		    <!--Hidden Field------------------------------>
		    <input type="hidden" name="hdSaveActivity" id="hdSaveActivity" />                       
            <!-------------------------------------------->
        </form>
	</body>
</html>
