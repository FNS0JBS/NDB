<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Page language="c#" Codebehind="UserGuide.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Help.UserGuide" %>
<ndb8:tabmenu id="TabMenu" title="User Guide" tabid="13" runat="server"></ndb8:tabmenu><ndb8:header id="Header" title="" runat="server"></ndb8:header>
<form id="frm" method="post" runat="server">
	<table id="Table" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" width="100%" align="left" border="0">
		<tr>
			<td vAlign="top" width="33%"><INPUT id="hiddenURL" type="hidden" name="hiddenURL" runat="server"></td>
           

		</tr>
		<tr>
			<td>
				<ul>
					<li>
						<font color="darkblue"><strong>
								<%=UserGuideLink%>
							</strong></font>
						<br>
					&nbsp;
                    <li>
						<font color="darkblue"><strong>
							NDB Video Tutorials	
							</strong></font>
						<br><br>
					&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
					
						<font color="darkblue"><strong><A href="../Help/Webinars/NDB KD Reports.mp4" target="_blank">
									KD Reports&nbsp; </A></strong>
						</font>
						<br><br>
					&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
                       
						<font color="darkblue"><strong><A href="../Help/Webinars/NDB SF and SS Reports.mp4" target="_blank">
									SF and SS Reports&nbsp; </A></strong>
						</font>
						<br><br>
					&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
                         
						<font color="darkblue"><strong><A href="../Help/Webinars/NDB Canned Reports.mp4" target="_blank">
									Canned Reports&nbsp; </A></strong>
						</font>
						<br><br>
					&nbsp;
					<li>
						<font color="darkblue"><strong><A href="../Ndb/FNSHandbook/FNSHandBook.pdf" target="_blank">
									FNS/SF Program Forms Handbook (Forms Listed by Form Number)&nbsp; </A></strong>
						</font>
						<br>
					&nbsp;
					<li>
						<font color="darkblue"><strong><A href="../Ndb/FNSHandbook/FNSHandBookByProgram.pdf" target="_blank">
									FNS/SF Program Forms Handbook (Forms Listed by Program)&nbsp;</A></strong></font>&nbsp;
						<br>
					&nbsp;
					<li>
						<font color="darkblue"><strong>Form Data Elements Description &amp; Definition by 
								Program Summary Report:</strong></font><i> (Note: The summary report is 
							based on the program
							<br>
							from data elements that are listed in the "Analysis" database and therefore 
							will contain additional elements that are not seen/listed
							<br>
							in the other NDB databases (i.e. Public, Preload, Greensheets &amp; Yearend))</i>.
					</li>
				</ul>
			</td>
		</tr>
		<tr>
			<td style="padding-left:60px">
                <asp:gridview runat="server" id="gvCodebook" AutoGenerateColumns="false" BorderStyle="None" GridLines="None" CellPadding="5">
                    
                    <Columns>
                        <asp:TemplateField>
                            <ItemTemplate>
                                <asp:LinkButton id="btnCodebook" runat="server" Text='<%# Bind("Description") %>' onCommand="gvCodebook_Click" CommandArgument='<%# Bind("ElementCategoryId") %>'></asp:LinkButton>
                            </ItemTemplate>
                        </asp:TemplateField>
                    </Columns>
                    <RowStyle Font-Bold="True" />
                </asp:gridview>
			
			</td>
		</tr>
	</table>

</form>
<script type="text/javascript">
var newwindow = '';

function popitup(url)
{
	if (!newwindow.closed &&  newwindow.location)
	{
		newwindow.location.href = url;
	}
	else
	{
		newwindow=window.open(url,'name');
		if (!newwindow.opener) newwindow.opener = self;
	}
	
	if (window.focus) {newwindow.focus()}
	//history.back(1);
	//window.focus();
	
	return false;
}
	
//popitup('./HelpFile/NDB8UG Frames.htm');
    var vUrl = document.getElementById("hiddenURL");
    
//popitup(vUrl.value);
	
</script>
</FORM><ndb8:footer id="Footer" runat="server"></ndb8:footer>
