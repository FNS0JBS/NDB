<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="Home.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Home.Home" %>
<ndb8:tabmenu id="TabMenu" title="Home" runat="server" tabid="1"></ndb8:tabmenu>
<ndb8:header id="Header" title="Welcome to National Data Bank, Version 8.2" runat="server"></ndb8:header>
<form id="frmSignIn" method="post" runat="server">
	<table id="TableSignIn" style="TABLE-LAYOUT:fixed; LEFT:5px; POSITION:absolute; TOP:135px"
		cellspacing="0" cellpadding="0" align="left" width="100%" border="0">
		<tr>
			<td width="50">&nbsp;</td>
			<td><asp:Label id="lblPasswordExpire" runat="server" Visible="False" ForeColor="#C04000" BackColor="LightGray"
					Font-Bold="True" Font-Size="Larger"></asp:Label></td>
		</tr>
		<tr>
			<td colspan="2">
				<table width="100%">
					<tr>
						<td align="center">
							<table style="BORDER-STYLE: solid; border-color: #A0A0A0; border-width: 1.5px"
								cellSpacing="0" cellPadding="5" border="0" width="775" height="48">
								<tr>
									<td>
										<table>
											<!--<TBODY>-->
											<TBODY>
												<TR>
													<td>
														<!--<br>-->
														<%=NoteG%>
													</td>
												</TR>
								</tr>
							</table>
						</td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
	<br>
	<div style="width:99%"><%= descriptionText %></div>
	</TD></TR>
	<tr>
		<td colspan="2">&nbsp;</td>
	</tr>
	</TBODY></TABLE>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
