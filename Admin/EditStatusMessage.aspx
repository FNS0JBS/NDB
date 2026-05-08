<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="EditStatusMessage.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.EditStatusMessage" %>
<LINK href="../stylesheets/default.css" type="text/css" rel="stylesheet">
	<LINK href="../stylesheets/tabpane.css" type="text/css" rel="stylesheet">
		<ndb8:tabmenu id="TabMenu" title="Edit User" runat="server" tabid="11"></ndb8:tabmenu>
		<ndb8:header id="Header" title="Edit Sign-In Screen Status Message" runat="server"></ndb8:header>
		<script src="../scripts/tabpane.js" type="text/javascript"></script>
		<form id="frmEditStatusMessage" method="post" runat="server">
			<table>
                <tr height="20px"></tr>
				<tr>
					<td>
						<table id="tableInstruction" runat="server" bgcolor="gainsboro" style="border-top-color: #A0A0A0;border-left-color:#A0A0A0;border-bottom-color:#F0F0F0; border-right-color:#F0F0F0 ;BORDER-TOP-STYLE: solid; BORDER-RIGHT-STYLE: solid; BORDER-LEFT-STYLE: solid; BORDER-BOTTOM-STYLE: solid">
							<tr>
								<td>
									<asp:label id="lblMessageStatus" runat="server" ForeColor="Navy" BackColor="Transparent"></asp:label>
								</td>
							</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td>&nbsp;</td>
				</tr>
				<tr>
					<td>
						<table>
							<tr>
								<td height="20"><u>P</u>aragraph 1</td>
								<td><asp:textbox id="txtLineText1" accessKey="P" runat="server" ForeColor="#C04000" width="360" MaxLength="100"
										cssclass="ndbTextBox"></asp:textbox></td>
							</tr>
							<tr>
								<td colSpan="2" height="15"></td>
							</tr>
							<tr>
								<td height="20">P<u>a</u>ragraph 2</td>
								<td><asp:textbox id="txtLineText2" accessKey="a" runat="server" ForeColor="#C04000" width="360" MaxLength="100"
										cssclass="ndbTextBox"></asp:textbox></td>
							</tr>
							<tr>
								<td colSpan="2" height="15"></td>
							</tr>
							<tr>
								<td></td>
								<td><asp:radiobuttonlist id="statusType" runat="server" AutoPostBack="True" repeatdirection="Horizontal" onselectedindexchanged="statusType_SelectedIndexChanged">
										<asp:ListItem Value="Normal">Normal</asp:ListItem>
										<asp:ListItem Value="Data Load Fixed">Data Load Fixed</asp:ListItem>
										<asp:ListItem Value="Data Load Error">Data Load Error</asp:ListItem>
									</asp:radiobuttonlist></td>
							</tr>
							<tr>
								<td>Paragraph 3 Line <u>1</u>&nbsp;&nbsp;</td>
								<td><asp:textbox id="txtLineText3" accessKey="1" runat="server" ForeColor="#C04000" width="360" MaxLength="100"
										cssclass="ndbTextBox"></asp:textbox></td>
							</tr>
							<tr>
								<td>Paragraph 3 Line <u>2</u></td>
								<td><asp:textbox id="txtLineText4" accessKey="2" runat="server" ForeColor="#C04000" width="360" MaxLength="100"
										cssclass="ndbTextBox"></asp:textbox></td>
							</tr>
							<tr>
								<td>Paragraph 3 Line <u>3</u></td>
								<td><asp:textbox id="txtLineText5" accessKey="3" runat="server" ForeColor="#C04000" width="360" MaxLength="100"
										cssclass="ndbTextBox"></asp:textbox></td>
							</tr>
							<tr>
								<td>Paragraph 3 Line <u>4</u></td>
								<td><asp:textbox id="txtLineText6" accessKey="4" runat="server" ForeColor="#C04000" width="360" MaxLength="100"
										cssclass="ndbTextBox"></asp:textbox></td>
							</tr>
							<tr>
								<td colSpan="2" height="23">&nbsp;</td>
							</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td>
						<table>
							<tr>
								<td vAlign="top" align="left" width="220" height="29"><asp:button id="ButtonClear" runat="server" cssclass="ndbButton" text="Clear" onclick="ButtonClear_Click"></asp:button>&nbsp;&nbsp;
									<asp:button id="ButtonSave" runat="server" cssclass="ndbButton" text="Save" onclick="ButtonSave_Click"></asp:button>&nbsp;</td>
								<td>&nbsp;</td>
								<td height="29"><asp:label id="lblMessage" runat="server"></asp:label></td>
							</tr>
							<tr>
								<td colSpan="3"><INPUT id="hiddenMessage" type="hidden" name="hiddenMessage" runat="server"></td>
							</tr>
						</table>
					</td>
				</tr>
			</table>
		</form>
		<script language="javascript">
function LTrim(str) {
	for (var i=0; str.charAt(i)==" "; i++);
	return str.substring(i,str.length);
}
function RTrim(str) {
	for (var i=str.length-1; str.charAt(i)==" "; i--);
	return str.substring(0,i+1);
}
function Trim(str) {
	return LTrim(RTrim(str));
}
		</script>
		<ndb8:footer id="Footer" runat="server"></ndb8:footer>
