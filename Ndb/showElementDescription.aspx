<%@ Page language="c#" Codebehind="showElementDescription.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.showElementDescription" %>
<LINK href="../stylesheets/default.css" type="text/css" rel="stylesheet">
	<form id="frmEDescription" method="post" runat="server">
		<table id="TableSignIn" cellSpacing="0" cellPadding="0" width="100%" align="left" border="0"
			valign="top">
			<tr>
				<td colSpan="2"><asp:label id="lblMessage" runat="server" Width="100%" Font-Bold="True"></asp:label></td>
			</tr>
			<tr>
				<td width="20%"><asp:label id="lblDefinition" runat="server" Width="100%"></asp:label></td>
				<td width="80%"><asp:textbox id="txtDefinition" accessKey="U" runat="server" TextMode="MultiLine" Height="150px"
						cssclass="ndbTextBox" width="100%"></asp:textbox></td>
			</tr>
			<tr>
				<td><asp:label id="lblNote" runat="server" Width="100%" Visible="False"></asp:label></td>
				<td><asp:textbox id="txtNote" accessKey="P" runat="server" Height="150px" cssclass="ndbTextBox" width="100%"
						textmode="MultiLine" Visible="False"></asp:textbox></td>
			</tr>
			<TR>
				<TD width="100%" colSpan="2"><asp:label id="lblElement" runat="server" Width="100%"></asp:label></TD>
			</TR>
			<tr vAlign="bottom" align="left" height="40">
				<td><A onclick="javascript:clearCriteria();" href="#"><asp:button class="ndbButton" id="ButtonUpdate" runat="server" text="Update" onclick="ButtonUpdate_Click"></asp:button></A></td>
				&nbsp;&nbsp;&nbsp;
				<td><A onclick="javascript:clearCriteria();" href="#"><asp:button class="ndbButton" id="ButtonConfirm" runat="server" text="Confirm" Visible="False"></asp:button></A></td>
			</tr>
		</table>
	</form>
	<script type="text/javascript">
	
function clearCriteria(){
	//	alert("Before call server clear criteria");
	
	var Definition = document.getElementById("txtDefinition");
	
	if ((Definition.value.length > 60) || (trim(Definition.value) == "") || (trim(Definition.value) == null))
		return false;
	
	this.window.parent.clearCriteria();
	//	alert("after call server clear criteria");
}

function trim(str)
{
    if(!str || typeof str != 'string')
        return null;

    return str.replace(/^[\s]+/,'').replace(/[\s]+$/,'').replace(/[\s]{2,}/,' ');
}

	</script>
