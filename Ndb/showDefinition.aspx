<%@ Page language="c#" Codebehind="showDefinition.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.showDefinition" %>

<link href="../stylesheets/default.css" type=text/css rel=stylesheet >

<form id="frmSignIn" method="post" runat="server">
	<table id="TableSignIn" cellspacing="0" cellpadding="0" align="left" valign= top width="100%" border="0">
		<tr>
			<td colspan="2"><asp:label id="lblMessage"  Font-Bold="True" runat="server" Width="100%"></asp:label></td>
		</tr>
		<tr>
			<td width="20%" ><asp:label id="lblDefinition"   runat="server" Width="100%"></asp:label></td>
			<td width="80%" >
			     <asp:textbox id="txtDefinition" accesskey="U" runat="server" width="100%"  cssclass="ndbTextBox"
					Height="150px" TextMode="MultiLine"></asp:textbox></td>
		</tr>
		<tr>
			<td ><asp:label id="lblNote"  runat="server" Width="100%"></asp:label></td>
			<td >
			     <asp:textbox id="txtNote" accesskey="P" runat="server" width="100%"  textmode="MultiLine" cssclass="ndbTextBox"
					Height="150px"></asp:textbox></td>
		</tr>
		<TR>
			<TD colspan = "2" width="100%"><asp:label id="lblElement"   runat="server" Width="100%"></asp:label></TD>
		</TR>
		<tr valign="bottom" align="left" height="40">
			<td><a href="#" onClick ="javascript:clearCriteria();"><asp:button id="ButtonUpdate" runat="server" class="ndbButton" text="Update"  onclick="ButtonUpdate_Click"></asp:button></a></td>
			&nbsp;&nbsp;&nbsp;
			<td><a href="#" onClick ="javascript:clearCriteria();"><asp:button id="ButtonConfirm" runat="server" class="ndbButton" text="Confirm" onclick="ButtonConfirm_Click"></asp:button></a></td>
		</tr>
	</table>
</form>


<script type="text/javascript">
	
function clearCriteria(){
	//	alert("Before call server clear criteria");
		this.window.parent.clearCriteria();
	//	alert("after call server clear criteria");
}

</script>


