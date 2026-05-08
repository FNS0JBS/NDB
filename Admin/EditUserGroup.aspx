<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="EditUserGroup.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.EditUserGroup" %>
<LINK href="../stylesheets/default.css" type="text/css" rel="stylesheet">
	<ndb8:tabmenu id="TabMenu" title="Edit User" tabid="11" runat="server"></ndb8:tabmenu>
	<ndb8:header id="Header" title="Add/Edit User Role" runat="server"></ndb8:header>
	<LINK href="../stylesheets/tabpane.css" type="text/css" rel="stylesheet">
		<script src="../scripts/tabpane.js" type="text/javascript"></script>
		<form id="frmList" method="post" runat="server">
			<table id="TableList" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
				cellSpacing="0" cellPadding="0" width="95%" align="left" border="0">
				<tr>
					<td width="100">User Group <u>I</u>d</td>
					<td width="280"><asp:textbox id="txtUserGroupId" accessKey="I" runat="server" MaxLength="10" cssclass="ndbTextBox"
							width="120"></asp:textbox></td>
					<td width="15">&nbsp;</td>
					<td vAlign="top" width="285" rowSpan="3"><asp:label id="lblMessage2" runat="server" Width="280px" Visible="False"></asp:label></td>
				</tr>
				<tr>
					<td width="100">De<u>s</u>cription</td>
					<td width="280"><asp:textbox id="txtDescription" accessKey="S" runat="server" MaxLength="50" cssclass="ndbTextBox"
							width="280px"></asp:textbox></td>
					<td width="15">&nbsp;</td>
					<td width="285">&nbsp;</td>
				</tr>
				<tr>
					<td width="100">Sho<u>w</u> Estimates</td>
					<td width="280"><asp:checkbox id="chkEstimate" accessKey="W" runat="server"></asp:checkbox></td>
					<td width="15">&nbsp;</td>
					<td width="285">&nbsp;</td>
				</tr>
				<tr>
					<td width="680" colSpan="4"><IMG height="10" src="../images/1pix.gif"></td>
				</tr>
				<!--
				<tr>
					<td width="680" colSpan="4">
						<div class="tabPane" id="tabPane">
							<div class="tabPage" id="tabRole">
								<h2 class="tab">Menu</h2>
								<table id="TableMenu" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
									align="left" border="0">
									<tr>
										<td><asp:datagrid id="gridMenu" runat="server" allowsorting="False" allowpaging="False" enableviewstate="False"
												autogeneratecolumns="False" onitemcreated="ItemCreated" onitemdatabound="ItemDataBound" cellpadding="3"
												bordercolor="#E7E7FF" borderstyle="None" borderwidth="1px" backcolor="White" gridlines="Horizontal">
												<alternatingitemstyle backcolor="#F7F7F7"></alternatingitemstyle>
												<itemstyle forecolor="#4A3C8C" backcolor="White"></itemstyle>
												<headerstyle font-bold="True" forecolor="#F7F7F7" backcolor="#336699"></headerstyle>
												<columns>
													<asp:boundcolumn datafield="MenuId" headertext="MenuId">
														<itemstyle width="150px"></itemstyle>
													</asp:boundcolumn>
													<asp:boundcolumn datafield="DisplayText" headertext="Menu">
														<itemstyle width="450px"></itemstyle>
													</asp:boundcolumn>
												</columns>
											</asp:datagrid></td>
									</tr>
								</table>
								<br>
								This is text of tab 1. This is text of tab 1. This is text of tab 1. This is 
								text of tab 1x. This is text of tab 1. This is text of tab 1. This is text of 
								tab 1. This is text of tab 1. This is text of tab 1. This is text of tab 1. 
								This is text of tab 1. This is text of tab 1. This is text of tab 1. This is 
								text of tab 1. This is text of tab 1. This is text of tab 1. This is text of 
								tab 1. This is text of tab 1.
							</div>
							<div class="tabPage" id="tabProgramForm">
								<h2 class="tab">Database</h2>
								<table id="TableDatabase" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
									align="left" border="0">
									<tr>
										<td><asp:datagrid id="gridDatabase" runat="server" allowsorting="False" allowpaging="False" enableviewstate="False"
												autogeneratecolumns="False" onitemcreated="ItemCreated" onitemdatabound="ItemDataBound" cellpadding="3"
												bordercolor="#E7E7FF" borderstyle="None" borderwidth="1px" backcolor="White" gridlines="Horizontal">
												<alternatingitemstyle backcolor="#F7F7F7"></alternatingitemstyle>
												<itemstyle forecolor="#4A3C8C" backcolor="White"></itemstyle>
												<headerstyle font-bold="True" forecolor="#F7F7F7" backcolor="#336699"></headerstyle>
												<columns>
													<asp:boundcolumn datafield="NdbDatabaseId" headertext="Database">
														<itemstyle width="150px"></itemstyle>
													</asp:boundcolumn>
													<asp:boundcolumn datafield="CYMonthStart" headertext="From">
														<itemstyle width="150px"></itemstyle>
													</asp:boundcolumn>
													<asp:boundcolumn datafield="CYMonthEnd" headertext="To">
														<itemstyle width="150px"></itemstyle>
													</asp:boundcolumn>
													<asp:boundcolumn datafield="LastUpdate" headertext="LastUpdate">
														<itemstyle width="250px"></itemstyle>
													</asp:boundcolumn>
												</columns>
											</asp:datagrid></td>
									</tr>
								</table>
								<br>
								This is text of tab 2. This is text of tab 2. This is text of tab 2. This is 
								text of tab 2. This is text of tab 2. This is text of tab 2. This is text of 
								tab 2. This is text of tab 2. This is text of tab 2. This is text of tab 2. 
								This is text of tab 2. This is text of tab 2. This is text of tab 2. This is 
								text of tab 2. This is text of tab 2. This is text of tab 2. This is text of 
								tab 2. This is text of tab 2.
							</div>
						</div>
					</td>
				</tr>
-->
				<tr>
					<td width="680" colSpan="4">
						<table>
							<tr>
								<td align="left" valign="top"><asp:button id="ButtonSave" runat="server" text="Save" onclick="ButtonSave_Click"></asp:button>&nbsp;
									<asp:button id="ButtonSaveNew" runat="server" text="Save &amp; New" onclick="ButtonSaveNew_Click"></asp:button>&nbsp;
									<asp:button id="ButtonCancel" runat="server" text="Cancel" onclick="ButtonCancel_Click"></asp:button></td>
								<td>&nbsp;</td>
								<td><asp:label id="lblMessage" runat="server"></asp:label></td>
							</tr>
							<tr>
								<td colspan="3"><INPUT type="hidden" id="hiddenMessage" runat="server" NAME="hiddenMessage"></td>
							</tr>
						</table>
					</td>
				</tr>
			</table>
		</form>
		<ndb8:footer id="Footer" runat="server"></ndb8:footer>
		<script language="javascript">
setupAllTabs();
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
function ValidateSave(){
var vUserGroupId = document.forms.frmList.txtUserGroupId;
var vDescription = document.forms.frmList.txtDescription;
   
   if (Trim(vUserGroupId.value) == ""){
	  alert("Please enter User Group Id.");
	  vUserGroupId.select();
	  vUserGroupId.focus();
	  return false;
   }
   
   if (Trim(vDescription.value) == ""){
      alert("Please enter Description.");
      vDescription.select();
      vDescription.focus();
      return false;
   }
   
   return true;
}
	
var vMessage = document.forms.frmList.hiddenMessage;
if (vMessage.value != ""){
   alert(vMessage.value);
}

if (document.forms.frmList.txtUserGroupId.disabled)
   document.forms.frmList.txtDescription.focus();
else
   document.forms.frmList.txtUserGroupId.focus();
		</script>
