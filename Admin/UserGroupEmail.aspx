<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="UserGroupEmail.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.UserGroupEmail" %>
<LINK href="../stylesheets/default.css" type="text/css" rel="stylesheet">
	<LINK href="../stylesheets/tabpane.css" type="text/css" rel="stylesheet">
		<LINK href="../stylesheets/default.css" type="text/css" rel="stylesheet">
			<ndb8:tabmenu id="TabMenu" title="Edit User" runat="server" tabid="11"></ndb8:tabmenu>
			<ndb8:header id="Header" title="User Group Email List" runat="server"></ndb8:header>
			<script src="../scripts/tabpane.js" type="text/javascript"></script>
			<form id="frmList" method="post" runat="server">
				<table id="TableList" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
					cellSpacing="0" cellPadding="1" width="95%" align="left" border="0">
					<tr>
						<td><asp:Label id="Label1" runat="server" Height="20px" Width="384px" ForeColor="Navy" Font-Bold="True">&nbsp;Select the User Group(s) for which to generate email list</asp:Label>
						</td>
					</tr>
					<tr>
						<td><asp:checkboxlist id="chklistUserGroup" runat="server" RepeatColumns="2" Height="96px" Width="344px"
								BorderStyle="Double" BorderColor ="#F0F0F0"></asp:checkboxlist></td>
					<tr>
						<td width="680"><IMG height="10" src="../images/1pix.gif"></td>
					</tr>
					<tr>
						<td width="680">
							<table id="Table1">
								<tr>
									<td vAlign="top" align="left">
										<asp:button id="ButtonListUser" runat="server" Text="List Users" cssclass="ndbButton" onclick="ButtonListUser_Click"></asp:button>&nbsp;
										<asp:button id="ButtonClear" runat="server" Text="Clear" cssclass="ndbButton" onclick="ButtonClear_Click"></asp:button>&nbsp;
										<%--<asp:button id="ButtonCopyEmailList" runat="server" Width="192px" text="Copy Email List to Clipboard"
											cssclass="ndbButton" Visible="False" onclick="ButtonCopyEmailList_Click"></asp:button></td>--%>
                                        <asp:button id="SendRecipientList" runat="server" Width="192px" text="Send Recipient List"
											cssclass="ndbButton" Visible="False" onclick="SendRecipientList_Click"></asp:button>
									<td>&nbsp;</td>
									<td><asp:label id="lblMessage" runat="server"></asp:label></td>
								</tr>
								<tr>
									<td colSpan="3"><TEXTAREA id="taEmailList" style="width: 0px; height: 0px; opacity:0" runat="server"></TEXTAREA>
										<INPUT id="hiddenMessage" type="hidden" name="hiddenMessage" runat="server"></td>
								</tr>
							</table>
						</td>
					</tr>
					<tr>
						<td width="680"><IMG height="10" src="../images/1pix.gif"></td>
					</tr>
					<tr>
						<td><asp:label id="lblNoUser" runat="server" Font-Bold="True" ForeColor="Maroon" Visible="False">&nbsp;No user found for the selected user group(s).</asp:label></td>
					</tr>
					<tr>
						<td width="680"><asp:datagrid id="gridUserGroup" runat="server" Width="616px" autogeneratecolumns="False" cellpadding="2"
								bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px" backcolor="White" Visible="False">
								<AlternatingItemStyle BackColor="#F7F7F7" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></AlternatingItemStyle>
								<ItemStyle ForeColor="#4A3C8C" BackColor="White" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></ItemStyle>
								<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
								<Columns>
									<asp:TemplateColumn HeaderText="Omit">
										<HeaderStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></HeaderStyle>
										<ItemStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></ItemStyle>
										<ItemTemplate>
											<asp:CheckBox id="chkSelect" runat="server" Width="26px"></asp:CheckBox>
										</ItemTemplate>
									</asp:TemplateColumn>
									<asp:BoundColumn Visible="False" DataField="UserLocationGroupId" HeaderText="UserLocationGroupId"></asp:BoundColumn>
									<asp:BoundColumn DataField="Shortname" ReadOnly="True" HeaderText="Location">
										<HeaderStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></HeaderStyle>
										<ItemStyle HorizontalAlign="Center" Width="260px" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="UserId" HeaderText="ID">
										<HeaderStyle Font-Size="XX-Small" HorizontalAlign="Center" Width="120px" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></HeaderStyle>
										<ItemStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="Name" HeaderText="Name">
										<HeaderStyle Font-Size="XX-Small" HorizontalAlign="Center" Width="380px" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></HeaderStyle>
										<ItemStyle HorizontalAlign="Left" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="Email" HeaderText="Email">
										<HeaderStyle Font-Size="XX-Small" HorizontalAlign="Center" Width="380px" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></HeaderStyle>
										<ItemStyle HorizontalAlign="Left" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></ItemStyle>
									</asp:BoundColumn>
								</Columns>
							</asp:datagrid></td>
					</tr>
					<tr>
						<td>&nbsp;</td>
					</tr>
				</table>
				</TD></TR></TABLE></form>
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

function ValidateListUser(){
   var elm;
   var blnUserGroupSelected = false;
   elm = document.forms.frmList.elements;
   for (i=0; i<elm.length; i++)
   {
      if ((elm[i].type == "checkbox") && (elm[i].name.indexOf("chklistUserGroup") != -1))
      {
         blnUserGroupSelected = blnUserGroupSelected | elm[i].checked;
      }
   } 
   if (!blnUserGroupSelected)
   {
      alert("Please designate User Group(s).");
      return false;
   }

   return true;
}	

var vEmailList = document.forms.frmList.taEmailList;
if (vEmailList.value != ""){
    //Copied = vEmailList.createTextRange();
    //Copied.execCommand("Copy");
    
    document.getElementById("taEmailList").select();
    document.execCommand("Copy");
    
    alert("Recipient list has been sent to your email.");
}

var vMessage = document.forms.frmList.hiddenMessage;
if (vMessage.value != ""){
   alert(vMessage.value);
}
			</script>
			<ndb8:footer id="Footer" runat="server"></ndb8:footer>
