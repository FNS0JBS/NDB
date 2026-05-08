<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="AdminSignIn.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.AdminSignIn" %>
<LINK href="../stylesheets/default.css" type="text/css" rel="stylesheet">
	<ndb8:tabmenu id="TabMenu" title="AdminSignIn" runat="server" tabid="0"></ndb8:tabmenu>
	<ndb8:header id="Header" title="Enter Your Password" runat="server"></ndb8:header>
	<form id="frmAdminSignIn" method="post" runat="server">
		<table>
			<TBODY>
				<tr>
					<td colSpan="2" height="14"><asp:label id="Label1" runat="server" Font-Bold="True" ForeColor="#0000C0"></asp:label></td>
				</tr>
				<tr>
					<td width="800"><asp:label id="lblNewPasswordRequired" runat="server" Font-Bold="True" ForeColor="Blue" Visible="False">
					Your password has expired.&nbsp;&nbsp;Please enter a new password.
					</asp:label></td>
				</tr>
				<tr>
					<td>
						<table id="Table1" cellSpacing="0" cellPadding="1" width="50%" align="left" border="0"
							runat="server">
							<tr>
								<td width="100"><asp:label id="lblUserId" runat="server"><u>U</u>ser ID</asp:label></td>
								<td align="left" width="290"><asp:textbox id="UserId" accessKey="U" runat="server" Enabled="False" ReadOnly="True" width="120px"
										cssclass="ndbTextBox"></asp:textbox></td>
							</tr>
							<tr>
								<td width="100"><asp:label id="lblPassword" runat="server"><u>P</u>assword</asp:label></td>
								<td align="left"><asp:textbox id="Password" accessKey="P" runat="server" width="120px" cssclass="ndbTextBox" MaxLength="30" TextMode="Password"></asp:textbox></td>
							</tr>
							<tr>
								<td width="100"><asp:label id="lblNewPassword" runat="server" Visible="False"><u>N</u>ew Password</asp:label></td>
								<td align="left"><asp:textbox id="NewPassword" accessKey="N" runat="server" Visible="False" width="260px" cssclass="ndbTextBox"
										textmode="Password" MaxLength="30"></asp:textbox><sup><asp:label id="lblPasswordFootnote1" runat="server" ForeColor="DarkBlue" Visible="False">*</asp:label></sup></td>
							</tr>
							<tr>
								<td width="100"><asp:label id="lblConfirmPassword" runat="server" Visible="False"><u>C</u>onfirm Password</asp:label></td>
								<td align="left"><asp:textbox id="ConfirmPassword" accessKey="C" runat="server" Visible="False" width="260px"
										cssclass="ndbTextBox" textmode="Password" MaxLength="30"></asp:textbox></td>
							</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td width="800">&nbsp;</td>
				</tr>
				<tr>
					<td width="800" height="54">
						<table>
							<tr>
								<td vAlign="top" align="left"><asp:button id="Button1" runat="server" cssclass="ndbButton" text="Enter" onclick="Button1_Click"></asp:button>&nbsp;&nbsp;&nbsp;<asp:button class="ndbButton" id="Button2" runat="server" text="Cancel" onclick="Button2_Click"></asp:button></td>
								<td>&nbsp;</td>
								<td vAlign="top" align="center"><asp:button id="PasswordButton" runat="server" cssclass="ndbButton" text="Forgot Password?"
										title="Retrieve Forgotten Password by Email!" Width="128px" onclick="PasswordButton_Click"></asp:button>
								<!--&nbsp;&nbsp;&nbsp;<asp:button class="ndbButton" id="Button4" runat="server" text="Cancel"></asp:button></td>-->
								<td align="left"><asp:label id="lblMessage" runat="server" Width="424px"></asp:label></td>
							</tr>
						</table>
					</td>
				</tr>
				<tr>
					<td height="24">&nbsp;
						<asp:label id="lblMessage2" runat="server" Width="488px"></asp:label></td>
				</tr>
				<tr>
					<td colspan="2">
					</td>
				</tr>
	</form>
	<ndb8:footer id="Footer" runat="server"></ndb8:footer>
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

//var vPassword = document.forms.frmAdminSignIn.Password;
//var vMessage = document.forms.frmAdminSignIn.hiddenMessage;
var vMessage = document.getElementById("lblMessage");

var vNewPassword = document.forms.frmAdminSignIn.NewPassword;
var vConfirmPassword = document.forms.frmAdminSignIn.ConfirmPassword;

function ValidateChangePassword(){
	if (Trim(vNewPassword.value) == ""){
		alert("Please enter New Password.");
		vNewPassword.select();
		vNewPassword.focus();
		return false;
	}
	else{
		if (!ValidatePassword(vNewPassword.value)){
			vNewPassword.select();
			vNewPassword.focus();
			return false;
		}
	}
	
	if (Trim(vConfirmPassword.value) == ""){
		alert("Please re-type the new password in Confirm Password.");
		vConfirmPassword.select();
		vConfirmPassword.focus();
		return false;
	}
	
	if (vNewPassword.value != vConfirmPassword.value){
		alert("Unable to confirm new password.\n\nPlease re-type the new password in Confirm Password.");
		vConfirmPassword.select();
		vConfirmPassword.focus();
		return false;
	}
	
	return true;
}

function ValidatePassword(password) {
	var vTypeCount = 0;
	var msg = "\n\nPlease enter a password that:\n";
	msg += "1) is at least 12 characters in length\n";	//CER 1425 from 8 chars to 12 chars
	msg += "2) does not contain blank space(s)\n";
//	msg += "3) includes at least 3 of the following four types of characters:\n";
	msg += "3) includes at least one of the each following three types of characters:\n";
	msg += "    Lowercase letters (a-z) or Uppercase letters (A-Z)\n";
//	msg += "    Uppercase letters (A-Z)\n";	//CER 1425
	msg += "    Numbers (0-9)\n";
	msg += "    Special characters (e.g., !@#$%^&*?)";

	vMessage.innerHTML = "";
	
	var re = /\s/
	if (re.test(password)){
		alert("Password cannot contain blank space." + msg);
		return false;
	}
	
/*
	if (password.length < 8){
		alert("Password must be at least 8 characters in length." + msg);
		return false;
	}
*/
	//CER 1425 from 8 chars to 12 chars	
	if (password.length < 12){
		alert("Password must be at least 12 characters in length." + msg);
		return false;
	}
	
	/*******************************************************
	re = /^[a-zA-Z]/
	if (!re.test(password)){
		alert("Password must begin with a letter." + msg);
		return false;
	}
	*******************************************************/
/*
	re = /[a-z]/
	if (re.test(password)) vTypeCount++;
	re = /[A-Z]/
	if (re.test(password)) vTypeCount++;
*/

	//CER 1425
	re = /[a-zA-Z]/
	if (re.test(password)) vTypeCount++;
	re = /[0-9]/
	if (re.test(password)) vTypeCount++;
	re = /\W/
	if (re.test(password)) vTypeCount++;
	else{
		re = /_/
		if (re.test(password)) vTypeCount++;
	}
	if (vTypeCount < 3){
		alert("Invalid Password." + msg);
		return false;
	}
	else{
		return true;
	}
}

/*function ValidateSignIn(){
   if (Trim(vPassword.value) == ""){
      alert("Please enter Password.");
      vPassword.select();
      vPassword.focus();
      return false;
   }

   return true;
}	*/

/*if (vMessage.value != ""){
   alert(vMessage.value);
}*/
	</script>
  </TBODY></TABLE>
