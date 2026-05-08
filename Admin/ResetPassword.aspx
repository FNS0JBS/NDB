<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="ResetPassword.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.ResetPassword" %>
<link href="../stylesheets/default.css" type="text/css" rel="stylesheet">
	<link href="../stylesheets/tabpane.css" type="text/css" rel="stylesheet">
		<ndb8:tabmenu id="TabMenu" title="Edit User" tabid="11" runat="server"></ndb8:tabmenu>
		<ndb8:header id="Header" title="Reset User Password" runat="server"></ndb8:header>
		<script src="../scripts/tabpane.js" type="text/javascript"></script>
		<form id="frmResetPassword" method="post" runat="server">
			<table id="TableList" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
				cellSpacing="0" cellPadding="0" width="95%" align="left" border="0">
				<tr>
					<td width="120" height="20">User Id</td>
					<td><asp:Label id="lblUserId" runat="server"></asp:Label></td>
				<tr>
					<td width="120" height="20">Name</td>
					<td><asp:Label id="lblName" runat="server"></asp:Label></td>
				<tr>
					<td width="120"><u>N</u>ew Password</td>
					<td><asp:textbox id="txtPassword" accessKey="N" runat="server" cssclass="ndbTextBox" width="250"
							MaxLength="30" TextMode="Password"></asp:textbox></td>
				<tr>
					<td width="120"><u>C</u>onfirm Password</td>
					<td><asp:textbox id="txtConfirmPassword" accessKey="C" runat="server" cssclass="ndbTextBox" width="250"
							MaxLength="30" TextMode="Password"></asp:textbox></td>
				<tr>
					<td colSpan="2">&nbsp;</td>
				</tr>
				<tr>
					<td colSpan="2">
						<table>
							<tr>
								<td vAlign="top" align="left"><asp:button id="ButtonResetPassword" runat="server" text="Reset Password" cssclass="ndbButton120" onclick="ButtonResetPassword_Click"></asp:button>&nbsp;
									<asp:button id="ButtonCancel" runat="server" text="Cancel" cssclass="ndbButton" onclick="ButtonCancel_Click"></asp:button></td>
								<td>&nbsp;</td>
								<td><asp:label id="lblMessage" runat="server"></asp:label></td>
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

var vPassword = document.forms.frmResetPassword.txtPassword;
var vConfirmPassword = document.forms.frmResetPassword.txtConfirmPassword;
var vMessage = document.getElementById("lblMessage");

function ValidatePassword(password) {
	var vTypeCount = 0;
	var msg = "\n\nPlease enter a password that:\n";
	msg += "1) is at least 12 characters in length\n";	//CEr 1425 from 8 chars to 12 chars
	msg += "2) does not contain blank space(s)\n";
//	msg += "3) includes at least 3 of the following four types of characters:\n";
	msg += "3) includes at least one of the each following three types of characters:\n";
	msg += "    Lowercase letters (a-z) or Uppercase letters (A-Z)\n";
//	msg += "    Uppercase letters (A-Z)\n";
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

	//CEr 1425 from 8 chars to 12 chars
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

function ValidateSave(){
   if (Trim(vPassword.value) == "") {
      alert("Please enter password.");
      vPassword.select();
      vPassword.focus();
      return false;
   }
   else{
      if (!ValidatePassword(vPassword.value)){
		vPassword.select();
		vPassword.focus();
		return false;	
	  }
   }
   
   if (Trim(vConfirmPassword.value) == "") {
      alert("Please confirm password.");
      vConfirmPassword.select();
      vConfirmPassword.focus();
      return false;
   }
   if (Trim(vConfirmPassword.value) != Trim(vPassword.value)) {
  	  alert("Password mismatch.  Please confirm password");
	  vConfirmPassword.select();
	  vConfirmPassword.focus();
	  return false;
   }
   
   return true;
}	

var vAlertMessage = document.forms.frmResetPassword.hiddenMessage;
if (vAlertMessage.value != ""){
   alert(vAlertMessage.value);
}

vPassword.focus();

		</script>
		<ndb8:footer id="Footer" runat="server"></ndb8:footer>
