<%@ Page language="c#" Codebehind="EditUser.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.EditUser" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>


<LINK href="../stylesheets/default.css" type=text/css rel=stylesheet ><LINK href="../stylesheets/default.css" type=text/css rel=stylesheet ><LINK href="../stylesheets/tabpane.css" type=text/css rel=stylesheet ><ndb8:tabmenu id=TabMenu title="Edit User" runat="server" tabid="11"></ndb8:tabmenu><ndb8:header id=Header title="Add/Edit User" runat="server"></ndb8:header>
<script src="../scripts/tabpane.js" type=text/javascript></script>

<form id=frmList method=post runat="server">
<table id=TableList 
style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px" 
cellSpacing=0 cellPadding=1px width="95%" align=left border=0>
  <tr>
    <td width=120>User <u>I</u>d</td>
    <td><asp:textbox id=txtUserId accessKey=I runat="server" MaxLength="10" width="120" cssclass="ndbTextBox"></asp:textbox></td>
  <tr>
    <td width=120><u>N</u>ame</td>
    <td><asp:textbox id=txtUserName accessKey=N runat="server" MaxLength="50" width="250" cssclass="ndbTextBox"></asp:textbox>
<asp:Label id=Label1 runat="server"> </asp:Label></td>
  <tr>
    <td width=120><asp:Label id=lblPassword runat="server" ><u>P</u>assword</asp:Label></td>
    <td><asp:textbox id=txtPassword accessKey=P runat="server" MaxLength="30" width="250" cssclass="ndbTextBox" TextMode="Password" ></asp:textbox>
<asp:Label id=Label2 runat="server"> </asp:Label></td>
  <tr>
	<td width=120><asp:Label id=lblConfirmPassword runat="server" ><u>C</u>onfirm Password</asp:Label></td>
	<td><asp:textbox id=txtConfirmPassword runat="server" MaxLength="30" width="250" cssclass="ndbTextBox" TextMode="Password" accessKey=C ></asp:textbox></td>
  <tr>
    <td width=120>E<u>m</u>ail Address</td>
    <td><asp:textbox id=txtEmail accessKey=M runat="server" MaxLength="50" width="250" cssclass="ndbTextBox"></asp:textbox></td>
  <tr><td width=120><u>R</u>egion</td>
      <td><asp:DropDownList id=listRegion runat="server" Width="250px" cssclass="ndbTextBox" accessKey=R></asp:DropDownList></td>
  <tr>
    <td width=680 colSpan=2><IMG height=10 src="../images/1pix.gif" ></td></tr>
  <tr>
    <td width=680 colSpan=2>
      <div class=tabPane id=tabPane>
          <div class="tabRow">
      <h2 class="tab selected" >User Group</h2>
              </div>
      <div class=tabPage id=tabRole style="display:table; width:660">
          
      <table id=TableRole style="TABLE-LAYOUT: fixed" cellSpacing=0 
      cellPadding=0 width="100%" align=left border=0>
        <tr>
          <td><asp:datagrid id=gridUserGroup runat="server" autogeneratecolumns="False" onitemcreated="ItemCreated" onitemdatabound="ItemDataBound" cellpadding="2" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px" backcolor="White" Width="650px" onprerender="gridUserGroup_PreRender" onselectedindexchanged="gridUserGroup_SelectedIndexChanged">
<AlternatingItemStyle BackColor="#F7F7F7" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</AlternatingItemStyle>

<ItemStyle ForeColor="#4A3C8C" BackColor="White"  bordercolor ="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</ItemStyle>

<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</HeaderStyle>

<Columns>
<asp:TemplateColumn>
<ItemTemplate>
<asp:CheckBox id=chkSelect runat="server" Width="26px"></asp:CheckBox>
</ItemTemplate>
</asp:TemplateColumn>
<asp:BoundColumn Visible="False" DataField="UserGroupId" HeaderText="UserGroupId"></asp:BoundColumn>
<asp:BoundColumn DataField="Description" ReadOnly="True" HeaderText="Description">
<ItemStyle Width="260px" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</ItemStyle>
<HeaderStyle bordercolor="white" borderstyle="Solid" borderwidth="1px">
</HeaderStyle>
</asp:BoundColumn>
<asp:BoundColumn HeaderText="Public Use /&lt;br&gt;Form View">
<HeaderStyle Font-Size="XX-Small" HorizontalAlign="Left" Width="78px" bordercolor="white" borderstyle="Solid" borderwidth="1px">
</HeaderStyle>

<ItemStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</ItemStyle>
</asp:BoundColumn>
<asp:BoundColumn HeaderText="Pre-&lt;br&gt;load">
<HeaderStyle Font-Size="XX-Small" bordercolor="white" borderstyle="Solid" borderwidth="1px">
</HeaderStyle>

<ItemStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</ItemStyle>
</asp:BoundColumn>
<asp:BoundColumn HeaderText="Submission /&lt;br&gt;Canned Rpts.">
<HeaderStyle Font-Size="XX-Small" HorizontalAlign="Center" Width="78px" bordercolor="white" borderstyle="Solid" borderwidth="1px">
</HeaderStyle>

<ItemStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</ItemStyle>
</asp:BoundColumn>
<asp:BoundColumn HeaderText="Analysis">
<HeaderStyle Font-Size="XX-Small" bordercolor="white" borderstyle="Solid" borderwidth="1px">
</HeaderStyle>

<ItemStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</ItemStyle>
</asp:BoundColumn>
<asp:BoundColumn HeaderText="Green-&lt;br&gt;sheets">
<HeaderStyle Font-Size="XX-Small" bordercolor="white" borderstyle="Solid" borderwidth="1px">
</HeaderStyle>

<ItemStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</ItemStyle>
</asp:BoundColumn>
<asp:BoundColumn HeaderText="Year&lt;br&gt;End">
<HeaderStyle Font-Size="XX-Small" HorizontalAlign="Center" bordercolor="white" borderstyle="Solid" borderwidth="1px">
</HeaderStyle>

<ItemStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</ItemStyle>
</asp:BoundColumn>
<asp:BoundColumn HeaderText="CR">
<HeaderStyle Font-Size="XX-Small" bordercolor="white" borderstyle="Solid" borderwidth="1px">
</HeaderStyle>

<ItemStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</ItemStyle>
</asp:BoundColumn>
<asp:BoundColumn HeaderText="Admin -&lt;br&gt;Update&lt;br&gt;DB">
<HeaderStyle Font-Size="XX-Small" HorizontalAlign="Center" Width="46px">
</HeaderStyle>

<ItemStyle HorizontalAlign="Center" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px">
</ItemStyle>
</asp:BoundColumn>
</Columns>
			</asp:datagrid>
		 </td>
	   </tr>
	  </table>
              </div>
	  </div>
<!--
      <div class=tabPage id=tabProgramForm>
      <h2 class=tab>ProgramForm</h2><br>
      This is text of tab 2. This is text of tab 2. This is 
      text of tab 2. This is text of tab 2. This is text of tab 2. This is text 
      of tab 2. This is text of tab 2. This is text of tab 2. This is text of 
      tab 2. This is text of tab 2. This is text of tab 2. This is text of tab 
      2. This is text of tab 2. This is text of tab 2. This is text of tab 2. 
      This is text of tab 2. This is text of tab 2. This is text of tab 2. 
	  </div>
      <div class=tabPage id=tabReport>
      <h2 class=tab>Report</h2><br>
      This is text of tab 3. This is text of tab 3. This is 
      text of tab 3. This is text of tab 3. This is text of tab 3. This is text 
      of tab 3. This is text of tab 3. This is text of tab 3. This is text of 
      tab 3. This is text of tab 3. This is text of tab 3. This is text of tab 
      3. This is text of tab 3. This is text of tab 3. This is text of tab 3. 
      This is text of tab 3. This is text of tab 3. This is text of tab 3. 
      </div>
--> 
     </div>
     </td>
  </tr>
  <tr><td colspan=2>&nbsp;</td></tr>
  <tr>
    <td width=680 colSpan=2>
			<table id=Table1>
				<tr>
					<td align="left" valign="top"><asp:button id=ButtonSave runat="server" cssclass="ndbButton" text="Save" onclick="ButtonSave_Click"></asp:button>&nbsp;
                        <asp:button id=ButtonSaveNew runat="server" cssclass="ndbButton" text="Save &amp; New" onclick="ButtonSaveNew_Click"></asp:button>&nbsp;
                        <asp:button id=ButtonCancel runat="server" cssclass="ndbButton" text="Cancel" onclick="ButtonCancel_Click"></asp:button>
                    </td>
                    <td>&nbsp;</td>
                    <td><asp:label id=lblMessage runat="server"></asp:label></td>
                </tr>
                <tr><td colspan=3><INPUT type=hidden id="hiddenMessage" runat="server" NAME="hiddenMessage"> 
            <INPUT id=hiddenPasswordShowCount type=hidden size=1 value=0 
            name=hiddenPasswordShowCount 
  runat="server"></td>
                </tr>
			</table></td>
  </tr>
  </table></TD></TR></TABLE>
</form>
<script language=javascript>
setupAllTabs();

function IsEmail(emailAddress) {
   var re = /^(([^<>()[\]\\.,;:\s@\"]+(\.[^<>()[\]\\.,;:\s@\"]+)*)|(\".+\"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/
   return re.test(emailAddress);
}

function IsFNSEmail(emailAddress) {
   var re = /^(([^<>()[\]\\.,;:\s@\"]+(\.[^<>()[\]\\.,;:\s@\"]+)*)|(\".+\"))@([fF][nN][sS].[uU][sS][dD][aA].[gG][oO][vV])/
   return re.test(emailAddress);
}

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

var vUserId = document.getElementById("txtUserId");
var vName = document.getElementById("txtUserName");
var vlblPassword = document.getElementById("lblPassword");
var vPassword = document.getElementById("txtPassword");
var vlblConfirmPassword = document.getElementById("lblConfirmPassword");
var vConfirmPassword = document.getElementById("txtConfirmPassword");
var vEmail = document.getElementById("txtEmail");
var vRegion = document.getElementById("listRegion");
//var vhiddenPasswordShowCount = document.getElementById("hiddenPasswordShowCount");
//var vCount = parseInt(vhiddenPasswordShowCount.value);

/*
if (vCount > 0)
{
	vlblPassword.style.color = "#000000";
	vPassword.disabled = false;
	vlblConfirmPassword.style.color = "#000000";
	vConfirmPassword.disabled = false;
}
else
{
	vlblPassword.style.color = "#A9A9A9";
	vPassword.value = "";
	vPassword.disabled = true;
	vlblConfirmPassword.style.color = "#A9A9A9";
	vConfirmPassword.value = "";
	vConfirmPassword.disabled = true;
}


function SecurityAdminCheckBox_Click(objCheckBox)
{
	if (!vUserId.disabled)
	{
		if (objCheckBox.checked)
		{
			vlblPassword.style.color = "#000000";
			vPassword.disabled = false;
			vlblConfirmPassword.style.color = "#000000";
			vConfirmPassword.disabled = false;
			vCount++;
			vhiddenPasswordShowCount.value = vCount;
		}
		else
		{
			vCount--;	   
			vhiddenPasswordShowCount.value = vCount;
			if (vCount == 0)
			{
			vlblPassword.style.color = "#A9A9A9";
			vPassword.value = "";
			vPassword.disabled = true;
			vlblConfirmPassword.style.color = "#A9A9A9";
			vConfirmPassword.value = "";
			vConfirmPassword.disabled = true;
			}
		}
	}
}
*/

var vMessage = document.getElementById("lblMessage");

function ValidatePassword(password) {
	var vTypeCount = 0;
	var msg = "\n\nPlease enter a password that:\n";
	msg += "1) is at least 12 characters in length\n";	//CEr 1425 from 8 chars to 12 chars
	msg += "2) does not contain blank space(s)\n";
//	msg += "3) includes at least 3 of the following four types of characters:\n";
	msg += "3) includes at least one of the each following three types of characters:\n";
	msg += "    Lowercase letters (a-z)\n";
	msg += "    Uppercase letters (A-Z)\n";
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

    /********************************************************	
	re = /^[a-zA-Z]/
	if (!re.test(password)){
		alert("Password must begin with a letter." + msg);
		return false;
	}
	********************************************************/
/*	
	re = /[a-z]/
	if (re.test(password)) vTypeCount++;
	re = /[A-Z]/
	if (re.test(password)) vTypeCount++;
*/	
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
   if (Trim(vUserId.value) == ""){
      alert("Please enter User ID.");
      vUserId.select();
      vUserId.focus();
      return false;
   }
   
   if (Trim(vName.value) == ""){
      alert("Please enter Name.");
      vName.select();
      vName.focus();
      return false;
   }
   
   if (Trim(vEmail.value) == ""){
      alert("Please enter Email.");
      vName.select();
      vName.focus();
      return false;
   }

   if (!vUserId.disabled) {
      if (!vPassword.disabled) {
		if (Trim(vPassword.value) == "") {
			//alert("Please specify an initial password for the new user.");
			vPassword.value = "NDB8@password";	//CER1402 CER 1425
			//vPassword.select();
			vPassword.focus();
			//return false;
  		}
        if (!ValidatePassword(vPassword.value)){
		    vPassword.select();
		    vPassword.focus();
		    return false;
        }
		if (Trim(vConfirmPassword.value) == "") {
			//alert("Please confirm password.");
			vConfirmPassword.value = "NDB8@password";	//CER 1402	CER 1425
			//vConfirmPassword.select();
			vConfirmPassword.focus();
			//return false;
		}
		if (Trim(vConfirmPassword.value) != Trim(vPassword.value)) {
     		alert("Password mismatch.  Please confirm password");
			vConfirmPassword.select();
			vConfirmPassword.focus();
			return false;
		}
	  }
   }
   
   if (Trim(vEmail.value) != "") {
      if (!IsEmail(vEmail.value)){
         alert("Invalid Email Address.");
         vEmail.select();
         vEmail.focus();
         return false;
         }
      else if (!IsFNSEmail(vEmail.value)){
         alert("Please use FNS Email account");
         vEmail.select();
         vEmail.focus();
         return false;
         }
      
         
   }
   
   if (vRegion.value == "") {
	  alert("Please specify Region.");
	  vRegion.focus();
	  return false;
   }
   
   var elm;
   var blnUserGroupSelected = false;
   elm = document.forms.frmList.elements;
   for (i=0; i<elm.length; i++)
   {
      if ((elm[i].type == "checkbox") && (elm[i].name.indexOf("chkSelect") != -1))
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

var vAlertMessage = document.forms.frmList.hiddenMessage;
if (vAlertMessage.value != ""){
   alert(vAlertMessage.value);
}

if (document.forms.frmList.txtUserId.disabled)
   document.forms.frmList.txtUserName.focus();
else
   document.forms.frmList.txtUserId.focus();
</script>
<ndb8:footer id=Footer runat="server"></ndb8:footer>
