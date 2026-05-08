<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Page language="c#" Codebehind="CerAdd.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Cer.CerAdd" %>


<ndb8:tabmenu id=TabMenu title="Add New CR" tabid="10" runat="server"></ndb8:tabmenu><ndb8:header id=Header title="Add New CR" runat="server"></ndb8:header>
<form id=CerAdd method=post runat="server">
<table id=Table1 cellSpacing=1 cellPadding=1 width=666 border=0>
  <tbody>
  <tr>
    <td noWrap align=left width=205>Date:</td>
    <td noWrap align=left width=225><asp:textbox id=dDateText runat="server" wrap="False" enabled="False" font-bold="True" width="80px"></asp:textbox></td>
    <td noWrap align=right width=98><asp:label id=CerNumber_l runat="server" enabled="False">CR Number:</asp:label></td>
    <td noWrap align=left><asp:textbox id=CerNumber runat="server" enabled="False" visible="False" Width="127px"></asp:textbox></td></tr>
  <tr>
    <td noWrap align=left width=205 height=25>SRP CR No. 
      (if applicable):</td>
    <td noWrap align=left width=225 height=25><asp:textbox id=SRPCERNo runat="server" width="208px"></asp:textbox></td>
    <td noWrap align=left width=98></td>
    <td noWrap align=left></td></tr>
  <tr>
    <td vAlign=middle noWrap align=left width=205>Service 
      Requested:</td>
    <td vAlign=middle noWrap align=left colSpan=3><asp:radiobuttonlist id=ServiceRequested runat="server"></asp:radiobuttonlist></td></tr>
  <tr>
    <td noWrap align=left width=205>Previous CR No. (if 
      applicable):</td>
    <td noWrap align=left width=225><asp:textbox id=PreviousCERNo runat="server" width="208px" tooltip="Numeric Only"></asp:textbox></td>
    <td vAlign=middle align=right width=98 height=27><asp:label id=DateRequired_l runat="server">Date Required:</asp:label></td>
    <td noWrap align=left height=27><asp:textbox id=DateRequired runat="server" Width="127px" MaxLength="10"></asp:textbox></td></tr>
  <tr>
    <td noWrap align=left width=205>Other System(s) 
      Affected:</td>
    <td noWrap align=left colSpan=3><asp:textbox id=OtherSystemAffected runat="server" width="456px"></asp:textbox></td></tr>
  <tr>
    <td vAlign=middle noWrap align=left width=205 
      >Priority of Request:</td>
    <td vAlign=middle noWrap align=left colSpan=3><asp:radiobuttonlist id=PriorityOfRequest runat="server"></asp:radiobuttonlist></td></tr>
  <tr>
    <td noWrap align=left width=205>Referred&nbsp;by:</td>
    <td noWrap align=left width=225><asp:dropdownlist id=ReferredBy runat="server" width="208px"></asp:dropdownlist></td>
    <td noWrap align=right>Division:&nbsp;</td>
    <td noWrap align=left><asp:textbox id=Division runat="server" Width="127px"></asp:textbox></td></tr>
  <tr>
    <td noWrap align=left width=205>Email Address:</td>
    <td noWrap align=left width=225><asp:textbox id=EmailAddress runat="server" width="208px" onprerender="EmailAddress_load" ondatabinding="Page_Load"></asp:textbox></td>
    <td noWrap align=right>Phone:&nbsp;</td>
    <td noWrap align=left><asp:textbox id=Phone runat="server" Width="127px"></asp:textbox></td></tr>
  <tr>
    <td noWrap align=left width=205>Program/Report 
No.:</td>
    <td noWrap align=left width=225><asp:textbox id=ProgramReportNumber runat="server" width="208px"></asp:textbox></td>
    <td noWrap align=left colSpan=2><asp:radiobuttonlist id=Frequency runat="server" Style="Width:auto" repeatdirection="Horizontal"></asp:radiobuttonlist>&nbsp;&nbsp;<asp:textbox id=c_yr runat="server" Width="96px"></asp:textbox></td></tr>
  <tr>
    <td noWrap align=left width=205>FNS Form(s):</td>
    <td noWrap align=left colSpan=3><asp:textbox id=FNSforms runat="server" width="456px"></asp:textbox></td></tr>
  <tr>
    <td noWrap align=left width=205>Data Element(s):</td>
    <td noWrap align=left colSpan=3><asp:textbox id=DataElements runat="server" width="456px" rows="2" textmode="Multiline" name="DataElements" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td></tr>
  <tr>
    <td noWrap align=left width=205>Source Document:</td>
    <td noWrap align=left colSpan=3><asp:textbox id=SourceDocument runat="server" width="456px" rows="2" textmode="Multiline" name="SourceDocument" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td></tr>
  <tr>
    <td noWrap align=left width=205>Brief Summary:</td>
    <td noWrap align=left colSpan=3><asp:textbox id=BriefSummary runat="server" width="456px" rows="1" name="BriefSummary" Font-Names="Arial" TextMode="MultiLine" style ="white-space: pre-wrap; "></asp:textbox></td></tr>
  <tr>
    <td noWrap align=left width=205>Details:</td>
    <td noWrap align=left colSpan=3><asp:textbox id=Details runat="server" width="456px" rows="3" textmode="Multiline" name="Details" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td></tr>
  <tr>
    <td noWrap align=left width=205>Attachment:</td>
    <td noWrap align=left colSpan=3><input 
      id=txtFileContents type=file size=56 name=txtFileContents 
       runat="server"></td></tr>
  <tr>
    <td noWrap align=left width=205><asp:hyperlink id=Attachment_Hyperlink runat="server" visible="False" navigateurl="CerList.aspx" target="_new">View Attachment</asp:hyperlink></td>
    <td noWrap align=left colSpan=3></td></tr>
  <tr>
    <td noWrap align=left width=205>&nbsp;</td>
    <td noWrap align=left colSpan=3></td></tr>
  <tr>
    <td colspan=4>
    <table width=100>
		<tr>
			<td valign=top align=left><asp:button id=Submit runat="server" text="Submit" onclick="Submit_Click"></asp:button></td>
			<td>&nbsp;&nbsp;</td>
			<td><asp:label id=lblMessage runat="server" Width="576px"></asp:label></td>
		</tr>
    </table></td>
  <tr>
    <td noWrap align=left width=205><INPUT 
      id=hiddenMessage type=hidden name=hiddenMessage runat="server" 
      ></td>
    <td noWrap align=left colSpan=3></td></tr></tbody></table></form><ndb8:footer id=Footer runat="server"></ndb8:footer>
<script language=javascript>
function validateLength(oSrc, args)
{	args.IsValid = (args.Value.length < 21);
}
function ErrorTextLength(oSrc, args)
{	args.IsValid = (args.Value.length < 201);
}
function NotestTextLength(oSrc, args)
{	args.IsValid = (args.Value.length < 2001);
}
function check_email(){
var email = document.form1.c_email.value;
	if(email.length==0){
		alert["Please enter an USDA email account, so that we can respond to you. Thanks"];
		return false;
	}//end if
	
}
function back_main(vst_url)
{
	top.location.href = vst_url;
}
function goto_menu(vst_url_menu){
	top.location.href = vst_url_menu;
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
function IsDate(dateStr) {
  var datePat = /^(\d{1,2})(\/|-)(\d{1,2})(\/|-)(\d{4})$/;
  var matchArray = dateStr.match(datePat);

  if (matchArray == null) 
     return false;

   month = matchArray[1];
   day = matchArray[3];
   year = matchArray[5];

   if (month < 1 || month > 12) {
      return false;
   }

   if (day < 1 || day > 31) {
      return false;
   }

   if ((month==4 || month==6 || month==9 || month==11) && day==31) {
      return false;
   }

   if (month == 2) {
      var isleap = (year % 4 == 0 && (year % 100 != 0 || year % 400 == 0));
      if (day > 29 || (day==29 && !isleap)) {
         return false;
      }
   }
    
   return true;
}
function IsEmail(emailAddress) {
   var re = /^(([^<>()[\]\\.,;:\s@\"]+(\.[^<>()[\]\\.,;:\s@\"]+)*)|(\".+\"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/
   return re.test(emailAddress);
}
function IsNumeric(sText)
{
   var ValidChars = "0123456789.";
   var IsNumber=true;
   var Char;

 
   for (i=0; i<sText.length && IsNumber==true; i++) 
      { 
      Char = sText.charAt(i); 
      if (ValidChars.indexOf(Char) == -1) 
         {
         IsNumber = false;
         }
      }
   return IsNumber;
}
function ValidateSubmit(){
   var vSRPCERNo = document.forms.CerAdd.SRPCERNo;
   var vPreviousCERNo = document.forms.CerAdd.PreviousCERNo;
   var vDateRequired = document.forms.CerAdd.DateRequired;
   var vEmailAddress = document.forms.CerAdd.EmailAddress;
   var vBriefSummary = document.forms.CerAdd.BriefSummary;
   var vYear = document.forms.CerAdd.c_yr;

   if (!IsNumeric(vSRPCERNo.value)){
      alert("SRP CR No. must be numeric.");
      vSRPCERNo.select();
      vSRPCERNo.focus();
      return false;
   }
   
   if (!IsNumeric(vPreviousCERNo.value)){
      alert("Previous CR No. must be numeric.");
      vPreviousCERNo.select();
      vPreviousCERNo.focus();
      return false;
   }

   if (Trim(vDateRequired.value) != ""){
      if (!IsDate(vDateRequired.value)){
         alert("Date Required is invalid.\n\nDate Required must be later than today and entered as MM/DD/YYYY.");
		 vDateRequired.select();        
		 vDateRequired.focus();
         return false;
      }
      var today = new Date();
      today.setHours(0,0,0,0);
      var dtDateRequired = new Date(vDateRequired.value);
      if (dtDateRequired <= today){
         alert("Date Required must be later than today.");
		 this.CerAdd.DateRequired.select();        
		 this.CerAdd.DateRequired.focus();
         return false;
      }   
   }      
   
   if (Trim(vEmailAddress.value) == '') {
      alert("Please enter Email Address.");
      vEmailAddress.select();
      vEmailAddress.focus();
      return false;
   }
   if (!IsEmail(vEmailAddress.value)){
      alert("Invalid Email Address.");
      vEmailAddress.select();
      vEmailAddress.focus();
      return false;
   }
   
   if (Trim(vBriefSummary.value) == '') {
      alert("Please enter a brief summary for this CR.");
      vBriefSummary.select();
      vBriefSummary.focus();
      return false;
   }
   
   return true;
}	

var vMessage = document.forms.CerAdd.hiddenMessage;
if (vMessage.value != ""){
   alert(vMessage.value);
   vMessage.value = "";
}
</script>

