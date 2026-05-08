<%@ Page language="c#" Codebehind="UpdateBudget.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.UpdateBudget" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<LINK href="../stylesheets/default.css" type="text/css" rel="stylesheet">
	<ndb8:tabmenu id="TabMenu" title="Budget Update" tabid="11" runat="server"></ndb8:tabmenu>
	<ndb8:header id="Header" title="Budget Update" runat="server"></ndb8:header>
	<script language="javascript">
function setupCells() {
	var all = document.getElementsByTagName("input");
	var el;
	for (var i = 0; i < all.length; i++) {
		el = all[i];
		el.id = el.name;
		if (el.name.substring(0, 4) == "Data") {
			el.value = formatNumber(el.previousSibling.value);
		}
	}
}

function unformatCell(o) {
	o.value = o.previousSibling.value;
	o.select();
}

function formatCell(o) {
	if (o.value.length > 0 && isNaN(o.value)) {
		alert("Please enter a number!");
		o.focus();
		o.select();
	} else {
		if (o.value.length == 0) {
			o.previousSibling.value = "";
		} else {
			//o.previousSibling.value = Math.floor(o.value).toString();
			o.previousSibling.value = o.value;
			o.value = formatNumber(o.value);
		}
	}
}

function formatNumber(num) {
    if (num.length == 0) return "";
	if (isNaN(num)) return "";
	var numFlag;
	if (num < 0){numFlag = 1;}
	num = Math.abs(num);
	dotnum = Math.floor(num*10 - Math.floor(num)*10);
	num = Math.floor(num*100+0.50000000001);
	num = Math.floor(num/100).toString();
	for (var i =0; i < Math.floor((num.length-(1+i))/3); i++)
	num = num.substring(0,num.length-(4*i+3))+','+num.substring(num.length-(4*i+3));
	if (dotnum != 0){
		num = num + '.' + dotnum;
	}
	if (numFlag == 1) {num = '-' + num;}
	return num;
}

function confirmupdate(){
//return confirm("Are you sure you want to update?");	//CER 1488 comment out
	var proceed = true;	//if there is any conflict for FY data and month/quarter data
	
	if (confirm("Are you sure you want to update?"))
	{
		var budgetType = document.getElementsByTagName("h1")[0];	//get Header element
		
		if(budgetType.innerHTML.indexOf("Administrative Grant") == -1)
			return proceed;
	
		var innertable = document.getElementById("tblBudget");
		var totalRows = innertable.childNodes.item(0).childNodes.length - 1;
//		if (innertable.childNodes.item(0).childNodes.length == 0)
//            var totalColumns =0;
//        else
		    var totalColumns = innertable.childNodes.item(0).childNodes.item(0).childNodes.length;
		var totalAgency = totalRows / 13;
		var agencyDataFlag = false;	//if any month within the agency has data set it to true
		var boxValue = "";
		
		for (var column = 2; column < totalColumns; column++)
		{
			agencyDataFlag = false;
			
			for (var row = 1; row <= totalRows; row++)	
			{
				boxValue = innertable.childNodes.item(0).childNodes.item(row).childNodes.item(column).childNodes.item(1).value;
				//if((boxValue != "") && ((row % 13) != 0))
				if((boxValue != "") && (boxValue != 0) && ((row % 13) != 0))
					agencyDataFlag = true;
				if ((row % 13) == 0)	
				{
					//if (agencyDataFlag && (boxValue != ""))
					if (agencyDataFlag && (boxValue != "") && (boxValue != 0))
					{
						proceed = false;
						break;
					}
					agencyDataFlag = false;
				}
			}
		}

		if (!proceed)
			alert("   FY data is conflicted with month/quarter data! \nFY Data cannot coexisted with month/quarter data! \n                       Please re-input!");
	}
	else
		proceed = false;

	return proceed;
}

function blockEnter(e) {
	var all = document.getElementsByTagName("input");
	var el;
	for (var i = 0; i < all.length; i++) {
		el = all[i];
		el.id = el.name;
		if (event.keyCode == 13 && el.name.substring(0, 4) == "Data") {
			el.blur();
		}
	}
}
	</script>
	<form id="Form1" method="post" runat="server">
		<asp:Label id="lblNoActive" runat="server" Visible="False">
			<FONT color='#ff0000' size='2'><Strong>No active agency for selected time period.</Strong></FONT>
		</asp:Label>
		<P></P>
		<table id="TableBudget" cellSpacing="0" cellPadding="0" align="left" border="0">
			<colgroup>
				<col width="10">
					<col>
			</colgroup>
			<tr vAlign="top" height="40">
				<td width="4" height="34"></td>
				<td><asp:table id="tblBudget" runat="server"></asp:table></td>
			</tr>
			<tr vAlign="top" align="center" height="50">
				<td width="4"></td>
				<td vAlign="middle"><asp:button id="BudgetUpdate" runat="server" CssClass="ndbButton" Text="Update" onclick="BudgetUpdate_Click"></asp:button></td>
			</tr>
			<tr vAlign="middle" align="center" height="10">
				<td width="4"></td>
				<td><FONT color="#ff0000">*</FONT> Pending Data Process</td>
			</tr>
			<tr vAlign="middle" align="center" height="10">
				<td width="4"></td>
				<td><FONT color="#ffcc00">*</FONT> System Estimate</td>
			</tr>
			<tr vAlign="middle" align="center" height="10">
				<td width="4"></td>
				<td><FONT color="#009900">*</FONT> User Estimate</td>
			</tr>
			<tr vAlign="middle" align="center" height="10">
				<td width="4"></td>
				<td><FONT color="#0000ff">*</FONT> System and User Estimate</td>
			</tr>
		</table>
		<INPUT id="hiddenMessage" type="hidden" name="hiddenMessage" runat="server">
	</form>
	<script type="text/javascript">
setupCells();

var vMessage = document.Form1.hiddenMessage;
if (vMessage.value.length > 0){
	alert(vMessage.value);
	vMessage.value = "";
}
	</script>
	<ndb8:footer id="Footer" runat="server"></ndb8:footer>
	<P></P>
