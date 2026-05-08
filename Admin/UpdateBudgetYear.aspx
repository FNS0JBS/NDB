<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="UpdateBudgetYear.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.UpdateBudgetYear" %>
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
			o.previousSibling.value = Math.floor(o.value).toString();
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
	//dotnum = Math.floor(num*10 - Math.floor(num)*10);
	num = Math.floor(num*100+0.50000000001);
	num = Math.floor(num/100).toString();
	for (var i =0; i < Math.floor((num.length-(1+i))/3); i++)
	num = num.substring(0,num.length-(4*i+3))+','+num.substring(num.length-(4*i+3));
	//if (dotnum != 0){num = num + '.' + dotnum;}
	if (numFlag == 1) {num = '-' + num;}
	return num;
}

function initialChange(obj) {
	
	if (obj.value.length > 0 && isNaN(obj.value)) {
		alert("Please enter a number!");
		obj.focus();
		obj.select();
	}
	else {
		var f = document.Form1;
		//alert();
		obj.previousSibling.value = Math.floor(obj.value).toString();
		//if (f.Data0.value.length == 0 && f.Data1.value.length == 0 && f.Data3.value.length == 0 && f.Data4.value.length == 0 && f.Data6.value.length == 0 && f.Data7.value.length == 0 && f.Data9.value.length == 0 && f.Data10.value.length == 0){	
		if (document.Form1.txtType.value == "Q"){
			f.hiddenData2.value = obj.value;
			f.hiddenData5.value = obj.value;
			f.hiddenData8.value = obj.value;
			f.hiddenData11.value = f.hiddenTotal.value - obj.value*3;
		}
		else{
			var all = document.getElementsByTagName("input");
			var el;
			for (var i = 0; i < all.length; i++) {
				el = all[i];
				el.id = el.name;
				if (el.name.substring(0, 10) == "hiddenData") {
					el.value = obj.value;
				}
			}
			f.hiddenData11.value = f.hiddenTotal.value - obj.value * 11;
		}
		f.hiddenLast.value = f.hiddenData11.value;
		setupCells();
	}
}

function totalChange(obj){

	if (obj.value.length > 0 && isNaN(obj.value)) {
		alert("Please enter a number!");
		obj.focus();
		obj.select();
	}
	else {
		var f = document.Form1;
		obj.previousSibling.value = Math.floor(obj.value).toString();
		//if (f.Data0.value.length == 0 && f.Data1.value.length == 0 && f.Data3.value.length == 0 && f.Data4.value.length == 0 && f.Data6.value.length == 0 && f.Data7.value.length == 0 && f.Data9.value.length == 0 && f.Data10.value.length == 0){	
		if (document.Form1.txtType.value == "Q"){
			f.hiddenInitial.value = Math.floor(obj.value/4);
			f.hiddenData2.value = f.hiddenInitial.value;
			f.hiddenData5.value = f.hiddenInitial.value;
			f.hiddenData8.value = f.hiddenInitial.value;
			f.hiddenData11.value = obj.value - f.hiddenInitial.value*3;
		}
		else{
			var all = document.getElementsByTagName("input");
			var el;
			f.hiddenInitial.value = Math.floor(obj.value/12);
			for (var i = 0; i < all.length; i++) {
				el = all[i];
				el.id = el.name;
				if (el.name.substring(0, 10) == "hiddenData") {
					el.value = f.hiddenInitial.value;
				}
			}
			f.hiddenData11.value = f.hiddenTotal.value - f.hiddenInitial.value*11;
		}
		f.hiddenLast.value = f.hiddenData11.value;
		setupCells();
	}
}

function confirmupdate(){
return confirm("Are you sure you want to update?");
}

function blockEnter(e) {
	//var keyChar = String.fromCharCode(event.keyCode);
	if (event.keyCode == 13) {
		document.Form1.DataInitial.blur();
	}
}

function blockEnter1(e) {
	if (event.keyCode == 13) {
		document.Form1.DataTotal.blur();
	}
}
//document.onkeypress = blockEnter;
	</script>
	<form id="Form1" method="post" runat="server">
		<table id="Table1" cellSpacing="0" cellPadding="0" width="560" border="0">
			<colgroup>
				<col width="30">
					<col width="90">
						<col width="155">
							<col width="50">
								<col width="80">
									<col width="155">
			</colgroup>
			<TBODY>
				<tr vAlign="middle" align="left" height="26">
					<td width="29"></td>
					<td colspan="5">
						<asp:Label id="lblElementDesc" runat="server" Font-Bold="True" Font-Size="Larger" ForeColor="Navy"></asp:Label>
					</td>
				</tr>
				<tr vAlign="middle" align="center" height="30">
					<td width="29"></td>
					<td class="H1">
						<P align="left"><STRONG>&nbsp;</STRONG>Prodate</P>
					</td>
					<td>Data</td>
					<td class="H2"></td>
					<td><asp:textbox id="txtType" runat="server" Width="0px" CssClass="Hide" ></asp:textbox></td>
					<td width="168"></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td colSpan="4" rowSpan="12"><asp:table id="TableBudget" runat="server"></asp:table></td>
					<td height="48"></td>
					<td width="168" height="48"></td>
				<tr vAlign="middle" align="left" height="20">
					<td height="20">Initial Period:</td>
					<td width="168" height="20"><asp:textbox id="hiddenInitial" runat="server" Width="0px" CssClass="Hide" ></asp:textbox><asp:textbox onkeypress="blockEnter()" id="DataInitial" onblur="initialChange(this)" onfocus="unformatCell(this)"
							runat="server" Width="155px" CssClass="ndbTextBoxNumber"></asp:textbox></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td></td>
					<td width="168"></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td>Last Period:</td>
					<td width="168"><asp:textbox id="hiddenLast" runat="server" Width="0px" CssClass="Hide" ></asp:textbox><asp:textbox id="DataLast" runat="server" Width="155px" CssClass="ndbTextBoxNumber" ReadOnly="True" OnTextChanged="DataLast_TextChanged"></asp:textbox></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td height="20"></td>
					<td width="168" height="20"></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td height="21">Total:</td>
					<td width="168" height="21"><asp:textbox id="hiddenTotal" runat="server" Width="0px" CssClass="Hide" ></asp:textbox><asp:textbox onkeypress="blockEnter1()" id="DataTotal" onblur="totalChange(this)" onfocus="unformatCell(this)"
							runat="server" Width="155px" CssClass="ndbTextBoxNumber" OnTextChanged="DataTotal_TextChanged"></asp:textbox></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td height="21"></td>
					<td width="168" height="21"></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td height="22"></td>
					<td width="168" height="22"></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td height="20"></td>
					<td width="168" height="20"></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td></td>
					<td width="168"></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td></td>
					<td width="168"></td>
				</tr>
				<tr vAlign="middle" align="left" height="20">
					<td height="19"></td>
					<td width="168" height="19"><asp:button id="BudgetAdd" onclick="BudgetAdd_Click" runat="server" CssClass="ndbButton" Text="Update"></asp:button></td>
				</tr>
				<tr vAlign="middle" align="center" height="20">
					<td width="29"></td>
					<td width="527" colSpan="5"></td>
				</tr>
				<tr vAlign="middle" align="center" height="10">
					<td width="29"></td>
					<td width="527" colSpan="5"><FONT color="#ff0000">*</FONT><FONT color="#000000"> Pending 
							Data Process </FONT>
					</td>
				</tr>
				<tr vAlign="middle" align="center" height="10">
					<td width="29"></td>
					<td width="527" colSpan="5"><FONT color="#ffcc00">*</FONT> System Estimate
					</td>
				</tr>
				<tr vAlign="middle" align="center" height="10">
					<td width="29"></td>
					<td width="527" colSpan="5"><FONT color="#009900">*</FONT> User Estimate
					</td>
				</tr>
				<tr vAlign="middle" align="center" height="10">
					<td width="29" height="14"></td>
					<td width="527" colSpan="5" height="14"><FONT color="#0000ff">*</FONT> System and 
						User Estimate
					</td>
				</tr>
			</TBODY>
		</table>
		<INPUT id="hiddenMessage" type="hidden" runat="server">
	</form>
	<script type="text/javascript">
setupCells();

var vMessage = document.Form1.hiddenMessage;
if (vMessage.value.length > 0){
	alert(vMessage.value);
	vMessage.value = "";
}

	</script>
	<ndb8:footer id="Footer" runat="server"></ndb8:footer></TD></TR></TBODY></TABLE></FORM>
