<%@ Page language="c#" Codebehind="UpdateDB.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.UpdateDB" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<ndb8:tabmenu id="TabMenu" title="Gate Control" tabid="11" runat="server"></ndb8:tabmenu>
<ndb8:header id="Header" title="Gate Control" runat="server"></ndb8:header>
<form id="FormUpdateDB" method="post" runat="server">
	<table>
		<tr>
			<td>
				<table>
                    <tr height="20"></tr>
					<tr>
						<td><b>Nightly Load</b> (Check to disable)</td>
						<td>&nbsp;</td>
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td>
				<table>
					<tr>
						<td align="left" Width="80%">
						<input id="chk_Gate" type="checkbox" onclick = 'return checkAll();'>Check here to close the gates for all forms, to prevent the loading of Preload from the Internal-Use database.
						</td><td/>
						
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td>
				<table>
					<tr>
						<td>
							<table style="border-top: 1px solid #F0F0F0; border-left: 1px solid #F0F0F0; border-right: 1px solid #A0A0A0;border-bottom: 1px solid #A0A0A0;">
								<tr>
									<td vAlign="top" style="height:100%;border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;">
									  <table id = "SNAP" >
                                      <td align="left" Width="80%">
						            <input id="chk_GateSNAP" type="checkbox" onclick = 'return checkSNAP();'>Close all SNAP gates
						               </td>
										<asp:placeholder runat="server" enableviewstate="false" id="gatesCol1" />
									  </table>
									</td>
									<td vAlign="top" style="height:100%;border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;">
										<table id = "CN" >
                                         <td align="left" Width="80%">
						            <input id="chk_GateCN" type="checkbox" onclick = 'return checkCN();'>Close all CN gates (CN, FS)
						               </td>
										<asp:placeholder runat="server" enableviewstate="false" id="gatesCol3" />
										</table>
									</td>
									<td vAlign="top" style="height:100%;border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;">
										<table id = "FD" >
                                         <td align="left" Width="80%">
						            <input id="chk_GateFD" type="checkbox" onclick = 'return checkFD();'>Close all FD gates (CSFP, FD, FDPIR, TEFAP)
						               </td>
										<asp:placeholder runat="server" enableviewstate="false" id="gatesCol2" />
										</table>
									</td>
                                    <td vAlign="top" style="height:100%;border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;">
									  <table id = "WIC" >
                                         <td align="left" Width="80%">
						            <input id="chk_GateWIC" type="checkbox" onclick = 'return checkWIC();'>Close all WIC gates
						               </td>
									    <asp:placeholder runat="server" enableviewstate="false" id="gatesCol4" />
                                     </table>
                                     <td vAlign="top" style="height:100%;border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;">
									  <table id = "S-EBT" >
                                         <td align="left" Width="80%">
						            <input id="chk_GateSEBT" type="checkbox" onclick = 'return checkSEBT();'>Close all S-EBT gates
						               </td>
										<asp:placeholder runat="server" enableviewstate="false" id="gatesCol5" />
									  </table>
									</td>
								</tr>
							</table>
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td>
				<table>
					<tr>
						<td><asp:button id="ButtonProcess" runat="server" cssclass="ndbButton" text="Submit" OnClick="ButtonProcess_Click"></asp:button></td>
						<td>&nbsp;&nbsp;&nbsp;&nbsp;</td>
						<td><asp:button id="ButtonCancel" runat="server" cssclass="ndbButton" text="Cancel" OnClick="ButtonCancel_Click"></asp:button></td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
</form>

<script type="text/javascript">



    function checkAll()
    {
	 var ctrl;
	 var isChecked = document.getElementById('chk_Gate').checked;
	 var frm = document.forms[0];

	 for (i = 0; i < frm.elements.length; i++)
        {
	        if (frm.elements[i].type == "checkbox")
                {
					frm.elements[i].checked = isChecked;
                }
         }
    }

    function checkSNAP() 
    {
        var ctrl;
        var isChecked = document.getElementById('chk_GateSNAP').checked;
        var table = document.getElementById('SNAP');
        var cells = table.getElementsByTagName('input');
        for (i = 0; i < cells.length; i++) 
            cells[i].checked = isChecked;
    }

    function checkFD() {
        var ctrl;
        var isChecked = document.getElementById('chk_GateFD').checked;
        var table = document.getElementById('FD');
        var cells = table.getElementsByTagName('input');
        for (i = 0; i < cells.length; i++)
            cells[i].checked = isChecked;
    }

    function checkCN() {
        var ctrl;
        var isChecked = document.getElementById('chk_GateCN').checked;
        var table = document.getElementById('CN');
        var cells = table.getElementsByTagName('input');
        for (i = 0; i < cells.length; i++)
            cells[i].checked = isChecked;
    }

    function checkWIC() {
        var ctrl;
        var isChecked = document.getElementById('chk_GateWIC').checked;
        var table = document.getElementById('WIC');
        var cells = table.getElementsByTagName('input');
        for (i = 0; i < cells.length; i++)
            cells[i].checked = isChecked;
    }
	
    function checkSEBT() {
        var ctrl;
        var isChecked = document.getElementById('chk_GateSEBT').checked;
        var table = document.getElementById('S-EBT');
        var cells = table.getElementsByTagName('input');
        for (i = 0; i < cells.length; i++)
            cells[i].checked = isChecked;
    }

	function crossCheck(ctrl1, ctrl2){
	  var isChecked = document.getElementById(ctrl1).checked;
		document.getElementById(ctrl2).checked = isChecked;
	}
	


</script>
<ndb8:footer id="Footer" runat="server" />
