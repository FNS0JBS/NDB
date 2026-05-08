<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="CannedReport425List.aspx.cs" Inherits="Ndb8.Web.Ndb.CannedReport425List" %>

<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>

<ndb8:tabmenu id="TabMenu" title="SF-425 Canned Report List" tabid="6" runat="server"></ndb8:tabmenu>
<ndb8:header id="Header" title="SF-425 Canned Report List" runat="server"></ndb8:header>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
<LINK href="../stylesheets/tabpane.css" type="text/css" rel="stylesheet">
<script src="../scripts/tabpane.js" type="text/javascript"></script>

<script type="text/javascript">

    function showList(mainProgram,link) {

        //this menu was already clicked, do nothing.
        if ($('span.' + mainProgram).hasClass('noclick')){
            return;
        }
        //only show the programs of the selected main program.
        $('#tbReportList tbody tr').css("visibility", function () {
            if (this.className == mainProgram) return 'visible';
            return 'collapse';
        });
        //Reset the scroll position back.
        document.getElementById('reportList').scrollTop = 0;

        //reset all the - to +
        $('span.mainProgram').text(function () {
            return ($(this).text().replace('-', '+'));
        });

        link.innerHTML = link.innerHTML.replace('+', '-');

        //reset buttons - if selected last time - reset to clickable. if selected this time - set to not clickable.
        $('span.mainProgram').toggleClass(function (index, currentClass) {

            //button clicked this time or previously clicked. toggle the class, else remain the same.
            if ($(this).hasClass(mainProgram)||$(this).hasClass('noclick')) {
                //console.log("clicked. current class of " + index + ":" + currentClass);
                return ('clickable noclick');   

                //toggleClass('A B') - (if A exists, remove A, else add A, same as B. if B exists, remove B else add B).
                //so in our case is, for button clicked last time - remove 'noclick' and add 'clickable'. and
                //for button clicked this time - remove 'clickable' add 'noclick'
            }
            else return '';
        });


        
        
    }
    function searchList() {
        var keyword = $('#txtKeyword').val().toLowerCase();
        //if programId or description has the keyword, show the row.
        $('#tbReportList tbody tr').css("visibility", function () {

            var programId = $(this).children("td:nth(0)").text();
            var desc = $(this).children("td:nth(1)").text();
            
            if (programId.toLowerCase().indexOf(keyword) >= 0 || desc.toLowerCase().indexOf(keyword)>=0)
                return 'visible';

            return 'collapse';
        });
        //Reset the scroll position back.
        document.getElementById('reportList').scrollTop = 0;
        //reset menu to all clickable
        resetMenu();
    }

    function resetMenu() {
        $('span.mainProgram').text(function () {
            return ($(this).text().replace('-', '+'));
        });
        $('span.mainProgram').toggleClass(function (index, currentClass) {
            //if this button is not clickable, then toggle it to be clickable.
            if ($(this).hasClass('noclick')) {
                return 'clickable noclick'; 
            }
            else return '';
        });
    }
    
    $(document).ready(function () {
        //exand the CN program by default.
        showList('CN', document.getElementsByClassName('mainProgram')[0]);
    });

</script>
<style>

    #tbReportList{
        border-collapse:collapse;
        
    }
    #tbReportList th{
        border-bottom: 2px solid black;
        text-align:left;
    }

    #tbReportList tr{
        cursor: pointer;
    }    
    #tbReportList tr td {
        border-bottom: 1px solid gray;
        padding: 2px;
    }
    #tbReportList tr:nth-child(2n){
        background-color: #EFFFFF;
    }
    #tbReportList tr td:first-child{
        font-weight: bold;
    }
    span.mainProgram{
        font-size:12px;
        margin:4px 1px 2px 1px;
        font-weight:bold;
        cursor:pointer;
        padding: 2px;
        border: 1px solid gray;
        display: block;
        float: left;
        text-align:center;
    }

    span.clickable{
        cursor: pointer;
        font-weight: bold;
        background-color: inherit;
    }
    span.noclick{
        cursor:default;
        font-weight: normal;
        background-color: lightgray;
    }

</style>

<div style="width:100%; margin:20px; font-size:12px; padding-top: 10px 10px 5px 10px; border-bottom: 2px solid black;">
    <span class="mainProgram CN clickable" style="width:120px" onclick="showList('CN',this)">+Child Nutrition</span>
    <span class="mainProgram FD clickable" style="width:150px" onclick="showList('FD',this)">+Food Distribution</span>
    <span class="mainProgram SNAP clickable" style="width:80px" onclick="showList('SNAP',this)">+SNAP</span>
    <span class="mainProgram FS clickable" style="width:100px" onclick="showList('FS',this)">+Food Safety</span>
    <span class="mainProgram WIC clickable"style="width:80px" onclick="showList('WIC',this)">+WIC</span>
    <span>&nbsp;Keyword Search:
    <input id="txtKeyword" type="text" onkeyup="searchList()" />
        <input type="button" value="Search" onclick="searchList()" />
    </span>
</div>
<div id="reportList" style="width:30%; height: 70%; overflow-y:scroll; float:left; padding:10px; margin:0 5px 5px 5px; clear:both">
    <asp:label id="reportListHtml" runat="server" text=""></asp:label>
</div>
<div style="width:60%; height:70%; float:left; margin-left:20px;">
    <iframe style="width:100%; height: 100%;" src="samples/425CannedReportSample.htm" />

</div>
