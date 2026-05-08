/*
 * Ndb.GetReportCriteria
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb/GetReportCriteria.aspx.cs 2     10/07/13 10:16a Szheng $
 */

using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Text;

using Ndb8.Common;
using Ndb8.Business;

namespace Ndb8.Web.Ndb
{
    /// <summary>
    /// Summary description for GetReportCriteria.
    /// </summary>
    public partial class GetReportCriteria : NdbPageBase
    {

        //protected System.Web.UI.WebControls.TextBox txtTime, txtLocation, txtElement;
        protected System.Web.UI.HtmlControls.HtmlButton GetRawData;
        protected System.Web.UI.WebControls.Button ButtonReport;
        protected System.Web.UI.WebControls.Button ButtonSave;

        protected string locationTab, locationTree, locationGroup, locationHead;
        protected string timeTab, timeTree, timeGroup, timeHead;
        protected string elementTab, elementTree, elementFormTree, elementGroup, elementHead;
        protected string programTab, programTree, programGroup;
        protected string reportIdCookie, addCriterias;
        protected string tc;
        protected string py;

        //protected NdbReportCriteria report;
        protected NdbReportSpecification report;

        protected string ratioHead;
        protected string update366Atime;
        //protected string update366ADRtime;

        protected string updatePIDBtime;
        protected string chk366A; //CR 1727
        protected string chkPIDB;
        protected string fiscalFYQHead;


        HttpContext context = HttpContext.Current;

        private const string CACHE_LOCATIONTREE = "locationTree";
        private const string CACHE_TIMETREE = "timeTree";
        private const string CACHE_ELEMENTTREE = "elementTree";
        private const string CACHE_ELEMENTTREE_PROGRAM = "elementTreeProgram";
        private const string CACHE_ELEMENTTREE_FORM = "elementTreeForm";

        private const string TREE_TARGET_TIME = "timeGroup";
        private const string TREE_TARGET_LOCATION = "locationGroup";
        private const string TREE_TARGET_ELEMENT = "elementGroup";
        private const string TREE_TARGET_PROGRAM = "programGroup";

        protected string SS2RawDataButton = "";

        Lookup ui = new Lookup();

        protected void Page_Load(object sender, System.EventArgs e)
        {

            //handle Get SS2 button visibility, hide it when selected other than SS2	
            if (Request.QueryString["r"].Equals("SS2"))
                SS2RawDataButton = "<input class=\"ndbButton\" id=\"GetRawData\" title=\"Get SS2 Raw Data\" accesskey=\"E\" onclick=\"getReport('SS2');\" type=\"button\" value=\"Get Raw Data\">";
            else
                SS2RawDataButton = "";


            if (IsSignIn)
            {
                //CR 1727
                ReportIdMG.Value = Request.QueryString["r"].ToUpper();
                if (IsPostBack)
                {

                    
                    //Test
                    //Server.Transfer("GetReport.aspx", true);

                    Session["TimeIn"] = Request.Form["txtTime"].ToString();
                    Session["LocationIn"] = Request.Form["txtLocation"].ToString();
                    Session["ElementList"] = Request.Form["txtElement"].ToString();

                    if (Request.Form["inputRatio"] != null)
                        Session["RatioIn"] = Request.Form["inputRatio"].ToString();
                    else
                        Session["RatioIn"] = "";

                    if (Request.Form["txtAction"].ToString() == "SS2")
                        Session["SS2RawData"] = "true";
                    else
                        Session["SS2RawData"] = "false";

                    //CR 1727
                    if (Request.Form["selectFiscalYear"] != null)
                        Session["FiscalYear"] = Request.Form["selectFiscalYear"].ToString();
                    else
                        Session["FiscalYear"] = "";

                    if (Request.Form["selectQuarter"] != null)
                        Session["FiscalQuarter"] = Request.Form["selectQuarter"].ToString();
                    else
                        Session["FiscalQuarter"] = "";

                    if (Request.Form["timeList"] != null)
                    {
                        string timeList = Request.Form["timeList"];
                        Session["FiscalYear"] = timeList.Substring(0, 4);
                        Session["FiscalQuarter"] = timeList.Substring(timeList.IndexOf('Q') + 1, 1);
                    }

                    //Response.Redirect("GetReport.aspx?db=internal&r=SC1");
                    if (Request.Form["txtAction"].ToString() == "S")
                        Response.Redirect("SaveReport.aspx?db=" + ((Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString()) + "&r=" + Request.QueryString["r"]);
                    else
                    {
                        if (Request.QueryString["r"].ToUpper().StartsWith("NDBMG"))
                            Response.Redirect("GetOfficeWriterReport.aspx?db=" + ((Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString()) + "&r=" + Request.QueryString["r"]);

                        Response.Redirect("GetReport.aspx?db=" + ((Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString()) + "&r=" + Request.QueryString["r"]);

                    }
                }
                else
                {
                    //string databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
                    //string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
                    string databaseName = "";
                    if (Session["databaseName"] != null)
                        databaseName = Session["databaseName"].ToString();
                    else if (Request.QueryString["db"] != null)
                    {
                        /*
                         * If Session["databaseName"] is null at this point, 
                         * then we are returning to this page after a session timeout and
                         * user has re-logged in from the SignIn page.
                         * We need to re-initialize the database variables.
                         */
                        databaseName = Request.QueryString["db"].ToUpper();
                        Session["databaseName"] = databaseName;
                    }
                    else
                    {
                        /*
                         * Default to the Public Use database.
                         * Do NOT default to the Analysis database; many users do not
                         * have access privilege to Analysis.
                         */
                        databaseName = NdbConstant.DB_PUBLIC;
                    }

                    
                    string reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
                    reportIdCookie = reportId;// used to test if need to retrieve the cookie
                    

                    //CR 2198 added
                    if ((reportId == "SF6KDADMIN") || (reportId == "KDALLADMIN"))
                    {
                        databaseName = "Preload";
                        Session["databaseName"] = databaseName;
                    }
                    if(!(
                        reportIdCookie.Equals("KD1AllFY") || reportIdCookie.Equals("KD2AllFY") || reportIdCookie.Equals("KD3AllFY") ||
                        reportIdCookie.Equals("KD4AllFY") || reportIdCookie.Equals("KD5AllFY") || reportIdCookie.Equals("KD6AllFY") ||
                        reportIdCookie.Equals("KD7AllFY") || reportIdCookie.Equals("KD8AllFY") || reportIdCookie.Equals("KD9AllFY") ||
                        reportIdCookie.Equals("KD10AllFY") || reportIdCookie.Equals("KD11AllFY") || reportIdCookie.Equals("KD12AllFY") ||
                        reportIdCookie.Equals("KD13aAllFY") || reportIdCookie.Equals("KD13bAllFY") || reportIdCookie.Equals("KD13cAllFY") ||
                        reportIdCookie.Equals("KD13dAllFY") || reportIdCookie.Equals("KD14AllFY") || reportIdCookie.Equals("KD15aAllFY") ||
                        reportIdCookie.Equals("KD15bAllFY") || reportIdCookie.Equals("KD15cAllFY") || reportIdCookie.Equals("KD15dAllFY") ||
                        reportIdCookie.Equals("KD16aAllFY") || reportIdCookie.Equals("KD16bAllFY") || reportIdCookie.Equals("KD17AllFY") ||
                        reportIdCookie.Equals("KD18AllFY") || reportIdCookie.Equals("KD19AllFY") || reportIdCookie.Equals("KD20AllFY") ||
                        reportIdCookie.Equals("KD21AllFY") || reportIdCookie.Equals("KD22AllFY") || reportIdCookie.Equals("KD23AllFY") ||
                        reportIdCookie.Equals("KD25aAllFY") || reportIdCookie.Equals("KD25bAllFY") || reportIdCookie.Equals("KD26AllFY") ||
                        reportIdCookie.Equals("KD27aAllFY") || reportIdCookie.Equals("KD27bAllFY") || reportIdCookie.Equals("KD28AllFY") ||
                        reportIdCookie.Equals("KD29aAllFY") || reportIdCookie.Equals("KD29bAllFY") || reportIdCookie.Equals("KD29cAllFY")||
                        ((reportIdCookie.Length > 5) && reportIdCookie.Substring(0,5).ToUpper().Equals("NDBMG"))
                        ))
                    {

                        chk366A = "<input type=\"checkbox\" id=\"chk366A\" name=\"chk366A\" onclick=\"update366Atime();\">Show SNAP 366A / SNAP - TERR - RELIEF 366ADR Projections";
                        if (ui.GetPIDBPermission(NdbUser.UserId))
                        {

                            chkPIDB = "<input type=\"checkbox\" id=\"chkPIDB\" name=\"chkPIDB\" onclick=\"updatePIDBtime();\">Extend FY1980-1988";
                        }

                    }

                    
                   

                    addCriterias = fillCriteriaScript();

                    SetupPage(databaseName);

                    report = ui.GetNdbReport(reportId);

                    if (report != null)
                    {
                        //CR 2198 added, to keep tab remain on Admin
                        if ((reportId == "SF6KDADMIN") || (reportId == "KDALLADMIN"))
                        {
                            TabMenu.TabId = 11;
                            Header.Title = "Preload Database: ";
                        }

                        TabMenu.Title = report.Description;
                        Header.Title = Header.Title + report.Description;

                        string one = report.ReportId;

                        Header.SubTitle = "<a href=samples/" + one + ".htm target='_blank' class=treeItem>View " + report.Name + " Sample</a>";
                        //reportId\"+.htm+\"
                        //int cutoff = Request["cutoff"] != null ? Convert.ToInt32(Request["cutoff"]) : 200309;
                        int cutoff;
                        if ((databaseName == NdbConstant.DB_ANALYSIS) &&
                            (NdbUser.ShowAnalysisToCurrentMonth()))
                            cutoff = Request["cutoff"] != null ? Convert.ToInt32(Request["cutoff"]) : ui.IncrementCYMonthByTwo(ui.GetNdbCutOffTime(databaseName));
                        else
                        {
                            //CR 2198 update the following 1 line with more lines of code, to get Preload cutoff date
                            //cutoff = Request["cutoff"] != null ? Convert.ToInt32(Request["cutoff"]) : ui.GetNdbCutOffTime(databaseName);
                            if (report.ReportId == "SF6KDADMIN")
                                cutoff = Request["cutoff"] != null ? Convert.ToInt32(Request["cutoff"]) : ui.GetNdbCutOffTime("PRELOAD");
                            else
                                cutoff = Request["cutoff"] != null ? Convert.ToInt32(Request["cutoff"]) : ui.GetNdbCutOffTime(databaseName);
                        }

                        if (report.ReportId.Equals("KD7"))
                        {
                            cutoff = 200409;
                        }

                        
                        /*
                        string timeType = Request["timetype"] != null ? Request["timetype"].ToString() : "YQM";
                        string locationType = Request["locationType"] != null ? Request["locationType"].ToString() : "URSA";

                        string numberTime = Request["numberTime"] != null ? Request["numberTime"].ToString() : "null";
                        string numberLocation = Request["numberLocation"] != null ? Request["numberLocation"].ToString() : "null";
                        string numberElement = Request["numberElement"] != null ? Request["numberElement"].ToString() : "null";

                        numberLocation = "2";
                        numberTime = "1";

                        string reportName = "SC1 Report";
                        */
                        string head1 = "<table cellspacing=0 cellpadding=0 width=100% bgcolor=#6699cc border=0><tr><td><img height=20 alt='left curve' src='../images/left_curve.gif' width=10></td><td align=middle><div class=clsReportCriteriaHead align=center>";
                        string head2 = "</div></td><td align=right><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
                        string head2a = "</div></td><td align=right ><a href=\"javascript:removeAllCriteria(";//<img bgcolor=#6699cc src='../images/buttonDelete.gif' border=0 width=11><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
                        string head2b = ");\" title = 'Delete All Selected Elements'><img  src='../images/buttonDelete2.gif' border=0 valign='middle' width=11></a><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";



                        string head3 = "<table cellspacing=0 cellpadding=1 width=100% bgcolor=#6699cc border=0><tr><td valign=center align=middle><div id='";
                        string head4 = "'></div></td></tr></table><br>";


                        if (report.MinLocation > 0)
                        {
                            locationTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgLocation' src='../images/buttonUncheck.gif' border=0>Location</h2><div id=\"treeLocation\"></div></div>";
                            locationTree = GetLocationTree(report.LocationCriteria);
                            locationHead = head1 + report.MinLocation + ((report.MaxLocation > report.MinLocation) ? " - " + report.MaxLocation : "") + " Location" + ((report.MaxLocation > 1) ? "s" : "") + head2 + head3 + "tableLocation" + head4;
                            //locationGroup = "var locationGroup = new criteriaGroup(\"tableLocation\", 'locationGroup', " + report.MinLocation + "," + report.MaxLocation + ");";
                        }

                        if (report.MinTime > 0)
                        {
                            timeTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgTime' src='../images/buttonUncheck.gif' border=0>Time</h2><div id=\"treeTime\"></div></div>";
                            timeTree = GetTimeTree(report.TimeCriteria, cutoff);
                            timeHead = head1 + report.MinTime + ((report.MaxTime > report.MinTime) ? " - " + report.MaxTime : "") + " Time" + ((report.MaxTime > 1) ? "s" : "") + head2 + head3 + "tableTime" + head4;
                            //timeGroup = "var timeGroup = new criteriaGroup(\"tableTime\", 'timeGroup', " + report.MinTime + "," + report.MaxTime + ", true);";
                        }

                        if (report.MinElement > 0)
                        {
                            elementTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgElement' src='../images/buttonUncheck.gif' border=0>Element</h2><div id=\"treeElement\"></div><div id=\"treeElementForm\"></div></div>";
                            elementTree = GetElementTree();
                            //elementTree = GetElementTreeByProgram();
                            //elementFormTree = GetElementTreeByForm();
                            elementHead = head1 + report.MinElement + ((report.MaxElement > report.MinElement) ? " - " + report.MaxElement : "") + " Element" + ((report.MaxElement > 1) ? "s" : "") + head2a + "elementGroup" + head2b + head3 + "tableElement" + head4;
                            //elementGroup = "var elementGroup = new criteriaGroup(\"tableElement\", 'elementGroup', " + report.MinElement + "," + report.MaxElement + ");";
                        }
                        else
                            elementTree = "var treeElement = null;";


                        if (report.ShowPercentage)
                        {
                            ratioHead = head1 + "1 Ratio" + head2 + head3 + "tableRatio" + "'>";
                            ratioHead += "<table id=" + "ratioTable" + " border=0 cellspacing=0 cellpadding=0 width=100% bgcolor=#eeeee>";
                            ratioHead += "<tr><td valign=center><ul class=clsReportCriteriaBullet><li type=disc><font style='color: #003399'>";
                            ratioHead += "<Input Type=\"text\", name=\"inputRatio\", size = 2, value=\"30\" onBlur= \"ratioCheck()\" style='font-size:100%'></input>" + "%</font></li></ui></td>";
                            ratioHead += "<td valign=center width=15%>";
                            ratioHead += "<img src='../images/1pix.gif' border=0 width=11>&nbsp;&nbsp;";
                            ratioHead += "</td></tr></table>" + "</div></td></tr></table>";
                        }


                        locationGroup = "var locationGroup = new criteriaGroup(\"tableLocation\", 'locationGroup', " + report.MinLocation + "," + report.MaxLocation + ");";
                        timeGroup = "var timeGroup = new criteriaGroup(\"tableTime\", 'timeGroup', " + report.MinTime + "," + report.MaxTime + ", true);";
                        elementGroup = "var elementGroup = new criteriaGroup(\"tableElement\", 'elementGroup', " + report.MinElement + "," + report.MaxElement + ");";

                        /*
                        timeGroup = "var timeGroup = new criteriaGroup(\"tableTime\", " + "null" + ", true);";
                        locationGroup = "var locationGroup = new criteriaGroup(\"tableLocation\", " + "null" + ");";
                        elementGroup = "var elementGroup = new criteriaGroup(\"tableElement\", " + "null" + ");";
                        */

                        //CR 1727
                        if (report.ReportId.Equals("NDBMG2")|| report.ReportId.Equals("NDBMG5") || report.ReportId.Equals("NDBMG2s") || report.ReportId.Equals("NDBMG5s"))
                         {
                            fiscalFYQHead = head1 + "Report Time" + head2 + head3 + "tableFiscalYearQuarter" + "'>";
                            fiscalFYQHead += "<table id=" + "fiscalFYQTable" + " border=0 cellspacing=0 cellpadding=0 width=100% bgcolor=#eeeee>";
                            fiscalFYQHead += "<font style='color: #003399'>";
                            fiscalFYQHead += "<tr>";
                            fiscalFYQHead += "<td width=20%><div id=\"divFiscalYear\">&nbsp;Select Quarter:</div></td>";
                            //* YL
                            fiscalFYQHead += "<td width=80%><SELECT id=\"timeList\", name=\"timeList\"></SELECT></td>";
                            fiscalFYQHead += "</tr>";

                            fiscalFYQHead += "<tr><td colspan=2>&nbsp;Note: Reporting periods will be bold if there is data available. " + "</td></tr>";
                            fiscalFYQHead += "</table>";
                        }
                    }
                    //Critical Vuls
                    else
                    {
                        Response.Redirect("Note.aspx?db=" + ((Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString()));
                    }
                }
            }
        }

        #region Web Form Designer generated code
        override protected void OnInit(EventArgs e)
        {
            //
            // CODEGEN: This call is required by the ASP.NET Web Form Designer.
            //
            InitializeComponent();
            base.OnInit(e);
        }

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
        }
        #endregion


        private string GetLocationTree(string locationType)
        {
            string cacheName = CACHE_LOCATIONTREE + locationType;
            if (context.Cache[cacheName] == null)
            {

                StringBuilder s = new StringBuilder();

                s.Append("l0 = new node(\"US\",");
                s.Append("1,"); //folderType
                s.Append("1,"); //Open Or Closed
                s.Append((locationType.IndexOf("U") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
                s.Append("\"0\");\n");

                if (locationType.IndexOf("R") >= 0 || locationType.IndexOf("S") >= 0 || locationType.IndexOf("A") >= 0)
                {
                    DataSet ds = ui.GetLocation();
                    DataTable dt = ds.Tables[0];
                    foreach (DataRow dr in dt.Rows)
                    {

                        if (dr["Id"].ToString() != "0")
                        {
                            if (dr["LocationType"].ToString() == "R")
                            {
                                s.Append("lR" + dr["Id"].ToString().Replace("-", "_") + " = l" + dr["ParentId"] + ".appendNode(new node(\"" + dr["Description"] + "\",");
                                s.Append((locationType.IndexOf("S") < 0 && locationType.IndexOf("A") < 0) ? "4," : "2,");
                                s.Append("0,");
                                s.Append((locationType.IndexOf("R") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
                                s.Append("\"" + dr["Id"] + "\"));\n");
                                //s.Append("\"R" + dr["Id"].ToString().Replace("-", "_") + "\"));\n");
                            }
                            else
                            {
                                s.Append("l" + dr["Id"] + " = lR" + dr["ParentId"].ToString().Replace("-", "_") + ".appendNode(new node(\"" + dr["Description"] + "\",");
                                s.Append(locationType.IndexOf("A") < 0 ? "4," : "2,");
                                s.Append("0,");
                                s.Append((locationType.IndexOf("S") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
                                s.Append("\"" + dr["Id"] + "\"));\n");
                            }
                        }
                    }
                }
                s.Append("var treeLocation = new treeView(); treeLocation.topNode = l0; treeLocation.div = \"treeLocation\"; treeLocation.target = \"tableLocation\"; treeLocation.drawTree();");
                context.Cache[cacheName] = s.ToString();
            }
            return (string)context.Cache[cacheName];
        }


        private string GetTimeTree(string timeType, int cutoff)
        {

            string cacheName = CACHE_TIMETREE + timeType + cutoff;
            //string databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
            string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();

            string update366Atime_t0_Clear;
                if (timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0)
                    update366Atime_t0_Clear = "t0.files.length = 0; \n";
                else
                    update366Atime_t0_Clear = "t0.folders.length = 0; \n";


                update366Atime = " function update366Atime()\n { \n"
                    + update366Atime_t0_Clear
                    + "if ( document.getElementById(\"chk366A\").checked == true){ \n"
                    //+ getTimeTreeNode(cutoff, ui.GetNdb366ACutOffTime(databaseName),timeType, false) + " } else { \n"
                    + getTimeTreeNode(198810, ui.GetNdb366ACutOffTime(databaseName), timeType) + " } else { \n"
                    //+ getCutOffScript(timeType, cutoff) + " }  treeTime.drawTree(); }";
                    + getTimeTreeNode(198810, cutoff, timeType) + " \n"
                    + "if (timeGroup.criterias != null) { timeGroup.criterias.length = 0; timeGroup.draw(); } \n"
                    + "} \n treeTime.drawTree(); \n }";

                //Add new line to handle updatePIDBtime
                //Commented by SZheng 

                updatePIDBtime = GenerateCheckBoxScript(timeType, "chkPIDB", databaseName, cutoff);

            //CR 2332 Add new line to handle 366ADRtime, don't need this any more
            //update366ADRtime = " function update366ADRtime()\n { \n"
            //    + update366Atime_t0_Clear
            //    + "if ( document.getElementById(\"chk366ADR\").checked == true){ \n"
            //    //+ getTimeTreeNode(cutoff, ui.GetNdb366ACutOffTime(databaseName),timeType, false) + " } else { \n"
            //    + getTimeTreeNode(198810, ui.GetNdb366ACutOffTime(databaseName) + 100, timeType) + " } else { \n"
            //    //+ getCutOffScript(timeType, cutoff) + " }  treeTime.drawTree(); }";
            //    + getTimeTreeNode(198810, cutoff, timeType) + " \n"
            //    + "if (timeGroup.criterias != null) { timeGroup.criterias.length = 0; timeGroup.draw(); } \n"
            //    + "} \n treeTime.drawTree(); \n }";
            //GenerateCheckBoxScript(timeType, "chk366ADR", databaseName, cutoff);

            //CR 1727 MG reports should start from 2009
            if (report.ReportId.ToUpper().StartsWith("NDBMG"))
            {
                StringBuilder s = new StringBuilder();
                s.Append("t0 = new node(\"Time\", 1, 1);\n");
                s.Append(getTimeTreeNode(200810, cutoff, timeType));
                s.Append("var treeTime = new treeView(); treeTime.topNode = t0; treeTime.div = \"treeTime\"; treeTime.target = \"tableTime\"; treeTime.drawTree();");
                return s.ToString();
            }

            //CR 2424 KD2b reports should start from 2019
            if (report.ReportId.ToUpper().Equals("KD2B"))
            {
                StringBuilder s = new StringBuilder();
                s.Append("t0 = new node(\"Time\", 1, 1);\n");
                s.Append(getTimeTreeNode(201810, cutoff, timeType));
                s.Append("var treeTime = new treeView(); treeTime.topNode = t0; treeTime.div = \"treeTime\"; treeTime.target = \"tableTime\"; treeTime.drawTree();");
                return s.ToString();
            }

            //CR 2492 KD2aPEBT reports should start from 2020
            if (report.ReportId.ToUpper().Equals("KD2APEBT"))
            {
                StringBuilder s = new StringBuilder();
                s.Append("t0 = new node(\"Time\", 1, 1);\n");
                s.Append(getTimeTreeNode(201910, cutoff, timeType));
                s.Append("var treeTime = new treeView(); treeTime.topNode = t0; treeTime.div = \"treeTime\"; treeTime.target = \"tableTime\"; treeTime.drawTree();");
                return s.ToString();
            }

            //CR 2686 KD16C should start from 2024
            if (report.ReportId.ToUpper().Equals("KD16C")||report.ReportId.ToUpper().Equals("KD16D"))
            {
                StringBuilder s = new StringBuilder();
                s.Append("t0 = new node(\"Time\", 1, 1);\n");
                s.Append(getTimeTreeNode(202310, cutoff, timeType));
                s.Append("var treeTime = new treeView(); treeTime.topNode = t0; treeTime.div = \"treeTime\"; treeTime.target = \"tableTime\"; treeTime.drawTree();");
                return s.ToString();
            }

            //CR 2276
            if (context.Cache[cacheName] == null)
            {
                StringBuilder s = new StringBuilder();
                s.Append("t0 = new node(\"Time\", 1, 1);\n");
                //s.Append(getTimeTreeNode(198810, cutoff, timeType, true));
                s.Append(getTimeTreeNode(198810, cutoff, timeType));
                s.Append("var treeTime = new treeView(); treeTime.topNode = t0; treeTime.div = \"treeTime\"; treeTime.target = \"tableTime\"; treeTime.drawTree();");
                context.Cache[cacheName] = s.ToString();
            }
            return (string)context.Cache[cacheName];
        }


        //private string getTimeTreeNode(int start, int end, string timeType, bool startAppend) {
        private string getTimeTreeNode(int start, int end, string timeType)
        {
            int startMonth = start % 100;
            int startMonthOfQuarter = ((startMonth % 3) == 0) ? 3 : (startMonth % 3);
            int startMonthOfYear = (startMonth > 9) ? (startMonth - 9) : (startMonth + 3);
            int startQuarter = (startMonth > 9) ? 1 : ((startMonth + 5) / 3);
            int startYear = (start / 100) + ((startMonth > 9) ? 1 : 0);

            int endMonth = end % 100;
            int endMonthOfQuarter = ((endMonth % 3) == 0) ? 3 : (endMonth % 3);
            int endMonthOfYear = (endMonth > 9) ? (endMonth - 9) : (endMonth + 3);
            int endQuarter = (endMonth > 9) ? 1 : ((endMonth + 5) / 3);
            int endYear = (end / 100) + ((endMonth > 9) ? 1 : 0);

            StringBuilder s = new StringBuilder();


            for (int year = endYear; year >= startYear; year--)
            {

                //				if (!startAppend)
                //					startAppend = (timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0) ? (year > startYear):false;
                //				if ( startAppend){
                s.Append("var t" + year.ToString() + " = t0.appendNode(new node(\"" + year.ToString() + "\",");
                s.Append((timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0) ? "4," : "2,");
                s.Append("0,");
                s.Append((timeType.IndexOf("Y") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
                s.Append("\"" + year.ToString() + "\"));\n");
                //				}


                if (timeType.IndexOf("Q") >= 0)
                {
                    for (int quarter = ((year == startYear) ? startQuarter : 1); quarter <= 4; quarter++)
                    {
                        if (year == endYear && quarter > endQuarter) break;
                        //						if (!startAppend)
                        //							startAppend = (year==startYear && quarter==startQuarter) ? false:true;
                        //						if ( startAppend) {
                        s.Append("t" + year.ToString() + "Q" + quarter.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q" + quarter.ToString() + "\",");
                        s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
                        s.Append("0,");
                        s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
                        s.Append("\"" + year.ToString() + "Q" + quarter.ToString() + "\"));\n");
                        //						}

                        if (timeType.IndexOf("M") >= 0)
                        {
                            for (int month = ((year == startYear && quarter == startQuarter) ? startMonthOfQuarter : 1); month <= 3; month++)
                            {
                                if ((year == endYear) && (quarter == endQuarter) && (month > endMonthOfQuarter)) break;
                                //								if (!startAppend)
                                //									startAppend = (year==startYear && quarter==startQuarter && month==startMonthOfQuarter) ? false:true;
                                //								if ( startAppend) {
                                DateTime dt = GetCalendarDateTime(year, quarter, month);
                                s.Append("t" + year.ToString() + "Q" + quarter.ToString() + month.ToString() + " = t" + year.ToString() + "Q" + quarter.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
                                s.Append("4,");
                                s.Append("1,");
                                s.Append("\"" + TREE_TARGET_TIME + "\",");
                                s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
                                //								}
                            }
                        }
                    }
                }
                else if (timeType.IndexOf("M") >= 0)
                {
                    for (int month = ((year == startYear) ? startMonthOfYear : 1); month <= 12; month++)
                    {
                        if ((year == endYear) && (month > endMonthOfYear)) break;
                        //						if (!startAppend)
                        //							startAppend = (year==startYear && month==startMonthOfYear) ? false:true;
                        //						if ( startAppend) {
                        DateTime dt = GetCalendarDateTime(year, month);
                        s.Append("t" + year.ToString() + month.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
                        s.Append("4,");
                        s.Append("1,");
                        s.Append("\"" + TREE_TARGET_TIME + "\",");
                        s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
                        //						}
                    }
                }
            }

            return s.ToString();
        }


        //		private string getCutOffScript(string timeType, int cutoff) {
        //
        //			int cutoffMonth = cutoff % 100;
        //			int cutoffMonthOfQuarter = ((cutoffMonth % 3) == 0) ? 3 : (cutoffMonth % 3);
        //			int cutoffMonthOfYear = (cutoffMonth > 9) ? (cutoffMonth - 9) : (cutoffMonth + 3);
        //			int cutoffQuarter = (cutoffMonth > 9) ? 1 : ((cutoffMonth + 5) / 3);
        //			int cutoffYear = (cutoff / 100) + ((cutoffMonth > 9) ? 1 : 0);
        //
        //			StringBuilder sScript = new StringBuilder();
        //			sScript.Append("t0.folders.length = " + (cutoffYear-1989+1).ToString() + "; ");
        //				
        //			if ((timeType.IndexOf("Q") >= 0 && timeType.IndexOf("M") < 0))
        //				sScript.Append("t" + cutoffYear.ToString() + ".files.length= " + cutoffQuarter + "; ");
        //		
        //			if ((timeType.IndexOf("Q") >= 0 && timeType.IndexOf("M") >= 0)) {
        //				sScript.Append("t" + cutoffYear.ToString() + ".folders.length= " + cutoffQuarter + "; ");
        //				sScript.Append("t" + cutoffYear.ToString() + "Q" + cutoffQuarter.ToString() + ".files.length= " + cutoffMonthOfQuarter + "; ");
        //			}
        //
        //			if ((timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") >= 0))
        //				sScript.Append("t" + cutoffYear.ToString() + ".files.length= " + cutoffMonthOfYear + "; ");
        //
        //			return sScript.ToString();
        //
        //		}


        private DateTime GetCalendarDateTime(int fiscalYear, int fiscalQuarter, int monthOfQuarter)
        {
            int year, month;
            if (fiscalQuarter == 1)
            {
                year = fiscalYear - 1;
                month = monthOfQuarter + 9;
            }
            else
            {
                year = fiscalYear;
                month = ((fiscalQuarter - 2) * 3) + monthOfQuarter;
            }
            return new DateTime(year, month, 1);
        }

        private DateTime GetCalendarDateTime(int fiscalYear, int monthOfYear)
        {
            int year, month;
            if (monthOfYear < 4)
            {
                year = fiscalYear - 1;
                month = monthOfYear + 9;
            }
            else
            {
                year = fiscalYear;
                month = monthOfYear - 3;
            }
            return new DateTime(year, month, 1);
        }


        private string GetElementTree()
        {
            string cacheName = CACHE_ELEMENTTREE_PROGRAM;
            //if (context.Cache[cacheName] == null) {

            StringBuilder s = new StringBuilder();
            s.Append("e0 = new node(\"Element\", 1, 1);\n");

            string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
            //DataSet ds = ui.GetElement(databaseName, ui.GetPIDBPermission(NdbUser.UserId));
            
            //CR 1727
            DataSet ds;
            if ((reportIdCookie.Length>5) && (reportIdCookie.Substring(0,5).ToUpper()=="NDBMG"))
             ds = ui.GetElementRptId(databaseName, ui.GetPIDBPermission(NdbUser.UserId));
            else
             ds = ui.GetElement(databaseName, ui.GetPIDBPermission(NdbUser.UserId));

            DataTable dt = ds.Tables[0];
            foreach (DataRow dr in dt.Rows)
            {
                s.Append("e" + dr["ElementId"].ToString() + " = e0.appendNode(new node(\"" + dr["Description"] + "\",");
                s.Append("2,");
                s.Append("0,");
                //s.Append("\"" + TREE_TARGET_ELEMENT + "\",");
                s.Append("\"\",");
                s.Append("\"" + dr["ElementId"] + "\"));\n");
            }
            s.Append("var treeElement = new treeView(); treeElement.topNode = e0; treeElement.div = \"treeElement\"; treeElement.target = \"tableElement\"; treeElement.drawTree();");
            context.Cache[cacheName] = s.ToString();

            //updatePIDBtime = updatePIDBtime;
            //}
            return (string)context.Cache[cacheName];
        }



        /*private string GetElementTreeByProgram() {
            string cacheName = CACHE_ELEMENTTREE_PROGRAM;
            //if (context.Cache[cacheName] == null) {
				
            StringBuilder s = new StringBuilder();
            s.Append("e0 = new node(\"Element\", 1, 1);\n");

            DataSet ds = ui.GetProgramList();
            DataTable dt = ds.Tables[0];
            foreach (DataRow dr in dt.Rows) {
                s.Append("e" + dr["ProgramId"].ToString().Replace(".", "") + " = e0.appendNode(new node(\"" + dr["Display"] + "\",");
                s.Append("2,");
                s.Append("0,");
                //s.Append("\"" + TREE_TARGET_ELEMENT + "\",");
                s.Append("\"\",");
                s.Append("\"" + dr["ProgramId"] + "\"));\n");
            }
            s.Append("var treeElement = new treeView(); treeElement.topNode = e0; treeElement.div = \"treeElement\"; treeElement.target = \"tableElement\"; treeElement.drawTree();");
            context.Cache[cacheName] = s.ToString();

            //}
            return (string)context.Cache[cacheName];
        }*/

        /* Private string GetElementTreeByForm() {
            string cacheName = CACHE_ELEMENTTREE_FORM;
            //if (context.Cache[cacheName] == null) {
				
            StringBuilder s = new StringBuilder();
            s.Append("f0 = new node(\"Element\", 1, 1);\n");

            DataSet ds = ui.GetFormList();
            DataTable dt = ds.Tables[0];
            foreach (DataRow dr in dt.Rows) {
                s.Append("f" + dr["FormId"].ToString().Replace("-", "") + " = f0.appendNode(new node(\"" + dr["Display"] + "\",");
                s.Append("2,");
                s.Append("0,");
                //s.Append("\"" + TREE_TARGET_ELEMENT + "\",");
                s.Append("\"\",");
                s.Append("\"F" + dr["FormId"] + "\"));\n");
            }
            s.Append("var treeElementForm = new treeView(); treeElementForm.topNode = f0; treeElementForm.div = \"treeElementForm\"; treeElementForm.target = \"tableElement\"; treeElementForm.drawTree();");
            context.Cache[cacheName] = s.ToString();

            //}
            return (string)context.Cache[cacheName];
        }*/


        private string fillCriteriaScript()
        {

            string returnString = "";
            string userReportId = (Request.QueryString["ur"] == null) ? "" : Request.QueryString["ur"];

            if (userReportId.Length == 0)
                returnString = "getCriteriaCookies();";
            else
            {
                NdbReportManager reportManager = new NdbReportManager();
                returnString += addCriteriaFromDatabase("timeGroup", reportManager.GetUserReportTimeList(userReportId));
                returnString += addCriteriaFromDatabase("locationGroup", reportManager.GetUserReportLocationList(userReportId));
                returnString += addCriteriaFromDatabase("elementGroup", reportManager.GetUserReportElementList(userReportId));
                returnString += addCriteriaRatio(reportManager.GetUserReportRatioList(userReportId));
            }

            return returnString;
        }


        private string addCriteriaFromDatabase(string criteriaGroup, DataSet dsCriteria)
        {
            StringBuilder s = new StringBuilder("");
            DataTable dt = dsCriteria.Tables[0];
            if (dt.Rows.Count > 0)
            {
                foreach (DataRow dr in dt.Rows)
                    s.Append(criteriaGroup + ".addCriteria(new criteria(\"" + dr["Id"].ToString() + "\",\"" + dr["Description"].ToString() + "\")); ");
                s.Append(criteriaGroup + ".draw(); ");
            }

            return s.ToString();
        }

        private string addCriteriaRatio(DataSet ds)
        {
            StringBuilder s = new StringBuilder("");
            DataTable dt = ds.Tables[0];
            if (dt.Rows[0]["ratio"].ToString().Length > 0)
                s.Append(" document.getElementById(\"inputRatio\").value =" + dt.Rows[0]["ratio"].ToString() + "; ");
            return s.ToString();
        }

        /*
         * Add New function in here to handle updatePIDBtime
         * Commented by SZheng 
         */
        private string GenerateCheckBoxScript(string timeType, string checkBoxName, string databaseName, int cutoff)
        {

            string updatetime_t0_Clear;
            if (timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0)
                updatetime_t0_Clear = "t0.files.length = 0; \n";
            else
                updatetime_t0_Clear = "t0.folders.length = 0; \n";

            string functionName = (checkBoxName == "chk366A") ? "update366Atime" : "updatePIDBtime";

            string returnString = " function " + functionName + "() \n { \n" + updatetime_t0_Clear
                + "if ( document.getElementById(\"" + checkBoxName + "\").checked == true){ \n"
                + ((checkBoxName == "chk366A") ? (getTimeTreeNode(198810, ui.GetNdb366ACutOffTime(databaseName), timeType)) : (getTimeTreeNode(197910, cutoff, timeType)))
                + " } else { \n" + getTimeTreeNode(198810, cutoff, timeType) + " \n"
                + "if (timeGroup.criterias != null) { timeGroup.criterias.length = 0; timeGroup.draw(); } \n"
                + "} \n treeTime.drawTree(); \n }";



            return returnString;
        }

    }
}
