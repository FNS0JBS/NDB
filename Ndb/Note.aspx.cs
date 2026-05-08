/*
 * Ndb.Note
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Ndb/Note.aspx.cs 1     6/03/13 2:06p Jshi $
 */

using System;
using System.IO;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Diagnostics;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Text;

using Ndb8.Home;
using Ndb8.Web;
using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;

namespace Ndb8.Web.Ndb {
	/// <summary>
	/// Summary description for Note.
	/// </summary>
	public partial class Note : NdbPageBase {

		protected System.Web.UI.WebControls.Label lblNote3;
		protected string monthLink;
		protected string Note3;
        protected string Note4;
		protected string NoteG;
		protected System.Web.UI.WebControls.DataGrid dgMissing;
		protected GateCheck gateCh = new GateCheck();
		protected int flag = 1;
		protected StringBuilder str = new StringBuilder();
		protected string date="";


        //private int noteYear;

		Lookup lookup = new Lookup();

		protected void Page_Load(object sender, System.EventArgs e) {
			if (IsSignIn) {

				if (!IsPostBack) {
					
					databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
					SetupPage(databaseName);
					Header.Title = Header.Title + " Notes";

                    //SwitchNoteSection(databaseName, false);
					DataSet ds;
					// Get release info from database
					switch(databaseName)
					{
                        case NdbConstant.DB_PUBLIC:
                            lblNextUpdate.Visible = true;
                            ds = lookup.GetDataBaseUpdateTime(NdbConstant.DB_PUBLIC);
                            Session["databaseName"] = NdbConstant.DB_PUBLIC;
                            lblGateNote.Visible = false;
                            break;
                        case NdbConstant.DB_FORMVIEW: 
							/* For FORM VIEW: display same current data timeframe and
							 * last updated timestamp as PUBLIC USE.
							 */
                            lblNextUpdate.Visible = true;
                            ds = lookup.GetDataBaseUpdateTime(NdbConstant.DB_PUBLIC);
							Session["databaseName"] = NdbConstant.DB_ANALYSIS;
							lblGateNote.Visible= false;
							break;
						case NdbConstant.DB_SUBMISSION:
							/* For SUBMISSION: display same current data timeframe and
							 * last updated timestamp as ANALYSIS.
							 */
							ds = lookup.GetDataBaseUpdateTime(NdbConstant.DB_ANALYSIS);
							Session["databaseName"] = NdbConstant.DB_ANALYSIS;
							lblGateNote.Visible= false;
							break;
						default:
							ds = lookup.GetDataBaseUpdateTime(databaseName);
							Session["databaseName"] = databaseName;
							lblGateNote.Visible= false;
							break;
					}
					DataTable	dt = ds.Tables[0];

					if (ds.Tables[0].Rows.Count > 0) {
						DataRow		dr = dt.Rows[0];

                        lblCurrentData.Text = "\u2022 Current data: " + dr["DStart"].ToString() + " - " + dr["DEnd"].ToString();
                        lblLastUpdate.Text = "\u2022 Updated on: " + dr["LastUpdate"].ToString();
                        lblNextUpdate.Text = "\u2022 Next Update: " + dr["Note"].ToString();

						if(databaseName == NdbConstant.DB_PRELOAD || databaseName == NdbConstant.DB_PUBLIC) {
							//CER 1754
							//int cutoff = lookup.GetNdbCutOffTime(databaseName);
							//int cutoffMonth = cutoff % 100;
							//int cutoffYear = (cutoff / 100) + ((cutoffMonth > 9) ? 1 : 0);
							int cutoff = 200909;
							//int cutoffMonth = 9;
							int cutoffYear = 2009;
							Session["ReleaseNoteCutoff"] = cutoff;

							int yearStart = 2000;		//Convert.ToInt32(dr["YearStart"]);
							ArrayList noteYears = new ArrayList();
							for (int i = cutoffYear; i >= yearStart; i--) 
								noteYears.Add(i.ToString());
                            //yearList.DataSource = noteYears;
                            //yearList.DataBind();
                            //UpdateMonth(cutoff);
				
                            //SwitchNoteSection(databaseName,true);

							if(databaseName == NdbConstant.DB_PRELOAD)
							{
								lblGateNote.Visible= true;
								
								try
								{
									flag= gateCh.GetFlag();
									date = gateCh.GetDate();
								}
								catch(Exception e1)
								{
									Debug.WriteLine(e1.StackTrace.ToString());
								}
								
								if(flag==1)
								{
									str.Append(@"<table id=TableSignIn cellPadding=3 align=left border=0><tr><td><STRONG>Preload Database:</STRONG> <font color=Red>ALL GATES ARE CLOSED</font> – The Preload Database is Temporarily Not Being Updated Daily as of "+date+".</td></tr></table>");
									
									//NoteG=str.ToString();
								}
								else
								{
								
									str.Append(@"<table id=TableSignIn cellPadding=3 align=left border=0><tr><td><STRONG>Preload Database:</STRONG> UPDATED DAILY.</td></tr></table>");
								}
								
								lblGateNote.Text=str.ToString();
	
							}
							else
							{lblGateNote.Visible= false;}


						}
					} else{
						lblGateNote.Visible= false;
						lblCurrentData.Text			= " not available";
						lblLastUpdate.Text			= " not available";
                        lblNextUpdate.Text = " not available";
					}
				}     
				else {
					SetupPage((Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : (string)Session["databaseName"]);
				}

			}
		}

		protected void yearList_SelectedIndexChanged(object sender, System.EventArgs e) {
			int cutoff = (Session["ReleaseNoteCutoff"] == null) ? 200409 : (int)Session["ReleaseNoteCutoff"];
            //UpdateMonth(cutoff);
		}

        //private void UpdateMonth(int cutoff) {
        //    //noteYear = Convert.ToInt32(yearList.SelectedItem.Value);			
        //    int cutoffMonth = cutoff % 100;
        //    int cutoffMonthOfYear = (cutoffMonth > 9) ? (cutoffMonth - 9) : (cutoffMonth + 3);
        //    int cutoffYear = (cutoff / 100) + ((cutoffMonth > 9) ? 1 : 0);

        //    DateTime dt;
        //    StringBuilder str = new StringBuilder();
        //    string strMonth, strYear;
		
        //    for (int month = 1; month <= 12; month++) {
        //        if ((noteYear == cutoffYear) && (month > cutoffMonthOfYear)) break;
        //        dt = GetCalendarDateTime(noteYear, month);
        //        strMonth = (dt.Month.ToString()).Length == 1? "0" + dt.Month.ToString() : dt.Month.ToString();
        //        strYear = dt.Year.ToString();
        //        string memoFilePath = "pdf/" + strMonth + "_" + strYear + ".pdf";
        //        if (!File.Exists(System.Web.HttpContext.Current.Request.MapPath(".")+"/"+memoFilePath))
        //            memoFilePath= "pdf/blank.pdf";


        //        str.Append("<a href="+memoFilePath+" target=_new" + "';window.status='" + dt.ToString("MMMM yyyy") + "';return true;\" onmouseout=\"window.status='';return true;\" class='menuLink'><img src='../images/bullet.gif' border=0><img src='../images/1pix.gif' width=2 border=0>" + dt.ToString("MMMM yyyy") + "</a><br>");
        //    }
			
        //    monthLink = str.ToString();
        //}

		private DateTime GetCalendarDateTime(int fiscalYear, int monthOfYear) {
			int year, month;
			if (monthOfYear < 4) {
				year = fiscalYear - 1;
				month = monthOfYear + 9;
			} 
			else {
				year = fiscalYear;
				month = monthOfYear - 3;
			}
			return new DateTime(year, month, 1);
		}

        //private void SwitchNoteSection(string databaseName, bool isShown){

        //    lblHighlights.Visible = isShown;
        //    lblProgramYear.Visible = isShown;
        //    yearList.Visible = isShown;
        //    monthLink = (isShown == true) ? monthLink : "";

        //    lblReleaseNotes1.Visible = isShown;
        //    lblReleaseNotes2.Visible = isShown;
        //    Note3 = "";
        //}

		#region Web Form Designer generated code
		override protected void OnInit(EventArgs e) {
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
		private void InitializeComponent() {    

		}
		#endregion
		
	}

}
