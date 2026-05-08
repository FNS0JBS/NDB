/*
 * Ndb.Note
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Ndb/ReportList.aspx.cs 1     6/03/13 2:06p Jshi $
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

using Ndb8.Web;
using Ndb8.Common;
using Ndb8.Presentation;

namespace Ndb8.Web.Ndb {
	/// <summary>
	/// Summary description for ReportList.    
	/// </summary>
	public partial class ReportList : NdbPageBase {

		//protected Ndb8.Web.TabMenu TabMenu;
		//protected Ndb8.Web.Header Header;
		//protected string databaseName;
		
		//protected System.Web.UI.WebControls.Repeater RepeaterMenu;
		protected string reportLink;

		protected void Page_Load(object sender, System.EventArgs e) {

			if (IsSignIn) {
			//	databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
			//	string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();

				string databaseName = (Request.QueryString["db"] == null) ? ((Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString()) : Request.QueryString["db"].ToUpper();
			//	string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
				string menuParent1 = Request.QueryString["m"].ToString();
				string menuParent2 = (Request.QueryString["m2"] == null) ? "!@#$%" : Request.QueryString["m2"].ToString();
				SetupPage(databaseName);

				NdbMenu menu = Ndb8.Presentation.TabMenu.Instance.GetMenu(Convert.ToInt32(menuParent1));

				TabMenu.Title = menu.ToolTipText;
				TabMenu.TabId = menu.TabId;
				
				//Header.Title = Header.Title + ": " + menu.ToolTipText;
				//Header.Title = Header.Title + ": " + Ndb8.Presentation.TabMenu.Instance.GetMenu(Convert.ToInt32(menuParent1)).DisplayText;
                Header.Title = Header.Title + menu.ToolTipText;
				/*
				 * If page header contains the substring "KD Reports 1-14" and 
				 * the m2 query string is specified, then this page is displaying menu links for 
				 * all KD reports (i.e. 1 through 29).  Remove "1-14" from page header.
				 */
				if ((Request.QueryString["m2"] != null) &&
					(Header.Title.IndexOf("KD Reports 1-14") > 0))
				{
					Header.Title = Header.Title.Replace("KD Reports 1-14", "KD Reports");
				}

				System.Text.StringBuilder str = new System.Text.StringBuilder();
				ArrayList reportList = Ndb8.Presentation.TabMenu.Instance.GetMenuList(TabMenu.TabId, menuParent1, menuParent2);
				reportList.Sort();
				for (int i = 0; i < reportList.Count; i++) {
					Ndb8.Presentation.NdbMenu cm = ((Ndb8.Presentation.NdbMenu)reportList[i]);
					switch (cm.MenuType) {
						case "T":
							str.Append("<br><b>" + cm.ToolTipText + "</b><br>");
							break;
						case "M":
							string sampleFile;

							if ((cm.TabId== 6) || (cm.MenuId / 100 ==157) || (cm.MenuId / 100 == 167) || (cm.MenuId / 100 == 179) || (cm.MenuId / 100 == 187) || (cm.MenuId / 100 == 197))//for canned report and MG Report

                            {
								string[] url=cm.Url.Split(new Char[]{'='});
								sampleFile = "samples/" + url[url.Length-1] + ".htm";
								
							}

								/*
							if (cm.DisplayText.IndexOf("CN Summer Meal") >= 0)
								sampleFile = "samples/SMI.htm";
							else if (cm.DisplayText.IndexOf("KD2 Summary Report") >= 0)
								sampleFile = "samples/FSPKD2.htm";
							else if (cm.DisplayText.IndexOf("25. WIC Average") >= 0)
								sampleFile = "samples/WIFYAVGFD.htm";
							else if (cm.DisplayText.IndexOf("25. WIC Average") >= 0)
								sampleFile = "samples/WIFYAVGFD.htm";
							else if (cm.DisplayText.IndexOf("25. WIC Average") >= 0)
								sampleFile = "samples/WIFYAVGFD.htm";
							else if (cm.DisplayText.IndexOf("26. WIC Totl Part") >= 0)
								sampleFile = "samples/WIFYAVGFD.htm";
							else if (cm.DisplayText.IndexOf("27. WIC Totl Part (Latest)") >= 0)
								sampleFile = "samples/WIFYAVGFD.htm";
							else if (cm.DisplayText.IndexOf("28. CACFP Total Avg. Daily Attendance") >= 0)
								sampleFile = "samples/WIFYAVGFD.htm";
							else if (cm.DisplayText.IndexOf("29. Part. People Actual/Final") >= 0)
															else if (cm.DisplayText.IndexOf("25. WIC Average") >= 0)
							else if (cm.DisplayText.IndexOf("30. Part. People Actual/Final(Households)") >= 0)

									 31. SBP Total Participation

												 32. NSLP Total Participation

								sampleFile = "samples/WIFYAVGFD.htm";
								sampleFile = "samples/WIFYAVGFD.htm";
								sampleFile = "samples/WIFYAVGFD.htm";
							else if (cm.DisplayText.IndexOf("EBT Output File") >= 0)
								sampleFile = "samples/EBTOutFile.htm";
							else if (cm.DisplayText.IndexOf("NSIP/NPE Meal Rate") >= 0)
								sampleFile = "samples/NPERate.htm";
							else if (cm.DisplayText.IndexOf("NSLP State Revenue Matching Requirements") >= 0)
								sampleFile = "samples/NSLPStRev.htm";
							else if (cm.DisplayText.IndexOf("1. NSLP Total Participation") >=0)
								sampleFile = "samples/SLFYPART.htm";
							else if (cm.DisplayText.IndexOf("2. SFSP Total Food Earnings $") >=0)
								sampleFile = "samples/SFCASH.htm";
							else if (cm.DisplayText.IndexOf("3. SFSP Total Meals") >=0)
								sampleFile = "samples/SFSMEALS.htm";
							else if (cm.DisplayText.IndexOf("4. SFSP Average Daily Attendance") >=0)
								sampleFile = "samples/SFFYPART.htm";
							else if (cm.DisplayText.IndexOf("5. NSLP Total Lunches") >=0)
								sampleFile = "samples/SLMEALS.htm";
							else if (cm.DisplayText.IndexOf("6. NSLP Total Meals") >=0)
								sampleFile = "samples/SLCASH.htm";
							else if (cm.DisplayText.IndexOf("7. NSLP Total Commodity $") >=0)
								sampleFile = "samples/SLCOMM.htm";
							else if (cm.DisplayText.IndexOf("8. SBP Total Participation") >=0)
								sampleFile = "samples/SBFYPART.htm";
							else if (cm.DisplayText.IndexOf("9. SBP Total Breakfasts") >=0)
								sampleFile = "samples/SBMEALS.htm";
							else if (cm.DisplayText.IndexOf("10. SBP FNS Breakfast Earnings $") >=0)
								sampleFile = "samples/SBCASH.htm";
							else if (cm.DisplayText.IndexOf("11. SMP Total Half-Pints Served") >=0)
								sampleFile = "samples/SMHPFY.htm";
							else if (cm.DisplayText.IndexOf("12. CACFP Total Avg. Daily Attd.") >=0)
								sampleFile = "samples/CCFYPART.htm";
							else if (cm.DisplayText.IndexOf("13. CACFP Homes+Centers") >=0)
								sampleFile = "samples/CCMEALS.htm";
							else if (cm.DisplayText.IndexOf("14. CACFP Meals Earnings $") >=0)
								sampleFile = "samples/CCCASH.htm";
							else if (cm.DisplayText.IndexOf("15. FSP Part. People Actual/Final") >= 0)
								sampleFile = "samples/FSFYPART.htm";
							else if (cm.DisplayText.IndexOf("16. FSP Part. Households Actual/Final") >= 0)
								sampleFile = "samples/FSFYHH.htm";
							else if (cm.DisplayText.IndexOf("17. FSP Actual Issuance") >= 0)
								sampleFile = "samples/FSFYBFT.htm";
							else if (cm.DisplayText.IndexOf("18. FSP Avg. State Agency Benefit per Person") >= 0)
								sampleFile = "samples/FSAVGBEN.htm";
							else if (cm.DisplayText.IndexOf("19. FSP Avg. State Agency Benefit per Household") >= 0)
								sampleFile = "samples/FSAVGHH.htm";
							else if (cm.DisplayText.IndexOf("20. CSFP Total Participation") >= 0)
								sampleFile = "samples/CSFP.htm";
							else if (cm.DisplayText.IndexOf("21. FDPIR Number of Participants") >= 0)
								sampleFile = "samples/IRPART.htm";
							else if (cm.DisplayText.IndexOf("22. TEFAP 155/52 Total") >= 0)
								sampleFile = "samples/TEFAP.htm";
							else if (cm.Url.IndexOf("FSFA") >= 0)
								sampleFile = "samples/" + cm.Url.Substring(cm.Url.IndexOf("FSFA")) + ".htm";
							else if (cm.Url.IndexOf("FSPA") >= 0)
								sampleFile = "samples/" + cm.Url.Substring(cm.Url.IndexOf("FSPA")) + ".htm";
							else if (cm.Url.IndexOf("SNAR") >= 0)
								sampleFile = "samples/" + cm.Url.Substring(cm.Url.IndexOf("SNAR")) + ".htm";
							else if (cm.Url.IndexOf("SNCT") >= 0)
								sampleFile = "samples/" + cm.Url.Substring(cm.Url.IndexOf("SNCT")) + ".htm";
							else if (cm.Url.IndexOf("SNFA") >= 0)
								sampleFile = "samples/" + cm.Url.Substring(cm.Url.IndexOf("SNFA")) + ".htm";
							else if (cm.Url.IndexOf("SNPA") >= 0)
								sampleFile = "samples/" + cm.Url.Substring(cm.Url.IndexOf("SNPA")) + ".htm";
							else if (cm.Url.IndexOf("WIC") >= 0)
								sampleFile = "samples/" + cm.Url.Substring(cm.Url.IndexOf("WIC")) + ".htm";*/
							else
								sampleFile = "samples/" + cm.DisplayText.Split(new Char[] {' '})[0].Split(new Char[] {'/'})[0] + ".htm";
							str.Append("<a href='" + cm.Url + "' title='" + cm.ToolTipText + "' onmouseover=\"document.getElementById('frameSample').src='" + sampleFile + "';window.status='" + cm.StatusText + "';return true;\" onmouseout=\"window.status='';return true;\" class='menuLink'><img src='../images/bullet.gif' border=0><img src='../images/1pix.gif' width=2 border=0>" + cm.DisplayText + "</a><br>");
							break;
					}
				}
				reportLink = str.ToString();

				//RepeaterMenu.DataSource = Ndb8.Presentation.TabMenu.Instance.GetMenuList(TabMenu.TabId, menuParent1, menuParent2);
				//RepeaterMenu.DataBind();
				/*
				switch (databaseName) {
					case NdbConstant.DB_ANALYSIS :
						TabMenu.TabId = 5;
						Header.Title = "Analysis Database";
						break;
					case NdbConstant.DB_PRELOAD :
						TabMenu.TabId = 8;
						Header.Title = "Preload Database";
						break;
					case NdbConstant.DB_PUBLIC :
						TabMenu.TabId = 6;
						Header.Title = "Public Database";
						break;
					case NdbConstant.DB_GREENSHEETS :
						TabMenu.TabId = 7;
						Header.Title = "Greensheets Database";
						break;
					case NdbConstant.DB_YEAREND :
						TabMenu.TabId = 9;
						Header.Title = "Year End Database";
						break;
				}
				*/
			}
		}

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
