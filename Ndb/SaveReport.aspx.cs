/*
 * Ndb.SaveReport
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Ndb/SaveReport.aspx.cs 1     6/03/13 2:06p Jshi $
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
using Ndb8.Business;

namespace Ndb8.Web.Ndb {
	/// <summary>
	/// Summary description for SaveReport.
	/// </summary>
	public partial class SaveReport : NdbPageBase {




		protected System.Web.UI.WebControls.Label lblGrid;
		protected System.Web.UI.WebControls.Label lblMessage;
		protected System.Web.UI.WebControls.Label lblLink;

//		protected System.Web.UI.WebControls.CustomValidator valSpecName;



		protected string reportId, timeIn, locationIn, elementList, ratioIn;

		protected NdbReportManager reportManager = new NdbReportManager();

		
		protected void Page_Load(object sender, System.EventArgs e) {

			if (IsSignIn)
			{
				if (!IsPostBack)
				{
					/*
					 * Report ID is passed to this form via query string value on first invocation.
					 * Save Report ID in session, and recall from session on subsequent post back.
					 */
					reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
					Session["SaveReportReportId"] = reportId;
				}
				else
				{
					reportId = Session["SaveReportReportId"].ToString();
				}
				timeIn = Session["TimeIn"].ToString();
				locationIn = Session["LocationIn"].ToString();
				elementList = Session["ElementList"].ToString();
				ratioIn = Session["RatioIn"].ToString();
				InitFields();


				if (IsPostBack)
				{
					if (hiddenMessage.Value == "ConfirmOverwrite")
					{
						hiddenMessage.Value = "";
						string userReportId = Session["SaveReportUserReportId"].ToString();

						try
						{
							reportManager.updateUserReport(userReportId, 
								NdbUser.UserId, 
								reportId, 
								(chkIsSharable.Checked == true?1:0),
								timeIn, 
								locationIn, 
								elementList, 
								ratioIn,
								txtDescription.Text);
							hiddenMessage.Value  = "Report Specification updated successfully.";
						}
						catch
						{
							hiddenMessage.Value = "Save command failed! Please contact your System Administrator.";
						}
						finally 
						{
							//Response.Redirect("SaveReport.aspx?status=" + sStatus + sLink);
						}
					}
				}
			}
		}

		private void InitFields(){
			databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
			SetupPage(databaseName);

			TabMenu.Title = "Save Report Specification";
			Header.Title = "Save Report Specification";

			txtReport.Text = reportId;
			fillControl(txtTimeList,lblTime, timeIn, true);
			fillControl(txtLocationList, lblLocation,locationIn, false);
			fillControl(txtElementList,lblElement,  elementList, false);
			fillControl(txtRatio,lblRatio,ratioIn, false);

			hiddenLink.Value = "GetReportCriteria.aspx?db="+((Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper())+"&r="+Request.QueryString["r"];
		}

		private void fillControl(System.Web.UI.WebControls.TextBox oText,System.Web.UI.WebControls.Label oLable, string sContent, bool isShown){
			if (sContent == "" || sContent==null){
				oText.Visible = false;
				oLable.Visible = false;
			}	
			else{
				//oText.Visible = true;
				oText.Visible = (isShown==true)?true:false;
				oText.Text = sContent;
				//oLable.Visible = true;
				oLable.Visible = (isShown==true)?true:false;
			}
		}


		protected void clickSave(object sender, System.EventArgs e) {

			if (Page.IsValid ){
				DataSet dsExistingSpecs = reportManager.GetReportSpecs(NdbUser.UserId, reportId, txtSpecName.Text);
				DataTable dtExistingSpecs = dsExistingSpecs.Tables[0];


				if (dtExistingSpecs.Rows.Count > 0)
				{
					/*
					 * Verify that no duplicate report spec. names appear at the private user level
					 * and at the public/shared level.  
					 * NOTE:  in order for the following logic to work properly, the DataSet should
					 *        be sorted with shared report specs. records at the top.
					 */
					bool MatchFound = false;
					for (int i=0; i< dtExistingSpecs.Rows.Count; i++)
					{
						string UserReportId = dtExistingSpecs.Rows[i][0].ToString();
						string UserId = dtExistingSpecs.Rows[i][1].ToString();
						int IsSharable = Convert.ToInt32(dtExistingSpecs.Rows[i][2]);
						if (IsSharable == 1)
						{
							if (UserId.ToUpper() == NdbUser.UserId.ToUpper())
							{
								/*
								 * A sharable report spec. created by the same user already exists.
								 * Prompt user to confirm overwrite.
								 */
								Session["SaveReportUserReportId"] = UserReportId;
								hiddenMessage.Value = "ConfirmOverwrite";
								MatchFound = true;
								break;
							}
							else if (chkIsSharable.Checked)
							{
								/*
								 * A sharable report spec. created by another user already exists.
								 * Cannot create another sharable report spec. of the same name.
								 */
								hiddenMessage.Value = "BlockDuplicate";
								MatchFound = true;
								break;
							}
						}
						else
						{
							/*
							 * A non-sharable report spec. created by the same user already exists.
							 * Prompt user to confirm overwrite.
							 */
							Session["SaveReportUserReportId"] = UserReportId;
							hiddenMessage.Value = "ConfirmOverwrite";
							MatchFound = true;
							break;
						}
					}

					if (!MatchFound)
					{
						/*
						 * There are existing sharable report specs. of the same name created by
						 * other users.  Insert the new, nonsharable report spec.
						 */
						string specName = txtSpecName.Text;
						try
						{
							reportManager.insertUserReport(NdbUser.UserId, reportId, specName,(chkIsSharable.Checked == true?1:0),timeIn, 
								locationIn, elementList, ratioIn,txtDescription.Text);
							hiddenMessage.Value  = "Report Specification saved successfully.";
						}
						catch
						{
							hiddenMessage.Value = "Save command failed! Please contact your System Administrator.";
						}
					}
				}
				else
				{
					reportId = txtReport.Text;
					string specName = txtSpecName.Text;
					//string databaseLink = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
					//string sLink ="&db="+databaseLink+"&r="+Request.QueryString["r"];
					//string sStatus="";
					try
					{
						reportManager.insertUserReport(NdbUser.UserId, reportId, specName,(chkIsSharable.Checked == true?1:0),timeIn, 
							locationIn, elementList, ratioIn,txtDescription.Text);
						hiddenMessage.Value  = "Report Specification saved successfully.";
					}
					catch
					{
						hiddenMessage.Value = "Save command failed! Please contact your System Administrator.";
					}
					finally 
					{
						//Response.Redirect("SaveReport.aspx?status=" + sStatus + sLink);
					}
				}
			}

			
		/*	string databaseLink = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
			Session["ConfirmMessage"]="Update Succeed!";
			Session["ConfirmLink"]="GetReportCriteria.aspx?db="+databaseLink+"&r="+Request.QueryString["r"];

			Response.Redirect("confirmation.aspx?db="+databaseLink);*/
		}


//		protected void validateSpecNameOnServer(object sender, System.Web.UI.WebControls.ServerValidateEventArgs e) {
//
//			if (reportManager.ExistUserReportName(NdbUser.UserId ,txtSpecName.Text))
//				e.IsValid = false;
//			else
//				e.IsValid = true;
//		}

		protected void clickCancel(object sender, System.EventArgs e) {
			Response.Redirect("GetReportCriteria.aspx?db="+((Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper())+"&r="+Request.QueryString["r"]);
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
