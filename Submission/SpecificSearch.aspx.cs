/*
 * SpecificSearch
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Submission/SpecificSearch.aspx.cs 1     6/03/13 2:11p Jshi $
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
using Ndb8.Business;
using Ndb8.Common;

namespace Ndb8.Web.Submission {
	/// <summary>
	/// Summary description for SpecificSearch.
	/// </summary>
	public partial class SpecificSearch : PageBase {
		protected System.Web.UI.WebControls.Label lblReportPeriod;

		protected Ndb8.Web.TabMenu TabMenu;
	
		protected string sortString, sortField, sortOrder;
		private string programId, formId, agencyId, stateId;
		//private string formName; //jb
        private int programYear, reportYearGrant;
		private string tabName;

		Lookup lookup = new Lookup();

		protected void Page_Load(object sender, System.EventArgs e) {

			if (IsSignIn) {

				tabName = (Request.QueryString["tab"] == null) ? "SUBMISSION" : Request.QueryString["tab"].ToUpper();
				if (tabName.ToUpper() == "FORMVIEW")
					TabMenu.TabId = 3;

				if (NdbUser.ShowEstimate == false) 
				{
					chkEstimate.Visible = false;
					chkEstimate.Checked = false;
				}

				if (!IsPostBack) 
				{
					txtSortField.Text = "ProgramId, FormId, ForCYMonth, OnCYMonth, AgencyId, SubmissionTypeId, Revision";
					txtSortOrder.Text = "ASC, ASC, DESC, DESC, ASC, DESC, DESC";

					reportHalfYearList.Items.Add(new ListItem("First Half", "1"));
					reportHalfYearList.Items.Add(new ListItem("Second Half", "2"));
					
//					programList.DataSource = (TabMenu.TabId==3)?lookup.GetProgramListWOFBCI():lookup.GetProgramList();
					DataSet dsProgram = (TabMenu.TabId==3)?lookup.GetProgramListWOFBCI():lookup.GetProgramList();
//					dsProgram = ConvertDisplay.UpdateDataSet(dsProgram, "Display", 0);
//
//					programList.DataSource = dsProgram;

					DataView dv = ConvertDisplay.UpdateDataSetView(dsProgram, "Display", 0, "ProgramId");
					programList.DataSource = dv;		

					programList.DataTextField = "Display";
					programList.DataValueField = "ProgramId";
					programList.DataBind();

					UpdateForm();
				} else {

					lblGrid.Text = "";

					sortField = txtSortField.Text.Replace(" ", "").ToUpper();
					sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();
                    if (tabName.ToUpper() == "FORMVIEW")
                        UpdateProgramYearF();

					/*
					//If we not do this, the SortCommand will not be fired.
					DataSet ds = new DataSet();
					ds.Tables.Add(new DataTable());
					gridSearch.DataSource = ds.Tables[0].DefaultView;
					gridSearch.DataBind();
					*/

				}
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


		protected void ItemDataBound(object sender, DataGridItemEventArgs e) {
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) {

				item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7';this.style.cursor='pointer'");
				item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
				//item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[2].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "&type=form'");
                if (tabName.ToUpper() == "FORMVIEW")
                {
                    if (item.Cells[14].Text.Trim() == "640")
                    {
                        item.Attributes.Add("onclick", "window.open('getsubmission.aspx?id=" + item.Cells[0].Text + "&program=" + item.Cells[1].Text.Trim() + "&form=" + item.Cells[14].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "&onCYMonth=" + item.Cells[6].Text.Trim() + "&tab=FormView');");
                    }
                    else
                        //item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[2].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "&tab=FormView'"); JB updated for FormName on March 21, 2006
                        item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&program=" + item.Cells[1].Text.Trim() + "&form=" + item.Cells[14].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "&onCYMonth=" + item.Cells[6].Text.Trim() + "&tab=FormView'");
                }
                else
                {
                    if (item.Cells[14].Text.Trim() == "640")
                    {
                        item.Attributes.Add("onclick", "window.open('getsubmission.aspx?id=" + item.Cells[0].Text + "&program=" + item.Cells[1].Text.Trim() + "&form=" + item.Cells[14].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "&onCYMonth=" + item.Cells[6].Text.Trim() + "');");
                    }
                    else 
                    //item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[2].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "'"); JB updated for FormName on March 21, 2006
                    item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&program=" + item.Cells[1].Text.Trim() + "&form=" + item.Cells[14].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "&onCYMonth=" + item.Cells[6].Text.Trim() + "'");
                }

				//LinkButton button = (LinkButton)e.Item.Cells[0].Controls[0];
				//item.Attributes["onclick"] = Page.GetPostBackClientHyperlink(button, "");
				//HyperLinkColumn button = (HyperLinkColumn)e.Item.Cells[0].Controls[0];
				//item.Attributes["onclick"] = Page.GetPostBackClientHyperlink(button, "");
			}
		}

		protected void ItemCreated(object sender, DataGridItemEventArgs e) {

			sortField = txtSortField.Text.Replace(" ", "").ToUpper();
			sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();
			Char[] delimiter = new Char[] {','};
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);

			for (int i = 0; i < e.Item.Controls.Count; i++) {
				if (e.Item.ItemType == ListItemType.Header) {
					//if ((e.Item.Cells[i].Controls.Count > 0) && e.Item.Cells[i].Controls[0].ToString() == "System.Web.UI.WebControls.DataGridLinkButton") {
					//if (e.Item.Attributes["SortExpression"] == e.Item.Cells[i].SortExpression) {
					if ((e.Item.Cells[i].Controls.Count > 0)) {
						int ind = Array.IndexOf(aSortField, ((LinkButton)e.Item.Cells[i].Controls[0]).CommandArgument.ToUpper());
						if (ind >= 0) {
							Label arrowLabel = new Label();
							arrowLabel.Font.Name = "webdings";
							arrowLabel.Font.Size = FontUnit.XSmall;
							arrowLabel.Text = (aSortOrder[ind].ToUpper() == "DESC") ? "6" : "5";
							e.Item.Cells[i].Controls.Add(arrowLabel);
						}//if
					}//if
				}//if
			} //for
		}

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) {
			gridSearch.CurrentPageIndex = e.NewPageIndex;
			UpdateGrid();
		}

		/*
		protected void SortCommand(object source, DataGridSortCommandEventArgs e) {
			Char[] delimiter = new Char[] {','};
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);

			int ind = Array.IndexOf(aSortField, e.SortExpression.ToUpper());
			aSortOrder[ind] = (aSortOrder[ind].ToUpper() == "DESC") ? "ASC" : "DESC";

			System.Text.StringBuilder str = new System.Text.StringBuilder();
			for (int i=0; i < aSortOrder.Length; i++) {
				str.Append(aSortOrder[i].Trim() + ",");
			}
			sortOrder = str.ToString().Trim(delimiter);
			txtSortOrder.Text = sortOrder;
			UpdateGrid();
		}

		private string GetSortString(string sortField, string sortOrder) {
			System.Text.StringBuilder str = new System.Text.StringBuilder();
			Char[] delimiter = new Char[] {','};
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);
			for (int i=0; i < aSortField.Length; i++) {
				str.Append(aSortField[i].Trim() + " " + aSortOrder[i].Trim() + ",");
			}
			return str.ToString().Trim(delimiter);
		}
		*/

		protected void ButtonSearch_Click(object sender, System.EventArgs e) {
			gridSearch.CurrentPageIndex = 0;
			SetSearchCriteria();
			UpdateGrid();
		}


		private void UpdateForm() {
			programId = programList.SelectedItem.Value;

			formList.DataSource = (tabName=="FORMVIEW")?lookup.GetFormListWOFBCI(programId):lookup.GetFormList(programId);
			formList.DataTextField = "Display";
			formList.DataValueField = "FormId";
			formList.DataBind();

			if (formList.Items.Count > 0) {
				formList.Enabled = true;
				stateList.Enabled = true;
				UpdateState();
			} else {
				formList.Enabled = false;
				stateList.Enabled = false;
			}
		}

		private void UpdateState() 
		{
			programId = programList.SelectedItem.Value;
			formId = formList.SelectedItem.Value;

			stateList.DataSource = lookup.GetStateList(programId, formId);
			stateList.DataTextField = "Display";
			stateList.DataValueField = "StateId";
			stateList.DataBind();

			if (stateList.Items.Count > 0) 
			{
				stateList.Enabled = true;
				agencyList.Enabled = true;
				UpdateAgency();
			} 
			else 
			{
				stateList.Enabled = false;
				agencyList.Enabled = false;
			}
		}

		private void UpdateAgency() {
			programId = programList.SelectedItem.Value;
			formId = formList.SelectedItem.Value;
			stateId = stateList.SelectedItem.Value;

			if (formId == "388A" || formId == "101")
				agencyList.DataSource = lookup.GetSaList(programId, formId, Convert.ToInt32(stateId));
			else
				agencyList.DataSource = lookup.GetAgencyList(programId, formId, Convert.ToInt32(stateId));
			
			agencyList.DataTextField = "Display";
			agencyList.DataValueField = "AgencyId";
			agencyList.DataBind();

			if (ViewState["agencyId"] != null) {
				for (int i = 0; i < agencyList.Items.Count; i++) {
					if (agencyList.Items[i].Value == ViewState["agencyId"].ToString()) {
						agencyList.SelectedIndex = i;
					}
				}
			}
			ViewState["agencyId"] = agencyList.SelectedItem.Value;
			UpdateProgramYear();
		}

		private void UpdateProgramYear() {
			programId = programList.SelectedItem.Value;
			formId = formList.SelectedItem.Value;
			agencyId = agencyList.SelectedItem.Value;
			
			int yearStart, yearEnd;
			lookup.GetAgencyProgramFormPeriod(agencyId, programId, formId, out yearStart, out yearEnd);
			ArrayList reportYears = new ArrayList();
			/*
			for (int i = yearStart; i <= yearEnd; i++) {
				reportYears.Add(i.ToString());
			}
			*/
			for (int i = yearEnd; i >= yearStart; i--) {
				reportYears.Add(i.ToString());
			}
			programYearList.DataSource = reportYears;
			programYearList.DataBind();

			if (ViewState["programYear"] != null) {
				for (int i = 0; i < programYearList.Items.Count; i++) {
					if (programYearList.Items[i].Value == ViewState["programYear"].ToString()) {
						programYearList.SelectedIndex = i;
					}
				}
			}

			programYear = Convert.ToInt32(programYearList.SelectedItem.Value);
			ViewState["programYear"] = programYear;

			/*
			 * The Program Year drop-down list defaults to the latest fiscal year.
			 * Therefore yearEnd should be passed to the GetSubmissionFrequency() function instead of yearStart.
			 * It is possible that submission frequency differs for yearStart and yearEnd (e.g. NSIP/NPE, Form 269S).
			 */
			string submissionFrequency = lookup.GetSubmissionFrequency(agencyId, programId, formId, yearEnd);
            reportYearGrant = lookup.GetReportYearGrant(programId, formId); //CR 2208
            ArrayList reportYearsList = new ArrayList();
            for (int i = 0; i < reportYearGrant; i++)
            {
                reportYearsList.Add((programYear+i).ToString());
            }
            
			//txtPeriod.Text = submissionFrequency;
			ShowPeriod(submissionFrequency);

		}

        private void UpdateProgramYearF()
        {
            programId = programList.SelectedItem.Value;
            formId = formList.SelectedItem.Value;
            agencyId = agencyList.SelectedItem.Value;

            int yearStart, yearEnd;
            lookup.GetAgencyProgramFormPeriod(agencyId, programId, formId, out yearStart, out yearEnd);
            //ArrayList reportYears = new ArrayList();
            /*
            for (int i = yearStart; i <= yearEnd; i++) {
                reportYears.Add(i.ToString());
            }
            */
            //for (int i = yearEnd; i >= yearStart; i--)
            //{
            //    reportYears.Add(i.ToString());
            //}
            //programYearList.DataSource = reportYears;
            //programYearList.DataBind();

            //if (ViewState["programYear"] != null)
            //{
            //    for (int i = 0; i < programYearList.Items.Count; i++)
            //    {
            //        if (programYearList.Items[i].Value == ViewState["programYear"].ToString())
            //        {
            //            programYearList.SelectedIndex = i;
            //        }
            //    }
            //}

            programYear = Convert.ToInt32(programYearList.SelectedItem.Value);
            ViewState["programYear"] = programYear;

            /*
             * The Program Year drop-down list defaults to the latest fiscal year.
             * Therefore yearEnd should be passed to the GetSubmissionFrequency() function instead of yearStart.
             * It is possible that submission frequency differs for yearStart and yearEnd (e.g. NSIP/NPE, Form 269S).
             */
            string submissionFrequency = lookup.GetSubmissionFrequency(agencyId, programId, formId, yearEnd);
            reportYearGrant = lookup.GetReportYearGrant(programId, formId); //CR 2208
            ArrayList reportYearsList = new ArrayList();
            for (int i = 0; i < reportYearGrant; i++)
            {
                reportYearsList.Add((programYear + i).ToString());
            }

            //txtPeriod.Text = submissionFrequency;
            //ShowPeriod(submissionFrequency);

        }

		private void ShowPeriod(string period) {
			txtPeriod.Text = period;
			switch (period) {
				case SubmissionFrequency.ANNUAL :
					reportHalfYearList.Visible = false;
					reportQuarterList.Visible = false;
					reportMonthList.Visible = false;
					//lblReportPeriod.Visible = false;
					break;
				case SubmissionFrequency.SEMIANNUAL:
					reportHalfYearList.Visible = true;
					reportQuarterList.Visible = false;
					reportMonthList.Visible = false;
					//lblReportPeriod.Visible = true;
					break;
				case SubmissionFrequency.QUARTER:
					reportHalfYearList.Visible = false;
					reportMonthList.Visible = false;
					FillQuarterList(1, 4);
					reportQuarterList.Visible = true;
					//lblReportPeriod.Visible = true;
					if (ViewState["reportQuarter"] != null) {
						for (int i = 0; i < reportQuarterList.Items.Count; i++) {
							if (reportQuarterList.Items[i].Value == ViewState["reportQuarter"].ToString()) {
								reportQuarterList.SelectedIndex = i;
							}
						}
					}
					break;
				case SubmissionFrequency.MONTH: //SubmissionFrequency.MONTH
					reportHalfYearList.Visible = false;
					reportQuarterList.Visible = false;
					FillMonthList();
					reportMonthList.Visible = true;
					//lblReportPeriod.Visible = true;
					if (ViewState["reportMonth"] != null) {
						for (int i = 0; i < reportMonthList.Items.Count; i++) {
							if (reportMonthList.Items[i].Value == ViewState["reportMonth"].ToString()) {
								reportMonthList.SelectedIndex = i;
							}
						}
					}
					break;
                default:
                    reportHalfYearList.Visible = false;
					reportQuarterList.Visible = false;
					reportMonthList.Visible = false;
                    break;

			}
		}

		private void FillMonthList() {
			int timeYear = Convert.ToInt32(programYearList.SelectedItem.Value);
			reportMonthList.Items.Clear();
			for (int i = 10; i <= 12; i++) {
				reportMonthList.Items.Add(new ListItem(new System.DateTime(timeYear, i, 1).ToString("MMMM") + " " + (timeYear - 1).ToString(), (((timeYear - 1) * 100) + i).ToString()));
			}
			for (int i = 1; i <= 9; i++) {
				reportMonthList.Items.Add(new ListItem(new System.DateTime(timeYear, i, 1).ToString("MMMM") + " " + timeYear.ToString(), ((timeYear * 100) + i).ToString()));
			}
		}

        
        private void FillQuarterList(int startQuarter, int endQuarter) {
			reportQuarterList.Items.Clear();
            if (tabName.ToUpper() == "FORMVIEW")
           
                for (int i = 0; i < reportYearGrant; i++)
                {
			        for (int j = startQuarter; j <= endQuarter; j++) {
                    //reportQuarterList.Items.Add(new ListItem("Quarter " + i.ToString(), i.ToString()));
                        reportQuarterList.Items.Add(new ListItem("FY" + (programYear + i).ToString() + " Q" + j.ToString(), (programYear + i).ToString()+j.ToString()));
			    }
             }
          
            else
               
                 for (int j = startQuarter; j <= endQuarter; j++) {
                    reportQuarterList.Items.Add(new ListItem("Quarter " + j.ToString(), j.ToString()));
                 }
		}

		protected void programList_SelectedIndexChanged(object sender, System.EventArgs e) {
			UpdateForm();
		}

		protected void formList_SelectedIndexChanged(object sender, System.EventArgs e) {
			//UpdateAgency();
			UpdateState();
		}

		protected void stateList_SelectedIndexChanged(object sender, System.EventArgs e) 
		{
			UpdateAgency();
		}

		protected void agencyList_SelectedIndexChanged(object sender, System.EventArgs e) {
			UpdateProgramYear();
		}

		protected void reportQuarterList_SelectedIndexChanged(object sender, System.EventArgs e) {
			ViewState["reportQuarter"] = reportQuarterList.SelectedItem.Value;
		}

		protected void reportMonthList_SelectedIndexChanged(object sender, System.EventArgs e) {
			ViewState["reportMonth"] = reportMonthList.SelectedItem.Value;
		}


		protected void programYearList_SelectedIndexChanged(object sender, System.EventArgs e) {
			programId = programList.SelectedItem.Value;
			formId = formList.SelectedItem.Value;
			agencyId = agencyList.SelectedItem.Value;
			programYear = Convert.ToInt32(programYearList.SelectedItem.Value);
			ViewState["programYear"] = programYear;
			ShowPeriod(lookup.GetSubmissionFrequency(agencyId, programId, formId, programYear));
		}

		private void SetSearchCriteria() {
			ViewState["SearchProgramId"] = programList.SelectedItem.Value;
			ViewState["SearchFormId"] = formList.SelectedItem.Value;
			ViewState["SearchAgencyId"] = agencyList.SelectedItem.Value;
			ViewState["SearchProgramYear"] = programYearList.SelectedItem.Value;
			ViewState["SearchReportHalfYear"] = reportHalfYearList.SelectedItem.Value;
			ViewState["SearchReportQuarter"] = (reportQuarterList.Items.Count > 0) ? Convert.ToInt32(reportQuarterList.SelectedItem.Value) : 0;
			ViewState["SearchReportMonth"] = (reportMonthList.Items.Count > 0) ? Convert.ToInt32(reportMonthList.SelectedItem.Value) : 0; 
			ViewState["SearchSubmissionFrequency"] = txtPeriod.Text;
			ViewState["SearchIncludeEstimate"] = chkEstimate.Checked;
		}

		private void UpdateGrid() {
//			programId = programList.SelectedItem.Value;
//			formId = formList.SelectedItem.Value;
//			agencyId = agencyList.SelectedItem.Value;
//			programYear = Convert.ToInt32(programYearList.SelectedItem.Value);
//			int reportHalfYear = Convert.ToInt32(reportHalfYearList.SelectedItem.Value);
//			int reportQuarter = (reportQuarterList.Items.Count > 0) ? Convert.ToInt32(reportQuarterList.SelectedItem.Value) : 0;
//			int reportMonth = (reportMonthList.Items.Count > 0) ? Convert.ToInt32(reportMonthList.SelectedItem.Value) : 0; 
//			string submissionFrequency = txtPeriod.Text;
//			bool includeEstimate = chkEstimate.Checked;
			/*
			 * Use search criteria specified for the most recent Search button command (as 
			 * retained in ViewState) and not from values currently in the edit fields (which
			 *  may have been changed by the user since the last Search command was executed.)
			 */
			programId = ViewState["SearchProgramId"].ToString();
			formId = ViewState["SearchFormId"].ToString();
			agencyId = ViewState["SearchAgencyId"].ToString();
			programYear = Convert.ToInt32(ViewState["SearchProgramYear"]);
			int reportHalfYear = Convert.ToInt32(ViewState["SearchReportHalfYear"]);
            int reportQuarter = Convert.ToInt32(ViewState["SearchReportQuarter"]);
			int reportMonth = Convert.ToInt32(ViewState["SearchReportMonth"]);
			string submissionFrequency = ViewState["SearchSubmissionFrequency"].ToString();
			bool includeEstimate = Convert.ToBoolean(ViewState["SearchIncludeEstimate"]);
            int reportYear = programYear;
			DataSet ds;
			SubmissionSearch search = new SubmissionSearch();
            if (tabName.ToUpper() == "FORMVIEW")
            {
                if (reportQuarter > 0)
                {
                    reportQuarter = Convert.ToInt32(ViewState["SearchReportQuarter"].ToString().Substring(4));
                    reportYear = Convert.ToInt32(ViewState["SearchReportQuarter"].ToString().Substring(0, 4));
                }
                ds = search.SearchSubmissionSpecificFormView(programId, formId, agencyId, submissionFrequency, programYear, reportHalfYear, reportQuarter, reportMonth, includeEstimate, reportYear);
            }
            else
                ds = search.SearchSubmissionSpecific(programId, formId, agencyId, submissionFrequency, programYear, reportHalfYear, reportQuarter, reportMonth, includeEstimate);

			ds = ConvertDisplay.UpdateDataSet(ds, "ProgramId", 0, "ProgramId");	

			gridSearch.DataSource = ds.Tables[0].DefaultView;
			int recordCount = ds.Tables[0].Rows.Count;
			if (recordCount >= 100) {
				lblGrid.Text = "Found more than 100 records. Retrieve only first 100 records";
				lblGrid.ForeColor = Color.Red;
			} else {
				lblGrid.Text = "Found: " + recordCount.ToString() + " record(s)";
				lblGrid.ForeColor = Color.Black;
			}
			gridSearch.DataBind();
		}

		private void gridSearch_SelectedIndexChanged(object sender, System.EventArgs e)
		{
		
		}

	}
}
