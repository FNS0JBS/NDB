/*
 * AggregateSearch
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Submission/AggregateSearch.aspx.cs 1     6/03/13 2:11p Jshi $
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
using Ndb8.Web;
using Ndb8.Business;

namespace Ndb8.Web.Submission {
	/// <summary>
	/// Summary description for AggregateSearch.
	/// </summary>
	public partial class AggregateSearch : PageBase {


		private string programId, programGroupType, formId, timeId, locationId, timeType, locationType;
		private string stateId;
		private char[] separator = new Char[]{','};

		Lookup lookup = new Lookup();
		DataSet ds;

		protected void Page_Load(object sender, System.EventArgs e) {

			if (IsSignIn) {

				if (!IsPostBack) {
					
					locationTypeList.Items.Add(new ListItem("US level", "U"));
					locationTypeList.Items.Add(new ListItem("Region level", "R"));
					locationTypeList.Items.Add(new ListItem("State level", "S"));
					locationTypeList.Items.Add(new ListItem("Agency level", "A"));

					timeTypeList.Items.Add(new ListItem("Yearly level", "Y"));
					timeTypeList.Items.Add(new ListItem("Quarterly level", "Q"));
					timeTypeList.Items.Add(new ListItem("Monthly level", "M"));

//					programList.DataSource = lookup.GetProgramAggregateList();
					DataSet dsProgram = lookup.GetProgramAggregateList();
//					programList.DataSource = dsProgram;

					DataView dv = ConvertDisplay.UpdateDataSetView(dsProgram, "Display", 0, "ProgramId");
					programList.DataSource = dv;

					programList.DataTextField = "Display";
					programList.DataValueField = "ProgramId";
					programList.DataBind();

//					programGroupTypeList.DataSource = lookup.GetProgramAggregateList();
					programGroupTypeList.DataSource = dv;

					programGroupTypeList.DataTextField = "Display";
					programGroupTypeList.DataValueField = "ProgramGroupType";
					programGroupTypeList.DataBind();

					locationRegionList.DataSource = lookup.GetRegionList();
					locationRegionList.DataTextField = "Display";
					locationRegionList.DataValueField = "RegionId";
					locationRegionList.DataBind();

					/*
					locationStateList.DataSource = lookup.GetStateList();
					locationStateList.DataTextField = "Display";
					locationStateList.DataValueField = "StateId";
					locationStateList.DataBind();
					*/

					locationRegionList.Visible = false;
					locationStateList.Visible = false;
					locationAgencyList.Visible = false;

					timeQuarterList.Visible = false;
					timeMonthList.Visible = false;

					programId = programList.SelectedItem.Value;
					locationType = locationTypeList.SelectedItem.Value;
					timeType = timeTypeList.SelectedItem.Value;

					UpdateForm();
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

	
		private void UpdateForm() {
			programId = programList.SelectedItem.Value;
			programGroupType = programGroupTypeList.Items[programList.SelectedIndex].Value;

			ds = lookup.GetFormAggregateList(programId, programGroupType);
//Added by Kavitha to remove form 648 from the summary list since it does not have a Stylesheet.
			for (int i=0; i<ds.Tables[0].Rows.Count; i++)
			{
				if (ds.Tables[0].Rows[i][0].ToString() == "648")
				{
					ds.Tables[0].Rows[i].Delete();
					break;
				}
			}

			formList.DataSource = ds;
			formList.DataTextField = "Display";
			formList.DataValueField = "FormId";
			formList.DataBind();

			if (formList.Items.Count > 0) {
				formList.Enabled = true;
				formId = formList.SelectedItem.Value;
				//agencyList.Enabled = true;
				UpdateState();
				UpdateAgency();
				UpdateTimeYear();
			} else {
				formList.Enabled = false;
				//agencyList.Enabled = false;
			}
		}

		private void UpdateState() {
			programId = programList.SelectedItem.Value;
			programGroupType = programGroupTypeList.Items[programList.SelectedIndex].Value;
			formId = formList.SelectedItem.Value;
			locationType = locationTypeList.SelectedItem.Value;
			if (locationType == "S" || locationType == "A" ||locationStateList.SelectedItem == null) {
				locationStateList.DataSource = lookup.GetStateAggregateList(programId, formId, programGroupType);
				locationStateList.DataTextField = "Display";
				locationStateList.DataValueField = "StateId";
				locationStateList.DataBind();
			}
		}

		private void UpdateAgency() {
			programId = programList.SelectedItem.Value;
			programGroupType = programGroupTypeList.Items[programList.SelectedIndex].Value;
			formId = formList.SelectedItem.Value;

			//if(locationStateList.SelectedItem != null)
			if(locationStateList.Items.Count > 0)
			{
				stateId = locationStateList.SelectedItem.Value;
				locationType = locationTypeList.SelectedItem.Value;
				if (locationType == "A") 
				{
					locationAgencyList.DataSource = lookup.GetAgencyAggregateList(programId, formId, Convert.ToInt32(stateId), programGroupType);
					locationAgencyList.DataTextField = "Display";
					locationAgencyList.DataValueField = "AgencyId";
					locationAgencyList.DataBind();
					locationAgencyList.Visible = true;
				}
			}
			else
			{
				locationAgencyList.Visible = false;
				locationAgencyList.DataSource = null;
				locationAgencyList.DataBind();
			}
		}

		private void UpdateTimeYear() {
			//int yearStart, yearEnd;
			formId = formList.SelectedItem.Value;
			/*
			lookup.GetFormFiscalYear(formId, out yearStart, out yearEnd);
			ArrayList reportYears = new ArrayList();
			timeYearList.Items.Clear();
			for (int i = yearStart; i <= yearEnd; i++) {
				timeYearList.Items.Add(i.ToString());
			}
			*/

			UpdateTimeTypeList();
			

			timeYearList.DataSource = lookup.GetFormFiscalYear(formId);
			timeYearList.DataTextField = "FiscalYear";
			timeYearList.DataValueField = "YearVersion";
			timeYearList.DataBind();
		}



		private void UpdateTimeTypeList(){
				
			string multiGY269s = lookup.GetQuarter269SMultiGrantYear();
			timeTypeList.Items.Clear();
			
			if (formId.Equals("498") ||formId.Equals("798")||formId.Equals("388"))
			{
				timeTypeList.Items.Add(new ListItem("Monthly level", "M"));
			}
			else if (formId.Equals("586A") ||formId.Equals("586B")||formId.Equals("259")||formId.Equals("583"))
			{
				timeTypeList.Items.Add(new ListItem("Quarterly level", "Q"));
				timeTypeList.Items.Add(new ListItem("Monthly level", "M"));
			}				
			else if (formId.Equals("269S") & multiGY269s.IndexOf(programId)>-1)
			{
				timeTypeList.Items.Add(new ListItem("Quarterly level", "Q"));
			}
			else
			{
				timeTypeList.Items.Add(new ListItem("Yearly level", "Y"));
				timeTypeList.Items.Add(new ListItem("Quarterly level", "Q"));
				timeTypeList.Items.Add(new ListItem("Monthly level", "M"));
			}

			populateTime();

		}

		private void UpdateTimeQuarter() {
			if (timeTypeList.SelectedItem.Value == "Q") {
				//int timeYear = Convert.ToInt32(timeYearList.SelectedItem.Value);
				timeQuarterList.Items.Clear();
				/*
				timeQuarterList.Items.Add(new ListItem("Quarter 1", (((timeYear - 1) * 100) + 12).ToString()));
				for (int i = 2; i <= 4; i++) {
					timeQuarterList.Items.Add(new ListItem("Quarter " + i.ToString(), ((timeYear * 100) + ((i - 1) * 3)).ToString()));
				}
				*/
				for (int i = 1; i <= 4; i++) {
					timeQuarterList.Items.Add(new ListItem("Quarter " + i.ToString(), timeYearList.SelectedItem.Value.Split(separator)[0] + "Q" + i.ToString()));
				}
			}
		}

		private void UpdateTimeMonth() {
			if (timeTypeList.SelectedItem.Value == "M") {
				int timeYear = Convert.ToInt32(timeYearList.SelectedItem.Value.Split(separator)[0]);
				timeMonthList.Items.Clear();
				for (int i = 10; i <= 12; i++) {
					timeMonthList.Items.Add(new ListItem(new System.DateTime(timeYear, i, 1).ToString("MMMM") + " " + (timeYear - 1).ToString(), (((timeYear - 1) * 100) + i).ToString()));
				}
				for (int i = 1; i <= 9; i++) {
					timeMonthList.Items.Add(new ListItem(new System.DateTime(timeYear, i, 1).ToString("MMMM") + " " + timeYear.ToString(), ((timeYear * 100) + i).ToString()));
				}
			}
		}

		protected void programList_SelectedIndexChanged(object sender, System.EventArgs e) {
			UpdateForm();
		}

		protected void formList_SelectedIndexChanged(object sender, System.EventArgs e) {
			UpdateState();
			UpdateAgency();
			UpdateTimeYear();
		}

		protected void locationTypeList_SelectedIndexChanged(object sender, System.EventArgs e) {
			locationType = locationTypeList.SelectedItem.Value;
			switch (locationType) {
				case "U" :
					locationRegionList.Visible = false;
					locationStateList.Visible = false;
					locationAgencyList.Visible = false;
					break;
				case "R" :
					locationRegionList.Visible = true;
					locationStateList.Visible = false;
					locationAgencyList.Visible = false;
					break;
				case "S" :
					locationRegionList.Visible = false;
					locationStateList.Visible = true;
					locationAgencyList.Visible = false;
					UpdateState();
					break;
				case "A" :
					locationRegionList.Visible = false;
					locationStateList.Visible = true;
					locationAgencyList.Visible = true;
					UpdateState();
					UpdateAgency();
					break;
			}
		}

		protected void timeTypeList_SelectedIndexChanged(object sender, System.EventArgs e) {
			populateTime();
		}



		private void populateTime(){
			timeType = timeTypeList.SelectedItem.Value;
			switch (timeType) 
			{
				case "Y" :
					timeYearList.Visible = true;
					timeQuarterList.Visible = false;
					timeMonthList.Visible = false;
					break;
				case "Q" :
					timeYearList.Visible = true;
					timeQuarterList.Visible = true;
					timeMonthList.Visible = false;
					UpdateTimeQuarter();
					break;
				case "M" :
					timeYearList.Visible = true;
					timeQuarterList.Visible = false;
					timeMonthList.Visible = true;
					UpdateTimeMonth();
					break;
			}
		}

		private void locationRegionList_SelectedIndexChanged(object sender, System.EventArgs e) {
		}

		protected void locationStateList_SelectedIndexChanged(object sender, System.EventArgs e) {
			UpdateAgency();
		}

		protected void timeYearList_SelectedIndexChanged(object sender, System.EventArgs e) {
			UpdateTimeQuarter();
			UpdateTimeMonth();
		}

		protected void ButtonGetReport_Click(object sender, System.EventArgs e) {
			programId = programList.SelectedItem.Value;
			formId = formList.SelectedItem.Value;
            if (formId.Length > 10)
                formId = formId.Substring(0, 10);
            switch (locationTypeList.SelectedItem.Value) {
				case "U" : locationId = "0"; break;
				case "R" : locationId = locationRegionList.SelectedItem.Value; break;
				case "S" : locationId = locationStateList.SelectedItem.Value; break;
				case "A" : locationId = locationAgencyList.SelectedItem.Value; break;
			}
			switch (timeTypeList.SelectedItem.Value) {
				case "Y" : timeId = timeYearList.SelectedItem.Value.Split(separator)[0]; break;
				case "Q" : timeId = timeQuarterList.SelectedItem.Value; break;
				case "M" : timeId = timeMonthList.SelectedItem.Value; break;
			}
			string version = timeYearList.SelectedItem.Value.Split(separator)[1];
            if (version.Length > 6)
                version = version.Substring(0, 6);
            string url = "GetSubmission.aspx?program=" + programId + "&form=" + formId + "&time=" + timeId + "&location=" + locationId + "&version=" + version;
			Response.Redirect(url, true);

			/*
			Response.Write(programId);
			Response.Write(formId);
			Response.Write(locationId);
			Response.Write(timeId);
			Response.Write(version);
			*/

		}


		protected void ButtonXml_Click(object sender, System.EventArgs e) {
			programId = programList.SelectedItem.Value;
			formId = formList.SelectedItem.Value;
            if (formId.Length > 10)
                formId = formId.Substring(0, 10);
            switch (locationTypeList.SelectedItem.Value) {
				case "U" : locationId = "0"; break;
				case "R" : locationId = locationRegionList.SelectedItem.Value; break;
				case "S" : locationId = locationStateList.SelectedItem.Value; break;
				case "A" : locationId = locationAgencyList.SelectedItem.Value; break;
			}
			switch (timeTypeList.SelectedItem.Value) {
				case "Y" : timeId = timeYearList.SelectedItem.Value.Split(separator)[0]; break;
				case "Q" : timeId = timeQuarterList.SelectedItem.Value; break;
				case "M" : timeId = timeMonthList.SelectedItem.Value; break;
			}
			string version = timeYearList.SelectedItem.Value.Split(separator)[1];
            if (version.Length > 6)
                version = version.Substring(0, 6);
            string url = "GetSubmission.aspx?program=" + programId + "&form=" + formId + "&time=" + timeId + "&location=" + locationId + "&version=" + version + "&type=x";
			Response.Redirect(url, true);
		}


	}
}
