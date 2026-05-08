/*
 * GeneralSearch
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Submission/GeneralSearch.aspx.cs 1     6/03/13 2:11p Jshi $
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

namespace Ndb8.Web.Submission {

	/// <summary>
	/// Summary description for GeneralSearch.
	/// </summary>
	public partial class GeneralSearch : PageBase {

		private const string COL_FORCYMONTH = "ForCYMonth";
		private const string COL_ONCYMONTH = "OnCYMonth";
		private const string COL_AGENCYID = "AgencyId";
		private const string COL_SUBMISSIONTYPEID = "SubmissionTypeId";
		private const string COL_REVISION = "Revision";
		
		protected System.Web.UI.WebControls.ImageButton imgProg;
	//	protected System.Web.UI.WebControls.DropDownList helpList;
		//protected System.Web.UI.WebControls.DropDownList sortList;


		protected string sortString, sortField, sortOrder;

		protected void Page_Load(object sender, System.EventArgs e) {
			if (IsSignIn) {

				if (NdbUser.ShowEstimate == false) {
					chkEstimate.Visible = false;
					chkEstimate.Checked = false;
				}

				if (!IsPostBack) {
					txtSortField.Text = "S.ProgramId, S.FormId, S.ForCYMonth, S.OnCYMonth, S.AgencyId, S.SubmissionTypeId, S.Revision";
					txtSortOrder.Text = "ASC, ASC, DESC, DESC, ASC, DESC, DESC";
				} else {
					sortField = txtSortField.Text.Replace(" ", "").ToUpper();
					sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();

					/*
					 * The following line of code is not necessary now that datagrid's 
					 * EnableViewState property is set to True.
					 */
					//UpdateGrid(); //Dont know why, but UpdateGrid() executes 2 times for click on sortable column header.


					//If we not do this, the SortCommand will not be fired.
					/*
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

		private void UpdateGrid() {
			/*
			 * Update datagrid using criteria saved in ViewState, which contains
			 * criteria used for the most recently executed search.  This distinguishes
			 * from criteria currently displayed on screen, which the user may have modified
			 * since the most recently executed search.
			 */
			string ProgramId = ViewState["ProgramId"].ToString();
			string FormId = ViewState["FormId"].ToString();
			string AgencyId = ViewState["AgencyId"].ToString();
			string ForCYMonth = ViewState["ForCYMonth"].ToString();
			string OnCYMonth = ViewState["OnCYMonth"].ToString();
			string SubmissionType = ViewState["SubmissionType"].ToString();
            string Revision = ViewState["Revision"].ToString();
            if (Revision.Length > 2)
                Revision = Revision.Substring(0, 2);
            var Re= Revision;
            int numRe;
            if (Re=="")
            { }
            else if (!int.TryParse(Re, out numRe))
                Revision = "100";

			bool IncludeEstimate = Convert.ToBoolean(ViewState["IncludeEstimate"]);

			SubmissionSearch search = new SubmissionSearch();
//			//DataSet ds = search.SearchSubmission(txtForm.Text, txtProgram.Text, txtAgency.Text, txtForCYMonth.Text, txtOnCYMonth.Text, txtSubmissionType.Text, txtRevision.Text, chkEstimate.Checked);
//			DataSet ds = search.SearchSubmission(txtForm.Text, txtProgram.Text, txtAgency.Text, txtForCYMonth.Text, txtOnCYMonth.Text, txtSubmissionType.Text, txtRevision.Text, chkEstimate.Checked, GetSortString(sortField, sortOrder));
			DataSet ds = search.SearchSubmission("", "", "", "","", "", "100",
                                                 IncludeEstimate, GetSortString(sortField, sortOrder)); ;
			AgencyId = AgencyId.Trim();
            if (ProgramId.Contains("'")|| FormId.Contains("'") || AgencyId.Contains("'") || ForCYMonth.Contains("'") || OnCYMonth.Contains("'") || SubmissionType.Contains("'") || Revision.Contains("'"))
            {
              
            }
            else
            {

                if ((AgencyId == "1") || (AgencyId == "2") || (AgencyId == "3") || (AgencyId == "4") ||
                    (AgencyId == "5") || (AgencyId == "6") || (AgencyId == "7") || (AgencyId == "8"))
                {
                    /*
                     * If the AgencyId string is a single digit between 1 and 8 (inclusive), then the
                     * user is specifying a region.  Region Code 1 through 8 are used as frontend search criteria
                     * in order to maintain consistency with NDB7.  We need to convert NDB7 Region Code value to
                     * the NDB8 equivalent (by subtracting 9).
                     */
                    AgencyId = Convert.ToString((Convert.ToInt32(AgencyId) - 9));
                    ds = search.SearchSubmissionByRegion(FormId, ProgramId, AgencyId, ForCYMonth,
                                                         OnCYMonth, SubmissionType, Revision,
                                                         IncludeEstimate, GetSortString(sortField, sortOrder));
                }
                else
                {
                    ds = search.SearchSubmission(FormId, ProgramId, AgencyId, ForCYMonth,
                                                 OnCYMonth, SubmissionType, Revision,
                                                 IncludeEstimate, GetSortString(sortField, sortOrder));
                }
            }
                //DataView dv = new DataView(ds.Tables[0]);
                //dv.Sort = "ProgramId, FormId, ForCYMonth DESC, OnCYMonth DESC, AgencyId, SubmissionTypeId DESC, Revision DESC";
                //gridSearch.DataSource = dv;

            ds = ConvertDisplay.UpdateDataSet(ds, "ProgramId", 0, "ProgramId");

           	gridSearch.DataSource = ds.Tables[0].DefaultView;

			int recordCount = ds.Tables[0].Rows.Count;
			if (recordCount >= 200) {
				lblGrid.Text = "Found more than 200 records. Retrieve only first 200 records";
				lblGrid.ForeColor = Color.Red;
			} else {
				lblGrid.Text = "Found: " + recordCount.ToString() + " record(s)";
				lblGrid.ForeColor = Color.Black;
			}
			gridSearch.DataBind();
		}

		protected void ItemDataBound(object sender, DataGridItemEventArgs e) {
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) {

				item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7';this.style.cursor='pointer'");
				item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
				//item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[2].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "&type=form'");
				//item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[2].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "'"); JB changed for FormName on March 21, 2006
                if (item.Cells[14].Text.Trim() == "640")
                {
                    item.Attributes.Add("onclick", "window.open('getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[14].Text.Trim() + " &program=" + item.Cells[1].Text.Trim() + " &version=" + item.Cells[3].Text.Trim() + "&onCYMonth=" + item.Cells[6].Text.Trim() + "');");
                }
                else 
				item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[14].Text.Trim() + " &program="+item.Cells[1].Text.Trim()+" &version=" + item.Cells[3].Text.Trim() + "&onCYMonth=" + item.Cells[6].Text.Trim()+ "'");

				//LinkButton button = (LinkButton)e.Item.Cells[0].Controls[0];
				//item.Attributes["onclick"] = Page.GetPostBackClientHyperlink(button, "");
				//HyperLinkColumn button = (HyperLinkColumn)e.Item.Cells[0].Controls[0];
				//item.Attributes["onclick"] = Page.GetPostBackClientHyperlink(button, "");
			}
		}

		protected void ItemCreated(object sender, DataGridItemEventArgs e) {
			Char[] delimiter = new Char[] {','};
			sortField = txtSortField.Text.Replace(" ", "").ToUpper();
			sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();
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
						}
					}
				}
			}
		}

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) {
			gridSearch.CurrentPageIndex = e.NewPageIndex;
			UpdateGrid();
		}

		protected void SortCommand(object source, DataGridSortCommandEventArgs e) {
			//Response.Write(e.SortExpression);
			//PrepareSortingString(e.SortExpression);
			//Response.Write(gridSearch.Attributes["SortingFields"]);
			//Response.Write(gridSearch.Attributes["SortingOrders"]);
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
			//Response.Write(GetSortString(sortField, sortOrder));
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

		
		protected void ButtonSearch_Click(object sender, System.EventArgs e) {
			gridSearch.CurrentPageIndex = 0;

			/*
			 * Save search criteria to ViewState
			 */
			string strProgramId = txtProgram.Text.ToUpper();
			strProgramId=ConvertDisplay.SwitchDisplay(strProgramId, 1, "ProgramId");
            
//			ViewState["ProgramId"] = txtProgram.Text;
			ViewState["ProgramId"] = strProgramId;

			ViewState["FormId"] = txtForm.Text;
			ViewState["AgencyId"] = txtAgency.Text;
			ViewState["ForCYMonth"] = txtForCYMonth.Text;
			ViewState["OnCYMonth"] = txtOnCYMonth.Text;
			ViewState["SubmissionType"] = txtSubmissionType.Text;
			ViewState["Revision"] = txtRevision.Text;
			ViewState["IncludeEstimate"] = chkEstimate.Checked;

			UpdateGrid();
		}

		protected void gridSearch_SelectedIndexChanged(object sender, System.EventArgs e)
		{
		
		}

	}
}
