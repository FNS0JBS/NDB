/*
 * GeneralSearch
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Submission/NewSubmissionSearch.aspx.cs 1     6/03/13 2:11p Jshi $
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

namespace Ndb8.Web.Submission 
{

	/// <summary>
	/// Summary description for GeneralSearch.
	/// </summary>
	public partial class NewSubmissionSearch : PageBase 
	{

		private const string COL_FORCYMONTH = "ForCYMonth";
		private const string COL_ONCYMONTH = "OnCYMonth";
		private const string COL_AGENCYID = "AgencyId";
		private const string COL_SUBMISSIONTYPEID = "SubmissionTypeId";
		private const string COL_REVISION = "Revision";

		protected string sortString, sortField, sortOrder;



		protected void Page_Load(object sender, System.EventArgs e) 
		{

			if (IsSignIn) 
			{
				if (!IsPostBack) 
				{
					txtSortField.Text = "ProgramId, FormId, ForCYMonth, OnCYMonth, AgencyId, SubmissionTypeId, Revision";
					txtSortOrder.Text = "ASC, ASC, DESC, DESC, ASC, DESC, DESC";
					txtCYMonth.Text = DateTimeConversion.UTCConversion.ConvertUTCToEST().Year.ToString()+DateTimeConversion.UTCConversion.ConvertUTCToEST().Month.ToString("00");
					compareFlag.Items.Add("Within");
					compareFlag.Items.Add("Later Than");
					compareFlag.SelectedIndex = 0;
				} 
				else 
				{
					sortField = txtSortField.Text.Replace(" ", "").ToUpper();
					sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();

					try
					{
						if (Convert.ToInt32(txtCYMonth.Text) > 0)
							UpdateGrid(); 
					}
					catch
					{
						lblGrid.Text = "Invalid  Modify Date!";
						lblGrid.ForeColor = Color.Red;
							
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

		private void UpdateGrid() 
		{
			SubmissionSearch search = new SubmissionSearch();
			DataSet ds = search.SearchNewSubmission(txtForm.Text, txtProgram.Text, txtAgency.Text, txtCYMonth.Text, getLastFY(), txtSubmissionType.Text, GetSortString(sortField, sortOrder), compareFlag.SelectedItem.Text);
			DataView dv = new DataView(ds.Tables[0]);
			
			gridSearch.DataSource = dv;

			gridSearch.DataSource = ds.Tables[0].DefaultView;
			int recordCount = ds.Tables[0].Rows.Count;
			if (recordCount >= 100) 
			{
				lblGrid.Text = "Found more than 100 records. Retrieve only first 100 records";
				lblGrid.ForeColor = Color.Red;
			} 
			else 
			{
				lblGrid.Text = "Found: " + recordCount.ToString() + " record(s)";
				lblGrid.ForeColor = Color.Black;
			}
			gridSearch.DataBind();

		}

		protected void ItemDataBound(object sender, DataGridItemEventArgs e) 
		{
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) 
			{

				item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7';this.style.cursor='pointer'");
				item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
				//item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[2].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "&type=form'");
				item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[2].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "'");
			}
		}

		protected void ItemCreated(object sender, DataGridItemEventArgs e) 
		{

			Char[] delimiter = new Char[] {','};
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);

			for (int i = 0; i < e.Item.Controls.Count; i++) 
			{
				if (e.Item.ItemType == ListItemType.Header) 
				{
					//if ((e.Item.Cells[i].Controls.Count > 0) && e.Item.Cells[i].Controls[0].ToString() == "System.Web.UI.WebControls.DataGridLinkButton") {
					//if (e.Item.Attributes["SortExpression"] == e.Item.Cells[i].SortExpression) {
					if ((e.Item.Cells[i].Controls.Count > 0)) 
					{
						int ind = Array.IndexOf(aSortField, ((LinkButton)e.Item.Cells[i].Controls[0]).CommandArgument.ToUpper());
						if (ind >= 0) 
						{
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

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		{
			gridSearch.CurrentPageIndex = e.NewPageIndex;
			UpdateGrid();
		}

		protected void SortCommand(object source, DataGridSortCommandEventArgs e) 
		{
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
			for (int i=0; i < aSortOrder.Length; i++) 
			{
				str.Append(aSortOrder[i].Trim() + ",");
			}
			sortOrder = str.ToString().Trim(delimiter);
		//	txtSortOrder.Text = sortOrder;
			//Response.Write(GetSortString(sortField, sortOrder));
			UpdateGrid();
		}

		private string GetSortString(string sortField, string sortOrder) 
		{
			System.Text.StringBuilder str = new System.Text.StringBuilder();
			Char[] delimiter = new Char[] {','};
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);
			for (int i=0; i < aSortField.Length; i++) 
			{
				str.Append(aSortField[i].Trim() + " " + aSortOrder[i].Trim() + ",");
			}
			return str.ToString().Trim(delimiter);
		}

		private void ButtonSearch_Click(object sender, System.EventArgs e) 
		{
			//Response.Write("TestClick");
			UpdateGrid();
		}


		private int getLastFY()
		{
			int cyMonth= Convert.ToInt32(txtCYMonth.Text);
			if (cyMonth % 100 == 12)
				cyMonth= cyMonth/100 -1;
			else
				cyMonth= cyMonth/100 -2;
			return cyMonth*100+9;
		}

/*
		public DataSet SearchNewSubmission(string programId, string formId, string agencyId, string CYMonth, string submissionTypeId, string sortString) 
		{
			string sqlString = GetSearchSubmissionSQL(formId, programId, agencyId, "", "", submissionTypeId, "", false, sortString);
			
			int posOfOrder = sqlString.IndexOf ("ORDER BY");
			int posOfWhere = sqlString.IndexOf("WHERE");
			string sFilter = "StatusId = 'P' AND ForCYMonth < 200110 AND Year(SignDate)=2003 AND Month(SignDate) = 10  ";

			StringBuilder sql= new StringBuilder(sqlString);
			sql.Insert(posOfOrder, ((posOfWhere > 0) ? (" AND " + sFilter ): ( " WHERE " + sFilter)));
			
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString());
		}

*/

	}
}
