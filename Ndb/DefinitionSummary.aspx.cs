using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;

using Ndb8.Common;
using Ndb8.Web;
using Ndb8.DataAccess ;

namespace Ndb8.Web.Ndb {
	/// <summary>
	/// Summary description for DataDefinitionSummary.
	/// </summary>
	public partial class DataDefinitionSummary : PageBase {
	
		protected void Page_Load(object sender, System.EventArgs e){
			if (IsSignIn) {
				if ( !IsPostBack){
					txtSortField.Text = "Program, ToBeReviewed, ToBeConfirmed, Completed, Total";
					txtSortOrder.Text = "ASC, ASC, ASC,ASC, ASC";
					UpdateGrid("");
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
			this.dgSummary.SortCommand += new System.Web.UI.WebControls.DataGridSortCommandEventHandler(this.dgSummary_SortCommand);

		}
		#endregion

		private void UpdateGrid(string sortOrder){
			string sql = @"

				SELECT EP.ProgramId, EC.Description Program, 
					SUM(CASE When ED.Status IS NULL THEN 1 ELSE 0 END)	ToBeReviewed,
					SUM(CASE When ED.Status = 'Review' THEN 1 ELSE 0 END)	ToBeConfirmed,
					SUM(CASE When ED.Status = 'Complete' THEN 1 ELSE 0 END) Completed,
					COUNT(*) total
				FROM TElementDefinition ED 
					INNER JOIN 
					(
 					SELECT E.ElementId, EEC.Description, ECR.ElementCategoryId ProgramId
					FROM TElement E INNER JOIN TElement_ElementCategory EEC ON E.ElementId = EEC.ElementId
						INNER JOIN TElementCategoryRelation ECR ON EEC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = 'program'
					
					UNION
					
					SELECT E.ElementId, EEC.Description, ECR.ElementCategoryId ProgramId
					FROM TElement E INNER JOIN TElement_ElementCategory EEC ON E.ElementId = EEC.ElementId
						INNER JOIN TElementCategoryRelation ECR1 ON EEC.ElementCategoryId = ECR1.ElementCategoryId
						INNER JOIN TElementCategoryRelation ECR ON ECR1.ElementCategoryParent = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = 'program'
					
					UNION
					
					SELECT E.ElementId, EEC.Description, ECR.ElementCategoryId ProgramId
					FROM TElement E INNER JOIN TElement_ElementCategory EEC ON E.ElementId = EEC.ElementId
						INNER JOIN TElementCategoryRelation ECR2 ON EEC.ElementCategoryId = ECR2.ElementCategoryId
						INNER JOIN TElementCategoryRelation ECR1 ON ECR2.ElementCategoryParent = ECR1.ElementCategoryId
						INNER JOIN TElementCategoryRelation ECR ON ECR1.ElementCategoryParent = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = 'program'
					) EP  ON  ED.ElementId = EP.ElementId
					INNER JOIN TElementCategory EC ON CAST(EP.ProgramId AS VARCHAR(15)) = CAST(EC.ElementCategoryId AS VARCHAR(15))
				GROUP BY EP.ProgramId, EC.Description
		";

			if (sortOrder == "")
				sortOrder = "ORDER BY EP.ProgramId";
			sql += sortOrder;
	
			DataSet ds= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

			dgSummary.DataSource = ds.Tables[0].DefaultView;
			int recordCount = ds.Tables[0].Rows.Count;
			if (recordCount >= 100) {
				lblGrid.Text = "Found more than 100 records. Retrieve only first 100 records";
				lblGrid.ForeColor = Color.Red;
			} 
			else {
				lblGrid.Text = "Found: " + recordCount.ToString() + " record(s)";
				lblGrid.ForeColor = Color.Black;
			}
			dgSummary.DataBind();
		}


		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e){
			dgSummary.CurrentPageIndex = e.NewPageIndex;
			UpdateGrid("");
		}

		private void dgSummary_SortCommand(object source, System.Web.UI.WebControls.DataGridSortCommandEventArgs e) {
			
			string sortField = txtSortField.Text.Replace(" ", "").ToUpper();
			string sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();

			Char[] delimiter = new Char[] {','};
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);
			// change the order flag for selected column
			int ind = Array.IndexOf(aSortField, e.SortExpression.ToUpper());
			aSortOrder[ind] = (aSortOrder[ind].ToUpper() == "DESC") ? "ASC" : "DESC";

			// save the column order flags
			System.Text.StringBuilder str = new System.Text.StringBuilder();
			for (int i=0; i < aSortOrder.Length; i++) {
				str.Append(aSortOrder[i].Trim() + ",");
			}
			txtSortOrder.Text = str.ToString().Trim(delimiter);

			// update datagrid
			UpdateGrid("Order By " + aSortField[ind] + " " + aSortOrder[ind]);

		}




	}
}
