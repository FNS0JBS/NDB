/*
 * OverDueSubmission
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Submission/OverDueSubmission.aspx.cs 2     6/03/13 3:17p Jshi $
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

using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Web;
using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;




namespace Ndb8.Web.Submission 
{

	/// <summary>
	/// Summary description for GeneralSearch.
	/// </summary>
	public partial class OverDueSubmission : PageBase 
	{

		private const string COL_FORCYMONTH = "ForCYMonth";
		private const string COL_ONCYMONTH = "OnCYMonth";
		private const string COL_AGENCYID = "AgencyId";
		private const string COL_SUBMISSIONTYPEID = "SubmissionTypeId";
		private const string COL_REVISION = "Revision";

		protected string sortString, sortField, sortOrder;
		protected System.Web.UI.WebControls.Label Label2;


		protected void Page_Load(object sender, System.EventArgs e) 
		{

			if (IsSignIn) 
			{
				sortString = "";

				if (!IsPostBack) {
					txtSortField.Text = "ProgramId, FormId, SubmissionTypeId,ForCYMonth, AgencyIdName, DueDate";
					txtSortOrder.Text = "ASC, ASC, ASC,DESC, ASC, DESC";
					UpdateGrid();
					UpdateFormList();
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


		private void UpdateFormList(){

			DataSet ds = (DataSet)Session["MissSubmission"];
			FormList.Items.Clear();
			FormList.Items.Add("ALL");

			string sFormId="";
			DataView dv= ds.Tables[0].DefaultView;
			dv.Sort = "FormId";
			dv.RowFilter = "";

			foreach (DataRowView  dr in dv){
				sFormId = dr["FormId"].ToString();
				if ( FormList.Items.FindByText(sFormId) == null)
					FormList.Items.Add(sFormId);
			}

		}

		private void UpdateGrid() 
		{
			DataSet ds;
			if(Session["MissSubmission"] == null)
			{
//				string sql = @"
//				SELECT S1.ProgramId , S1.FormId , S1.SubmissionTypeId, S1.ForCYMonth, S1.AgencyId+' '+AG.ShortName AgencyIdName, Convert(varchar(10), S1.DueDatabaseCYDate,110) DueDate
//				FROM ( SELECT APFW.ProgramId, APFW.FormId, DD.ForCYMonth, PFS.SubmissionTypeId, APFW.AgencyId, DD.DueDatabaseCYDate
//					FROM TAgency_Program_FormWhen APFW 
//						LEFT OUTER JOIN TPROGRAM_FORM_SUBMISSIONTYPE PFS  ON APFW.ProgramId = PFS.ProgramId AND APFW.FormId=PFS.FormId 
//						LEFT OUTER JOIN TDueDate DD ON PFS.DueRuleId = DD.DueRuleId
//					WHERE DD.DueDatabaseCYDate <= getDate()  AND ( DD.ForCYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd ) 
//						AND NOT ((APFW.FormID = '269FS') AND (APFW.ProgramId = 'FSP.EBTO1.EB'))
//						AND NOT ((PFS.FormId = '203') AND (PFS.ProgramId = 'FMNP') AND (PFS.SubmissionTypeID = 'INITIAL'))
//                        AND (APFW.FormId <> '418' AND APFW.FormId <> '13M')
//					) S1 LEFT OUTER JOIN TSubmission S2 
//				ON S1.ProgramId = S2.ProgramId AND S1.FormId = S2.FormId AND S1.ForCYMonth = S2.ForCYMonth AND S1.SubmissionTypeId = S2.SubmissionTypeId AND S1.AgencyId = S2.AgencyId  
//				INNER JOIN TAgency AG ON S1.AgencyId = AG.AgencyId
//				WHERE S2.ProcessDate IS NULL
//                UNION ALL
//				SELECT S1.ProgramId , S1.FormId , S1.SubmissionTypeId, S1.ForCYMonth, S1.AgencyId+' '+AG.ShortName AgencyIdName, Convert(varchar(10), S1.DueDatabaseCYDate,110) DueDate 
//				FROM ( SELECT APFW.ProgramId, APFW.FormId, DD.ForCYMonth, PFS.SubmissionTypeId, APFW.AgencyId, DD.DueDatabaseCYDate 
//					FROM TAgency_Program_FormWhen APFW 
//						LEFT OUTER JOIN TPROGRAM_FORM_SUBMISSIONTYPE PFS ON APFW.ProgramId = PFS.ProgramId AND APFW.FormId=PFS.FormId 
//						LEFT OUTER JOIN TDueDate DD ON PFS.DueRuleId = DD.DueRuleId 
//					WHERE DD.DueDatabaseCYDate <= getDate() 
//						AND ( DD.ForCYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd ) 
//						AND PFS.SubmissionTypeId ='90D'
//						AND  APFW.FormId='418'
//					) S1 
//				LEFT OUTER JOIN 
//				TSubmission418 S2 ON S1.ProgramId = S2.ProgramId 
//								  AND S1.FormId = S2.FormId 
//								  AND S1.ForCYMonth = S2.ForCYMonth 
//								  AND S1.SubmissionTypeId = S2.SubmissionTypeId 
//								  AND S1.AgencyId = S2.AgencyId 
//				INNER JOIN TAgency AG ON S1.AgencyId = AG.AgencyId 
//				WHERE S2.ProcessDate IS NULL 
//				ORDER BY S1.ProgramId ASC, S1.FormId ASC, S1.SubmissionTypeId ASC, S1.ForCYMonth DESC, AgencyIdName ASC, DueDate DESC
//				";	
				/*
				 * Modified SQL to display only non-FSP (i.e. SNP) overdue submissions.  
				 * Querying of FSP overdue submissions is deferred to the FPRS application. 
				 */
				string sql = @"
				SELECT S1.ProgramId , S1.FormId , S1.SubmissionTypeId, S1.ForCYMonth, S1.AgencyId+' '+AG.ShortName AgencyIdName, Convert(varchar(10), S1.DueDatabaseCYDate, 101) DueDate
				FROM ( SELECT APFW.ProgramId, APFW.FormId, DD.ForCYMonth, PFS.SubmissionTypeId, APFW.AgencyId, DD.DueDatabaseCYDate
					FROM TAgency_Program_FormWhen APFW 
						LEFT OUTER JOIN TPROGRAM_FORM_SUBMISSIONTYPE PFS  ON APFW.ProgramId = PFS.ProgramId AND APFW.FormId=PFS.FormId 
						LEFT OUTER JOIN TDueDate DD ON PFS.DueRuleId = DD.DueRuleId
					WHERE DD.DueDatabaseCYDate <= getDate()  AND ( DD.ForCYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd ) 
						AND APFW.ProgramId NOT LIKE 'FSP%'
                        AND APFW.FormId <> '418'
					) S1 LEFT OUTER JOIN TSubmission S2 
				ON S1.ProgramId = S2.ProgramId AND S1.FormId = S2.FormId AND S1.ForCYMonth = S2.ForCYMonth AND S1.SubmissionTypeId = S2.SubmissionTypeId AND S1.AgencyId = S2.AgencyId  
				INNER JOIN TAgency AG ON S1.AgencyId = AG.AgencyId
				WHERE S2.ProcessDate IS NULL
                  UNION ALL
				SELECT S1.ProgramId , S1.FormId , S1.SubmissionTypeId, S1.ForCYMonth, S1.AgencyId+' '+AG.ShortName AgencyIdName, Convert(varchar(10), S1.DueDatabaseCYDate, 101) DueDate 
				FROM ( SELECT APFW.ProgramId, APFW.FormId, DD.ForCYMonth, PFS.SubmissionTypeId, APFW.AgencyId, DD.DueDatabaseCYDate 
					FROM TAgency_Program_FormWhen APFW 
						LEFT OUTER JOIN TPROGRAM_FORM_SUBMISSIONTYPE PFS ON APFW.ProgramId = PFS.ProgramId AND APFW.FormId=PFS.FormId 
						LEFT OUTER JOIN TDueDate DD ON PFS.DueRuleId = DD.DueRuleId 
					WHERE DD.DueDatabaseCYDate <= getDate() 
						AND ( DD.ForCYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd ) 
						AND PFS.SubmissionTypeId ='90D'
						AND  APFW.FormId='418'
					) S1 
				LEFT OUTER JOIN 
				TSubmission418 S2 ON S1.ProgramId = S2.ProgramId 
								  AND S1.FormId = S2.FormId 
								  AND S1.ForCYMonth = S2.ForCYMonth 
								  AND S1.SubmissionTypeId = S2.SubmissionTypeId 
								  AND S1.AgencyId = S2.AgencyId 
				INNER JOIN TAgency AG ON S1.AgencyId = AG.AgencyId 
				WHERE S2.ProcessDate IS NULL 
				ORDER BY S1.ProgramId ASC, S1.FormId ASC, S1.SubmissionTypeId ASC, S1.ForCYMonth DESC, AgencyIdName ASC, DueDate DESC
				";	
				ds= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				
				Session["MissSubmission"] = ds;
			}
			else
			{
				ds = (DataSet)Session["MissSubmission"];
			}
				
			DataView dv = ds.Tables[0].DefaultView;
			dv.RowFilter = "";
			
			// filer out if there is a selected form id
			if (FormList.SelectedItem != null){
				string sFormid = FormList.SelectedItem.Value;
				if (!sFormid.Equals("ALL"))
					dv.RowFilter = "FormId = '"+sFormid+"'";
				else
					dv.RowFilter = "";
			}

			//set the order if there is a sorting string
			if ( sortString.Length > 0)
				dv.Sort = sortString;

			if (dv.Count > 0)
			{ 
				dgMissing.DataSource = dv;
				dgMissing.DataBind();
				lblGrid.Text = "There are " + dv.Count.ToString() + " record(s)";

			}
			else
			{
				lblGrid.Text = "There are no overdue submissions.";
			}  

		}

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		{
			dgMissing.CurrentPageIndex = e.NewPageIndex;
			UpdateGrid();
		}

		protected void FormList_SelectedIndexChanged(object sender, System.EventArgs e) {
			dgMissing.CurrentPageIndex = 0;
			UpdateGrid();
		}

		
		protected void SortCommand(object source, DataGridSortCommandEventArgs e) {

			sortField = txtSortField.Text.Replace(" ", "").ToUpper();
			sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();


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
			sortString = GetSortString(sortField, sortOrder);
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

		protected void btnExcelListing_Click(object sender, System.EventArgs e)
		{
			//DataSet ds = (DataSet)Session["MissSubmission"];
			//DataView dv = ds.Tables[0].DefaultView;
			DataSet ds;

			string sFormId = FormList.SelectedItem.Value;
			string sFormHeading;
			if (!sFormId.Equals("ALL"))
			{
				sortField = txtSortField.Text.Replace(" ", "").ToUpper();
				sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();
				sortString = GetSortString(sortField, sortOrder);

				string sql;
				if (sFormId.Equals("418"))
				{
					/*
					 * Overdue Submissions SQL for Form 418
					 */ 
					sql = @"
						SELECT S1.ProgramId , S1.FormId , S1.SubmissionTypeId, S1.ForCYMonth, S1.AgencyId+' '+AG.ShortName AgencyIdName, Convert(varchar(10), S1.DueDatabaseCYDate, 101) DueDate 
						FROM ( SELECT APFW.ProgramId, APFW.FormId, DD.ForCYMonth, PFS.SubmissionTypeId, APFW.AgencyId, DD.DueDatabaseCYDate 
							FROM TAgency_Program_FormWhen APFW 
								LEFT OUTER JOIN TPROGRAM_FORM_SUBMISSIONTYPE PFS ON APFW.ProgramId = PFS.ProgramId AND APFW.FormId=PFS.FormId 
								LEFT OUTER JOIN TDueDate DD ON PFS.DueRuleId = DD.DueRuleId 
							WHERE DD.DueDatabaseCYDate <= getDate() 
								AND ( DD.ForCYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd ) 
								AND PFS.SubmissionTypeId ='90D'
								AND  APFW.FormId='418'
							) S1 
						LEFT OUTER JOIN 
						TSubmission418 S2 ON S1.ProgramId = S2.ProgramId 
										AND S1.FormId = S2.FormId 
										AND S1.ForCYMonth = S2.ForCYMonth 
										AND S1.SubmissionTypeId = S2.SubmissionTypeId 
										AND S1.AgencyId = S2.AgencyId 
						INNER JOIN TAgency AG ON S1.AgencyId = AG.AgencyId 
						WHERE S2.ProcessDate IS NULL 
						ORDER BY S1.ProgramId ASC, S1.FormId ASC, S1.SubmissionTypeId ASC, S1.ForCYMonth DESC, AgencyIdName ASC, DueDate DESC
				";	
				}
				else
				{
					/*
					 * Overdue Submissions SQL for all Forms other than 418
					 */ 
					sql = @"
						SELECT S1.ProgramId AS ProgramId , S1.FormId AS FormId , 
							S1.SubmissionTypeId AS SubmissionTypeId, S1.ForCYMonth AS ForCYMonth, 
							S1.AgencyId+' '+AG.ShortName AS AgencyIdName, 
							Convert(varchar(10), S1.DueDatabaseCYDate, 101) AS DueDate
						FROM ( SELECT APFW.ProgramId, APFW.FormId, DD.ForCYMonth, PFS.SubmissionTypeId, APFW.AgencyId, DD.DueDatabaseCYDate
							FROM TAgency_Program_FormWhen APFW 
								LEFT OUTER JOIN TPROGRAM_FORM_SUBMISSIONTYPE PFS  ON APFW.ProgramId = PFS.ProgramId AND APFW.FormId=PFS.FormId 
								LEFT OUTER JOIN TDueDate DD ON PFS.DueRuleId = DD.DueRuleId
							WHERE DD.DueDatabaseCYDate <= getDate()  
                                  AND (DD.ForCYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd) 
                                  AND APFW.ProgramId NOT LIKE 'FSP%'
                                  AND APFW.FormId <> '418'
							) S1 LEFT OUTER JOIN TSubmission S2 
						ON S1.ProgramId = S2.ProgramId AND S1.FormId = S2.FormId AND S1.ForCYMonth = S2.ForCYMonth AND S1.SubmissionTypeId = S2.SubmissionTypeId AND S1.AgencyId = S2.AgencyId  
						INNER JOIN TAgency AG ON S1.AgencyId = AG.AgencyId
						WHERE S2.ProcessDate IS NULL ";
					sql += "AND S1.FormId = '" + sFormId + "' ORDER BY " + sortString;
				}
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
//				dv.RowFilter = "FormId = '" + sFormId + "'";
				sFormHeading = "FORM " + sFormId;
			}
			else
			{
				/*
				 * For ALL Forms, use dataset already available 
				 */ 
				ds = (DataSet)Session["MissSubmission"];
				//dv.RowFilter = "";
				sFormHeading = "ALL FORMS";
			}

			try
			{
				SAExcelTemplateDotNet xlw = new SAExcelTemplateDotNet();
				SAExcelApplication xlApp;

				string reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + @"\OverdueSubmission.xls";
				xlw.Open(reportTemplatePath);

				xlw.set_DataSource("Date", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
				xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));
				xlw.set_DataSource("Form", 65000, sFormHeading);
				xlw.set_DataSource("dataSR1", 65000, ds);

				// convert to application
				xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
				//SARange rangeData = xlApp.Worksheets[1].Cells.get_Range(5, 1, ds.Tables[0].Rows.Count + 4, 6);
				//rangeData.AutofitHeight();
				xlApp.Save("report.xls", SASaveMethod.saOpenInPlace, SAFileFormat.saFileFormatExcel2000);
				System.Runtime.InteropServices.Marshal.ReleaseComObject(xlApp);
			}
			catch (Exception ex) 
			{
				Page.Response.Write(ex.ToString());
			} 
			finally 
			{
				Response.End();
			}
		}
	}
}
