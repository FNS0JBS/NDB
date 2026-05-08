using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Web;
using System.Text;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Data.SqlClient;

using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;
using Ndb8.Web;

namespace Ndb8.Web.Admin {
	/// <summary>
	/// Summary description for UpdateBudgetYear.
	/// </summary>
	public partial class UpdateBudgetYear : PageBase	{
		protected Ndb8.Web.TabMenu TabMenu;
		new protected Ndb8.Web.Header Header;

		protected Label[] Time = new Label[12];
		protected Label[] Flag = new Label[12];
		protected TextBox[] Data = new TextBox[12];
		protected TextBox[] hiddenData = new TextBox[12];

		protected string TimeIn, LocationIn, ElementIn, ElementDescIn, programId, reportId, TimeList, BUserId;  //CER 1733

        protected void DataTotal_TextChanged(object sender, EventArgs e)
        {

        }

        protected void DataLast_TextChanged(object sender, EventArgs e)
        {

        }

        protected string updateSuccess;
		protected NdbReportSpecification report;
		//protected Ndb8.Business.User BAUser;

		
		Lookup ui = new Lookup();
	
		protected void Page_Load(object sender, System.EventArgs e) {

			this.BudgetAdd.Attributes.Add("onClick", "return confirmupdate()");

			int[] TimeId = new int[12];
			reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
			report = ui.GetNdbReport(reportId);			
			Header.Title = Header.Title + ": " + report.Description;
			try{
				TimeIn = Session["TimeIn"].ToString().TrimEnd(',');
				ElementIn = Session["ElementIn"].ToString().TrimEnd(',');
				ElementDescIn = Session["ElementDescIn"].ToString().TrimEnd(',');
				LocationIn = Session["LocationIn"].ToString().TrimEnd(',');
				BUserId = NdbUser.UserId;  //CER 1733

				if (reportId == "FSBG")	
					lblElementDesc.Text = ElementDescIn;
				else
					lblElementDesc.Visible = false;

				for (int i=0; i<12; i++){
					if (Int32.Parse(TimeIn.TrimEnd(','))%100 > i){
						TimeId[i] = Int32.Parse(TimeIn.TrimEnd(','))-i;
					}
					else {
						TimeId[i] = Int32.Parse(TimeIn.TrimEnd(','))-i-88;
					}
					TimeList = TimeList + TimeId[i] + ",";
				} 
				TimeList = TimeList.TrimEnd(',');
				if (TimeId[0] < 200310 & reportId == "CNOC") {
					txtType.Text = "Q";
				}
			}
			catch{
				Response.Redirect("BudgetMessage.aspx?status=se");
			}
				
			for (int i=0; i<12; i++){
				TableRow tRow = new TableRow();
				TableBudget.Rows.Add(tRow);
				TableCell tCell1 = new TableCell();
				TableCell tCell2 = new TableCell();
				TableCell tCell3 = new TableCell();
				TableCell tCell4 = new TableCell();
				tCell1.Width = new Unit(30);
				tCell2.Width = new Unit(90);
				tCell3.Width = new Unit(155);
				tCell4.Width = new Unit(50);
				tRow.Cells.Add(tCell1);
				tRow.Cells.Add(tCell2);
				tRow.Cells.Add(tCell3);
				tRow.Cells.Add(tCell4);
				Time[i] = new Label();
				Data[i] = new TextBox();
				hiddenData[i] = new TextBox();
				Flag[i] = new Label();
				Time[i].ID = "Time[" + i.ToString() +"]";
				Data[i].ID = "Data" + i.ToString();
				hiddenData[i].ID = "hiddenData" + i.ToString();
				Flag[i].ID = "Flag[" + i.ToString() +"]";
				Data[i].CssClass = "ndbTextBoxNumber";
				Data[i].ReadOnly = true;
                //hiddenData[i].Width = 0;
                hiddenData[i].CssClass = "Hide";
                tCell2.Controls.Add(Time[i]);
				tCell3.Controls.Add(hiddenData[i]);
				tCell3.Controls.Add(Data[i]);
				tCell4.Controls.Add(Flag[i]);
			}

			if (Request.QueryString["status"] == "s") {
				hiddenMessage.Value = "Data has been saved in the temporary table, It will be processed by next delta load.";
			}
			else if (Request.QueryString["status"] == "f"){
				hiddenMessage.Value = "Error Occured! Please contact the system administrator.";
			}

			if (!IsPostBack) {

//				LocationIn = ui.GetLocationId(ElementIn);
			
				DataSet dsP1 = ui.GetP1Budget(TimeList, ElementIn, LocationIn);
				DataTable dtP1 = dsP1.Tables[0];
                //DataSet dsPdb = ui.GetPdbBudget(TimeList, ElementIn, LocationIn);
                //DataTable dtPdb = dsPdb.Tables[0];
                //CR 2537 The Total will be greater than 2,147,483,647, change int to long
                //int totalNumber = 0;
                long totalNumber = 0;
				for (int i = 0; i < 12; i++) {
					Time[i].Text = dtP1.Rows[i]["CYMonth"].ToString();
					if (dtP1.Rows[i]["Cellvalue"].ToString() != "") {
						if (dtP1.Rows[i]["Cellvalue"].ToString() != "0"){
							hiddenData[i].Text = dtP1.Rows[i]["Cellvalue"].ToString().TrimEnd('0').TrimEnd('.');
						}
						else {
							hiddenData[i].Text = dtP1.Rows[i]["Cellvalue"].ToString();
						}
                      
						switch (dtP1.Rows[i]["EstimationFlag"].ToString()) {
							case "1" :						
								Flag[i].Text = "*";
								Flag[i].ForeColor = Color.Red; 
								break;
							case "2" : 
								Flag[i].Text = "*";
								Flag[i].ForeColor = Color.Orange;
								break;
							case "3" : 
								Flag[i].Text = "*";
								Flag[i].ForeColor = Color.Green; 
								break;
							case "4" : 
								Flag[i].Text = "*";
								Flag[i].ForeColor = Color.Blue; 
								break;
							case "5" :  
								Flag[i].ForeColor = Color.White;
								break;
						}
					}
					else {
						Flag[i].ForeColor = Color.Black;
					}
					totalNumber = (hiddenData[i].Text=="")? totalNumber : totalNumber+ long.Parse(hiddenData[i].Text);
				}
                
				hiddenInitial.Text = hiddenData[2].Text;
				hiddenLast.Text = hiddenData[11].Text;
				//hiddenTotal.Text = (totalNumber == 0) ? "" : totalNumber.ToString();
				if (hiddenInitial.Text == "" && hiddenLast.Text == "") {
					hiddenTotal.Text = "";
				}
				else{
					hiddenTotal.Text = totalNumber.ToString();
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

		protected void BudgetAdd_Click(object sender, System.EventArgs e) {

			string sql = ""; 
			int RowsAffected;

			programId = ui.GetProgramId(ElementIn);
			for (int i = 0; i <12; i++) {
				if (Flag[i].ForeColor != Color.Black){
					if (hiddenData[i].Text != ""){
						//ui.UpdateBudgetData(Int32.Parse(ElementIn), LocationIn, Int32.Parse(Time[i].Text), programId, Convert.ToDecimal(hiddenData[i].Text));
						sql = sql + ui.UpdateBudgetSql(Int32.Parse(ElementIn), LocationIn, Int32.Parse(Time[i].Text), programId, Convert.ToDecimal(hiddenData[i].Text), BUserId);
					}
					else{
						//ui.DeleteBudgetData(Int32.Parse(ElementIn), LocationIn, Int32.Parse(Time[i].Text), programId);
						sql = sql + ui.UpdateBudgetSql(Int32.Parse(ElementIn), LocationIn, Int32.Parse(Time[i].Text), programId, 0, BUserId);
					}
				}
				else if (hiddenData[i].Text != "") {
					//ui.InsertBudgetData(Int32.Parse(ElementIn), LocationIn, Int32.Parse(Time[i].Text), programId, Convert.ToDecimal(hiddenData[i].Text));
					sql = sql + ui.InsertBudgetSql(Int32.Parse(ElementIn), LocationIn, Int32.Parse(Time[i].Text), programId, Convert.ToDecimal(hiddenData[i].Text), i.ToString(), BUserId);
				}
               

            }
			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
			con.Open();
			SqlTransaction trans = con.BeginTransaction("UpdateBudget");
			SqlCommand cmd = new SqlCommand(sql, con);
			cmd.CommandType = CommandType.Text;
			cmd.Transaction = trans;
			try {
				RowsAffected = cmd.ExecuteNonQuery();
				trans.Commit();
				updateSuccess = "s";
			}
			catch {
				trans.Rollback("UpdateBudget");
				updateSuccess = "f";
			}
			finally {
				//Response.Redirect("BudgetMessage.aspx?status="+updateSuccess);
				con.Close();
				Response.Redirect("UpdateBudgetYear.aspx?db=internal&r="+Request.QueryString["r"]+"&status="+updateSuccess);
			}
		}
	}
}
