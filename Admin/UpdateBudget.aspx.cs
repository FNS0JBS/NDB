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

namespace Ndb8.Web.Admin
{
	/// <summary>
	/// Summary description for UpdateBudget.
	/// </summary>
	public partial class UpdateBudget : PageBase 
	{
		protected Ndb8.Web.TabMenu TabMenu;
		new protected Ndb8.Web.Header Header;
		
		//		protected Label[] Time = new Label[120];
		protected Label[] Time = new Label[5000];	//CER 1475
		//		protected Label[] Location = new Label[120];
		protected Label[] Location = new Label[5000];	//CER 1475
		protected Label[] ElementDesc = new Label[13];	//CER 1488 change from 12 to 13 for FY Total of Admin Grant
		protected Label[] Flag = new Label[5000];	//CER 1475 from 1000 to 5000
		protected TextBox[] Data = new TextBox[5000];	//CER 1475 from 1000 to 5000
		protected TextBox[] hiddenData = new TextBox[5000];	//CER 1475 from 1000 to 5000
		protected string[] ElementId = new string[10];
		protected string[] LocationId = new string[10];
		protected string[] TimeId = new string[13];	//CER 1488 change from 12 to 13 for FY Total of Admin Grant

		protected string TimeIn, LocationIn, ElementList, programId, reportId, updateSuccess, BUserId;  //CER 1733
		protected int ElementCount, TimeCount, LocationCount;
		protected System.Web.UI.WebControls.Label lblLocation;
		protected NdbReportSpecification report;
		
		Lookup ui = new Lookup();
	
		//		protected StringBuilder regionAgencyNameList = new StringBuilder();	//CER 1475
		protected string regionAgencyNameList = "";
		protected string programID = "";	//CER 1475
		protected string calendarYearString = "";	//CER 1487
		protected bool CSFPCSLDFlag = false, ADMINGRANTFlag = false;	//CER 1488
		protected int ColorFlag;	//CER 1488

		protected void Page_Load(object sender, System.EventArgs e) 
		{

			this.BudgetUpdate.Attributes.Add("onClick", "return confirmupdate()");

			reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
			report = ui.GetNdbReport(reportId);			
			Header.Title = Header.Title + ": " + report.Description;
			BUserId = NdbUser.UserId;  //CER 1733
			try 
			{
				if ((reportId == "CSFPCSLD") || (reportId == "CSFPSUPCSL") || (reportId == "CLAD"))
				{
					calendarYearString = Session["TimeIn"].ToString().Substring(0, 4);
					CSFPCSLDFlag = true;	//CER 1488
										
					//CER 1488 for Administrative Grant using fiscal year months
					if (reportId == "CLAD")	//for CLAD
					{
						int increment = 9;

						ADMINGRANTFlag = true;	//CER 1488

						for (int i = 12; i > 0; i--)
						{
							if (i > 3)
							{
								if (i == 12)
									Session["TimeIn"] = calendarYearString + "0" + increment.ToString() + ",";
								else
									Session["TimeIn"] = Session["TimeIn"] + calendarYearString + "0" + increment.ToString() + ",";
								increment--;
								if (increment == 0)
									increment = 12;
							}
							else
							{
								Session["TimeIn"] = Session["TimeIn"] + (int.Parse(calendarYearString) - 1).ToString() + increment.ToString() + ",";
								increment--;
							}			
						}
					}
					else	//for CSFPCSLD & CSFPSUPCSL
					{
						for (int i = 12; i > 0; i--)
						{
							if (i == 12)
								Session["TimeIn"] = calendarYearString + i.ToString() + ",";
							else
							{
								if (i < 10)
									Session["TimeIn"] = Session["TimeIn"] + calendarYearString + "0" + i.ToString() + ",";
								else
									Session["TimeIn"] = Session["TimeIn"] + calendarYearString + i.ToString() + "," ;
							}
						}
					}
					Session["TimeIn"] = Session["TimeIn"].ToString().TrimEnd(',');	

					//--------------------------------------
					//CER 1475, to get all the agencyid for the selected region/state/agency

					string [] arrLocationIds = new string[100];

					arrLocationIds = Session["LocationIn"].ToString().Split(new char[] {','});

					for (int i = 0; i < arrLocationIds.Length; i++) 
					{
						if (arrLocationIds[i].Trim().Length == 0)
							continue;

						if (reportId == "CSFPCSLD")
							programID = "CSFP";
						else if (reportId == "CSFPSUPCSL")
							programID = "CSFP-SUP";
						else
							programID = "CLAD";

						GetAgencyIDs(arrLocationIds[i], programID);
					}
					Session["LocationIn"] = regionAgencyNameList;
					//--------------------------------------

					if (regionAgencyNameList.Trim().Length == 0)
					{
						lblNoActive.Visible = true;

						BudgetUpdate.Enabled = false;
						return;
					}
				}

				TimeIn = Session["TimeIn"].ToString().TrimEnd(',');
				ElementList = Session["ElementIn"].ToString().TrimEnd(',');

				if (CSFPCSLDFlag)
				{
					if (regionAgencyNameList.ToString().Trim().Length > 0)
						Session["LocationIn"] = regionAgencyNameList;
				}

				LocationIn = Session["LocationIn"].ToString().TrimEnd(',');

				//CER 1488
				//---------------------------------------
				if (CSFPCSLDFlag && ADMINGRANTFlag)				
					TimeIn = TimeIn.Substring(0, 4) + "," + TimeIn;
				//---------------------------------------

				TimeId = TimeIn.Split(',');
				TimeCount = TimeId.Length;

				ElementId = ElementList.Split(',');
				ElementCount = ElementId.Length;
				LocationId = LocationIn.Split(',');
				LocationCount = LocationId.Length;
			}
			catch
			{
				Response.Redirect("BudgetMessage.aspx?status=se");
			}
			
			//first row -- column header 
			TableRow tRow = new TableRow();
			tblBudget.Rows.Add(tRow);
			for (int i=0; i<ElementCount+2; i++)
			{
				TableCell tCell = new TableCell();
				tRow.Cells.Add(tCell);
				ElementDesc[i] = new Label();
				ElementDesc[i].ID = "ElementDesc" + i.ToString();
				if (i==0) 
				{
					tCell.Width = new Unit(70);
					ElementDesc[i].Width = new Unit(70);
				}
				else if (i==1)
				{
					tCell.Width = new Unit(45);
					ElementDesc[i].Width = new Unit(45);
				}
				else 
				{
					//tCell.Width = new Unit(78);
					if (ElementCount < 8)
					{
						ElementDesc[i].Width = new Unit(100);
					}
					else
					{
						ElementDesc[i].Width = new Unit(70);
					}
				}
				tCell.Controls.Add(ElementDesc[i]);
				tCell.HorizontalAlign = HorizontalAlign.Center;
				//tCell.BackColor = Color.SkyBlue;
				//tCell.Font.Bold = true;
			}
			//data rows -- include loaction and time 	
			for (int i=0; i<TimeCount*LocationCount; i++)
			{
				tRow = new TableRow();
				tblBudget.Rows.Add(tRow);
				TableCell tCell1 = new TableCell();
				tCell1.Width = new Unit(70);
				tRow.Cells.Add(tCell1);
				//tCelll.RowSpan = TimeCount;
				Location[i] = new Label();
				tCell1.Controls.Add(Location[i]);
				TableCell tCell = new TableCell();
				tCell.Width = new Unit(50);
				tRow.Cells.Add(tCell);
				Time[i] = new Label();
				Time[i].ID = "Time" + i.ToString();
				tCell.Controls.Add(Time[i]);
				for (int j=0; j<ElementCount; j++)
				{
					TableCell tCella = new TableCell();
					//tCella.Width = new Unit(78);
					tRow.Cells.Add(tCella);
					Data[j+ElementCount*i] = new TextBox();
					hiddenData[j+ElementCount*i] = new TextBox();
					Data[j+ElementCount*i].ID = "Data" + (j+ElementCount*i).ToString();
					Data[j+ElementCount*i].CssClass = "ndbTextBoxNumber";
					if (ElementCount < 8)
					{
						Data[j+ElementCount*i].Width = new Unit(100);
					}
					else
					{
						Data[j+ElementCount*i].Width = new Unit(70);
					}
					hiddenData[j+ElementCount*i].Width = new Unit(0);
					Data[j+ElementCount*i].Attributes.Add("onBlur", "formatCell(this)");
					Data[j+ElementCount*i].Attributes.Add("onFocus", "unformatCell(this)");
					Data[j+ElementCount*i].Attributes.Add("onKeyPress", "blockEnter()");
					tCella.Controls.Add(hiddenData[j+ElementCount*i]);
					tCella.Controls.Add(Data[j+ElementCount*i]);
					Flag[j+ElementCount*i] = new Label();
					Flag[j+ElementCount*i].ID = "Flag" + (j+ElementCount*i).ToString();
					Flag[j+ElementCount*i].Width = new Unit(8);
					tCella.Controls.Add(Flag[j+ElementCount*i]);
				}
			} 

			if (Request.QueryString["status"] == "s") 
			{
				hiddenMessage.Value = "Data has been saved in the temporary table, It will be processed by next delta load.";
			}
			else if (Request.QueryString["status"] == "f")
			{
				hiddenMessage.Value = "Error Occured! Please contact the system administrator.";
			}

			if (!IsPostBack) 
			{
				//fill in data
				ElementDesc[0].Text = "LOCATION";
				ElementDesc[1].Text = "TIME";

				//populate location
				for (int i = 0; i < LocationCount; i++)
				{
					if ((reportId == "CDAS") ||
						(reportId == "CSFPCSLD") ||
						(reportId == "CSFPSUPCSL") ||
						(reportId == "CLAD"))
					{
						Location[i*TimeCount].Text = ui.GetLocationDesc(LocationId[i]) + " (" + LocationId[i].ToString() + ")";
					}
					for (int k = 0; k < TimeCount; k++)
					{
						//						Time[k+i*TimeCount].Text = TimeId[TimeCount-k-1];	//CER 1488 comment out
						if (CSFPCSLDFlag && ADMINGRANTFlag && (TimeId[TimeCount-k-1].ToString().Trim().Length == 4))
						{
							Time[k+i*TimeCount].Text = "<b>FY" + TimeId[TimeCount-k-1] + "</b>";
							Time[k+i*TimeCount].ForeColor = Color.Red;	
							Time[k+i*TimeCount].Font.Underline = true; 
						}
						else
							Time[k+i*TimeCount].Text = TimeId[TimeCount-k-1];
					}
				}

				for (int j = 0; j < ElementCount; j++)
				{		
					DataSet dsP1 = ui.GetP1Budget(TimeIn, ElementId[j], LocationIn);
					ElementDesc[j+2].Text = ui.GetElementDesc(ElementId[j]);
								
					if (dsP1.Tables[0].Rows.Count != 0)
					{ 
						DataView P1View = new DataView(dsP1.Tables[0], "", "ElementId, AgencyId, CYMOnth", DataViewRowState.CurrentRows);

						for (int i = 0; i < LocationCount; i++)
						{
							for (int k = 0; k < TimeCount; k++)
							{
								int rowIndex = P1View.Find(new object[] {ElementId[j], LocationId[i], TimeId[TimeCount-k-1]});
								if (rowIndex != -1)
								{
									if (P1View[rowIndex]["CellValue"].ToString() != "0")
									{
										hiddenData[j+ElementCount*(k+i*TimeCount)].Text = P1View[rowIndex]["CellValue"].ToString().TrimEnd('0').TrimEnd('.');
									}
									else 
									{
//										hiddenData[j+ElementCount*(k+i*TimeCount)].Text = P1View[rowIndex]["CellValue"].ToString();
									}
									switch (P1View[rowIndex]["EstimationFlag"].ToString()) 
									{
										case "1" :	
											if (P1View[rowIndex]["CellValue"].ToString() != "0")
											{
												Flag[j+ElementCount*(k+i*TimeCount)].Text = "*";
												Flag[j+ElementCount*(k+i*TimeCount)].ForeColor = Color.Red;
												ColorFlag = 1;	//CER 1488
											}
											break;
										case "2" : 
											Flag[j+ElementCount*(k+i*TimeCount)].Text = "*";
											Flag[j+ElementCount*(k+i*TimeCount)].ForeColor = Color.Orange;
											ColorFlag = 2;	//CER 1488
											break;
										case "3" : 
											Flag[j+ElementCount*(k+i*TimeCount)].Text = "*";
											Flag[j+ElementCount*(k+i*TimeCount)].ForeColor = Color.Green; 
											ColorFlag = 3;	//CER 1488
											break;
										case "4" : 
											Flag[j+ElementCount*(k+i*TimeCount)].Text = "*";
											Flag[j+ElementCount*(k+i*TimeCount)].ForeColor = Color.Blue; 
											ColorFlag = 4;	//CER 1488
											break;
										case "5" :  
											Flag[j+ElementCount*(k+i*TimeCount)].ForeColor = Color.White;
											ColorFlag = 5;	//CER 1488 
											break;
									}
								}
								else 
								{
									Flag[j+ElementCount*(k+i*TimeCount)].ForeColor = Color.Black;
								}
							}
							//CER 1488
							//							if (CSFPCSLDFlag)
							if (ADMINGRANTFlag)
								RepositionFYValue(j+ElementCount*(i*TimeCount), ElementCount);
						}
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

		protected void BudgetUpdate_Click(object sender, System.EventArgs e) 
		{
			
			string sql = "";
			int RowsAffected;
			string timeValue = "";	//CER 1488

			for (int j = 0; j < ElementCount; j++) 
			{

				programId = ui.GetProgramId(ElementId[j]);
				for (int i = 0; i < LocationCount; i++)
				{
					for (int k = 0; k < TimeCount; k++)
					{
						//CER 1488
						//----------------------------------
						if ((Time[k+i*TimeCount].Text.IndexOf("FY") > -1) && CSFPCSLDFlag && ADMINGRANTFlag)
							timeValue = calendarYearString + "09";
						else
							timeValue = Time[k+i*TimeCount].Text;
						//----------------------------------
						if (Flag[j+ElementCount*(k+i*TimeCount)].ForeColor != Color.Black) 
						{
							if (hiddenData[j+ElementCount*(k+i*TimeCount)].Text != "") 
							{
								sql = sql + ui.UpdateBudgetSql(Convert.ToInt32(ElementId[j]), LocationId[i], Convert.ToInt32(timeValue), programId, Convert.ToDecimal(hiddenData[j+ElementCount*(k+i*TimeCount)].Text), BUserId);	//CER 1488
							}
							else
							{
								int blankCellValue = 0;
								if (CSFPCSLDFlag && ADMINGRANTFlag)
								{
									if ((k < 12) || (k == 12 && hiddenData[j+ElementCount*(k+i*TimeCount) - ElementCount].Text.Trim().Length == 0))
										sql = sql + ui.UpdateBudgetSql(Convert.ToInt32(ElementId[j]), LocationId[i], Convert.ToInt32(timeValue), programId, blankCellValue, BUserId);	
								}
								else
									sql = sql + ui.UpdateBudgetSql(Convert.ToInt32(ElementId[j]), LocationId[i], Convert.ToInt32(timeValue), programId, blankCellValue, BUserId);	
							}
						}
						else if (hiddenData[j+ElementCount*(k+i*TimeCount)].Text != "") 
						{
							if (CSFPCSLDFlag && ADMINGRANTFlag)
							{
								if ((k == 11) && (Flag[j+ElementCount*(k+i*TimeCount) + ElementCount].Text != ""))
									sql = sql + ui.UpdateBudgetSql(Convert.ToInt32(ElementId[j]), LocationId[i], Convert.ToInt32(timeValue), programId, Convert.ToDecimal(hiddenData[j + ElementCount * (k + i * TimeCount)].Text), BUserId);	//CER 1488
								else
								{
									if ((k == 12) && (TimeCount == 13))
									{
										if (!CheckLastMonthBudget(Convert.ToInt32(ElementId[j]), LocationId[i], Convert.ToInt32(timeValue), programId, int.Parse(calendarYearString)))
											sql = sql + ui.InsertBudgetSql(Convert.ToInt32(ElementId[j]), LocationId[i], Convert.ToInt32(timeValue), programId, Convert.ToDecimal(hiddenData[j + ElementCount * (k + i * TimeCount)].Text), (j + ElementCount * (k + i * TimeCount)).ToString(), BUserId);	//CER 1488
										else
											sql = sql + ui.UpdateBudgetSql(Convert.ToInt32(ElementId[j]), LocationId[i], Convert.ToInt32(timeValue), programId, Convert.ToDecimal(hiddenData[j + ElementCount * (k + i * TimeCount)].Text), BUserId);	//CER 1488
									}
									else
										sql = sql + ui.InsertBudgetSql(Convert.ToInt32(ElementId[j]), LocationId[i], Convert.ToInt32(timeValue), programId, Convert.ToDecimal(hiddenData[j + ElementCount * (k + i * TimeCount)].Text), (j + ElementCount * (k + i * TimeCount)).ToString(), BUserId);	//CER 1488
								}
							}
							else
								sql = sql + ui.InsertBudgetSql(Convert.ToInt32(ElementId[j]), LocationId[i], Convert.ToInt32(timeValue), programId, Convert.ToDecimal(hiddenData[j + ElementCount * (k + i * TimeCount)].Text), (j + ElementCount * (k + i * TimeCount)).ToString(), BUserId);	//CER 1488
						}
					}
				}
			}
			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
			con.Open();
			SqlTransaction trans = con.BeginTransaction("UpdateBudget");
			SqlCommand cmd = new SqlCommand(sql, con);
			cmd.CommandType = CommandType.Text;
			cmd.Transaction = trans;
			try 
			{
				RowsAffected = cmd.ExecuteNonQuery();
				trans.Commit();
				updateSuccess = "s";
			}
			catch 
			{
				trans.Rollback("UpdateBudget");
				updateSuccess = "f";
			}
			finally 
			{
				con.Close();
				//Response.Redirect("BudgetMessage.aspx?status="+updateSuccess);
				Response.Redirect("UpdateBudget.aspx?db=internal&r="+Request.QueryString["r"]+"&status="+updateSuccess);
			}
		}

		//get all the agency names under selected US/region/state for Caseload agency, CER 1475
		protected void GetAgencyIDs(string RSID, string ProgramID)
		{
			SqlConnection cn = new SqlConnection();
			SqlCommand cmd = new SqlCommand();
			SqlDataReader dr;
			string programSubString = "";
			string [] arrList = new string[100];
			bool addBool = true;

			if (ProgramID.Trim().Length == 0)
				return;

			if (ProgramID != "CLAD")
				programSubString = " And ProgramId = '" + ProgramID + "' ";
			else
				programSubString = "";

			cn.ConnectionString = System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"].ToString();

			try
			{
				cn.Open();

				cmd.Connection = cn;

				if (RSID.Trim() != "0")	//US level
					//CER 1487, replace agency retrieving table from tCaseloadAgency to TAgency_ProgramWhen 	
					cmd.CommandText = @"
										Select Distinct AgencyID From TAgency_ProgramWhen
										Where ProgramID In ('CSFP', 'CSFP-SUP') And Len(AgencyID) = 7
										And AgencyID In (Select AgencyID From TAgency Where 
										(StateID In (Select StateID From TState Where RegionID = " + 
						RSID + @")) Or StateID In (Select StateID From TState 
										Where StateID = " + RSID + " ) Or StateID In (Select Distinct StateID From TAgency Where left(AgencyID, 7) = " + RSID +")) " + programSubString +
						"And AgencyID In (Select AgencyID From TAgency_ProgramWhen Where (Left(CYMonthStart, 4) <= " +
						calendarYearString + " And Left(CYMonthEnd, 4) >= " + calendarYearString + ") " +
						"And ProgramID In ('CSFP', 'CSFP-SUP')) Order By AgencyID"
						;
				else
					//CER 1487, replace agency retrieving table from tCaseloadAgency to TAgency_ProgramWhen 	
					cmd.CommandText = @"
										Select Distinct AgencyID From TAgency_ProgramWhen 
										Where ProgramID In ('CSFP', 'CSFP-SUP') And Len(AgencyID) = 7 " + programSubString + 
						"And AgencyID In (Select AgencyID From TAgency_ProgramWhen Where (Left(CYMonthStart, 4) <= " +
						calendarYearString + " And Left(CYMonthEnd, 4) >= " + calendarYearString + ") " +
						"And ProgramID In ('CSFP', 'CSFP-SUP')) Order By AgencyID"
						;

				dr = cmd.ExecuteReader(CommandBehavior.CloseConnection);
				
				while (dr.Read())
				{
					//excludes duplicate agencyid
					arrList = regionAgencyNameList.Split(',');
					for(int i = 0; i < arrList.Length; i++)
						if (arrList[i].Trim() == dr.GetString(0).Trim())
						{
							addBool = false;
							break;
						}

					if (RSID.Trim().Length > 3) //RSIS is an Agency ID
						if (RSID.ToString().Trim() != dr.GetString(0).Trim())
							addBool = false;

					if (addBool)
						regionAgencyNameList = regionAgencyNameList + dr.GetString(0) + ",";

					addBool = true;
				}

				dr.Close();
                cn.Close();
			}
			catch
			{
				regionAgencyNameList = "";
			}
		}

		//CER 1488 if all the other months do not have value, except Sept., consider this is as 
		//FY amount and move it to FY year box, and clear previous value on the month position
		protected void RepositionFYValue(int StartRow, int numElement)
		{
			bool SeptHasData = false;
			int monthDataCounter = 0;
			int Counter = 0; 

			//check the current location/agency 12 month data
			while (Counter < 13)
			{
				//if (hiddenData[StartRow + Counter * numElement].Text != "")
				if ((hiddenData[StartRow + Counter * numElement].Text != "") &&
					(hiddenData[StartRow + Counter * numElement].Text != "0"))
				{
					monthDataCounter++;
					if (Counter == 11)	//for Sept 
						SeptHasData = true;
				}				
				Counter++;
			}

			//if only Sept has data, move it to FY box
			if ((monthDataCounter == 1) && (SeptHasData))
			{
				//if (Flag[StartRow + 11 * numElement].Text != "")
				if ((Flag[StartRow + 11 * numElement].Text != "") &&
					(Flag[StartRow + 11 * numElement].Text != "0"))
				{
					switch (ColorFlag)
					{
						case 1:
							Flag[StartRow + 12 * numElement].ForeColor = Color.Red;
							break;
						case 2:
							Flag[StartRow + 12 * numElement].ForeColor = Color.Orange;
							break;
						case 3:
							Flag[StartRow + 12 * numElement].ForeColor = Color.Green;
							break;
						case 4:
							Flag[StartRow + 12 * numElement].ForeColor = Color.Blue;
							break;
						case 5:
							Flag[StartRow + 12 * numElement].ForeColor = Color.White;
							break;
					}

					Flag[StartRow + 12 * numElement].Text = Flag[StartRow + 11 * numElement].Text;
				}
				
				if (hiddenData[StartRow + 11 * numElement].Text != "")
					hiddenData[StartRow + 12 * numElement].Text = hiddenData[StartRow + 11 * numElement].Text; 	

				//clear 12 month/quarter data because FY shown up
				Counter = 0;
				while (Counter < 12)
				{
					Flag[StartRow + Counter * numElement].Text = "";
					hiddenData[StartRow + Counter * numElement].Text = "";

					if (Counter == 11)
						Flag[StartRow + Counter * numElement].ForeColor = Color.Black;

					Counter++;
				}
			}
		}

		//for Budget Interface, Administrative Grant, check if the 9th data existed if user want to 
		//put budget on FY basis
		private bool CheckLastMonthBudget(int ElementID, string AgencyID, int CYMonth, string ProgramID, int FY)
		{
			bool retval = false;
			string sql = "";
			SqlDataReader dr;

			sql = "Select * From P1.DBO.TPermanentData Where ElementID = " + ElementID + 
				  " And AgencyID = '" + AgencyID + "' And CYMonth = " + CYMonth + 
				  " And ProgramID = '" + ProgramID + "' And FiscalYear = " + FY;

			try
			{
				dr = SqlAccess.ExecuteReader(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"], CommandType.Text, sql);
				if(dr.Read())
					retval = true;

				dr.Close();
			}
			catch//(Exception e1)
			{
			}

			return retval;
		}
	}
}
