using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business 
{
	/// <summary>
	/// Summary description for FNS44 Remarks. CER 1544
	/// Developed By: Xiuping
	/// Created By  : 12/15/2008
	/// Description : Retrieve and present Remarks data from
	///				  FNS Form44.
	/// </summary>
	/// 

	public class NdbRemarks44 : NdbReport 
	{
		int cyYear, CurrentSheetNumber;
		string locationId;
		string [] YearMonth = new string [12];  
		const double RowHeight = 12.50;
		const int MaxCharPerLine = 175;	
		int StateAgencySeq;
		
		public NdbRemarks44()
		{
			this.ReportName = "NdbRemarks44";
			CurrentSheetNumber = 1;
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			string strSQL = "";
			StringBuilder sb = new StringBuilder();

			cyYear = Convert.ToInt16(this.TimeIn.ToString().Substring(0, 4));

			if (LocationIn.Replace(",", "") == "0")
				locationId = "0";
			else
				locationId = LocationIn.Replace(",", "");

			string cn = NdbConfiguration.ConnectionString;

			//if the location is either the US or a Region, get all the StateId under that
			if ((locationId == "0") || (locationId.IndexOf("-") >= 0))
			{
				if (locationId == "0")
					strSQL = @"Select StateId From TState Order By RegionId, ShortName";
				else
					strSQL = @"Select StateId From TState 
							   Where RegionId = " + locationId + " Order By RegionId, ShortName";

				SqlDataReader dr = SqlAccess.ExecuteReader(cn, CommandType.Text, strSQL);

				locationId = "";

				while (dr.Read())
					locationId = locationId + dr[0].ToString() + ", " ;

				locationId = locationId.Substring(0, locationId.Length - 2);

				dr.Close();
			}

			//set fiscal year's date scope
			YearMonth[0] = Convert.ToString(cyYear - 1) + "10"; 
			YearMonth[1] = Convert.ToString(cyYear - 1) + "11";
			YearMonth[2] = Convert.ToString(cyYear - 1) + "12";
			
			for (int i = 3; i < 12; i++)
				YearMonth[i] = cyYear.ToString() + "0" + Convert.ToString(i - 2);	

			for (int i = 0; i < 12; i++)
			{
				if (i != 11)
					sb.Append("'" + YearMonth[i] + "',");
				else
					sb.Append("'" + YearMonth[i] + "'");
			}
			
			//retrieve all the data with note value
			strSQL = @"
						Select ForCYMonth, Right(ForCYMonth, 2) As Month, Note, ShortName, AgencyId,
					    (Select Name From TAgency Where AgencyId = TS44.AgencyId) As AgencyName 
						From TSubmission44  TS44, TState 
						Where Len(LTrim(RTrim(Note))) > 0 And ForCYMonth In (" + sb.ToString() +
					 @" ) And Convert(int, Left(AgencyId, 2)) In (" + locationId.ToString() + 
					 @" ) And Convert(int, Left(AgencyId, 2)) = StateId
					    And SubmissionId In (Select Top 1 SubmissionId From TSubmission44 
						Where ForCYMonth = TS44.ForCYMonth And Agencyid = TS44.Agencyid Order By SubmissionTypeId Desc, Revision Desc)
						Group By AgencyId, ForCYMonth, Right(ForCYMonth, 2), Note, ShortName, Name, AgencyId	
						Order By ShortName, AgencyId, Name, ForCYMonth
					  ";

			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/REMARKS44.xlsx", false);

			DataSet ds = SqlAccess.ExecuteDataset(cn, CommandType.Text, strSQL);

			ShowStateDataSheet(ds);

			return xlApp;
		}

		private void ShowStateDataSheet(DataSet ds)
		{
			SAWorksheet sheet = xlApp.Worksheets[CurrentSheetNumber];
			string CurrentState = "";
			string CurrentAgencyId = "";
			double lines = 0.0;
			int newline = 0;

			sheet.ShowGridlines = 0;

			//Set Year
			sheet.Cells[2, 6].Value = "Fiscal Year: " + cyYear.ToString();

			//Set Date/Time
			sheet.Cells[1, 12].Value = "Date: " + DateTime.Now.ToString("M/dd/yyyy");
			sheet.Cells[2, 12].Value = "Time: " + DateTime.Now.ToString("hh:mm tt");
			
			//if no data
			if ((ds.Tables[0].Rows.Count == 0) && (CurrentSheetNumber == 1))
			{
				sheet.Cells[2, 1].Value = "No Data!";
				sheet.Cells[2, 1].Format.Font.Bold = 1;
				sheet.Cells[2, 1].Format.Font.Color = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Red);
				return;
			}

			//Set sheet name
			sheet.Name = ds.Tables[0].Rows[0]["ShortName"].ToString();
				
			//Set Remarks values
			foreach (DataRow row in ds.Tables[0].Rows)
			{
				if ((CurrentAgencyId != "") && (row["AgencyId"].ToString() != CurrentAgencyId))
				{
					CurrentState = row["ShortName"].ToString();
					CurrentAgencyId = row["AgencyId"].ToString();
					sheet = CreateNewSheet(CurrentState);
				}
				else if (CurrentState == "")
				{
					CurrentState = row["ShortName"].ToString();
					CurrentAgencyId = row["AgencyId"].ToString();
				}

				//set Agency info
				sheet.Cells[1, 1].Value = "Agency Name: " + row["AgencyName"];
				sheet.Cells[2, 1].Value = "Agency ID:       " + row["AgencyId"];

				lines = 0.0;
				newline = 0;

				switch (row["Month"].ToString())
				{
					case "10": sheet.Cells[5, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t","").Replace("\n"," ");                        
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(5, RowHeight * (lines + newline));
						break;
                    case "11": sheet.Cells[6, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", "").Replace("\n", " ");
                         
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(6, RowHeight * (lines + newline));
						break;
                    case "12": sheet.Cells[7, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", " ").Replace("\n", " ");                         
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(7, RowHeight * (lines + newline));
						break;
                    case "01": sheet.Cells[8, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", "").Replace("\n", " ");                        
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(8, RowHeight * (lines + newline));
						break;
                    case "02": sheet.Cells[9, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", "").Replace("\n", " ");                         
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(9, RowHeight * (lines + newline));
						break;
                    case "03": sheet.Cells[10, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", "").Replace("\n", " ");                        
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(10, RowHeight * (lines + newline));
						break;
                    case "04": sheet.Cells[11, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", "").Replace("\n", " ");                       
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(11, RowHeight * (lines + newline));
						break;
                    case "05": sheet.Cells[12, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", "").Replace("\n", " ");                         
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(12, RowHeight * (lines + newline));
						break;
                    case "06": sheet.Cells[13, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", "").Replace("\n", " ");                         
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)	
							sheet.Cells.set_RowHeight(13, RowHeight * (lines + newline));
						break;
                    case "07": sheet.Cells[14, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", "").Replace("\n", " ");                         
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(14, RowHeight * (lines + newline));
						break;
                    case "08": sheet.Cells[15, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", "").Replace("\n", " ");                       
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(15, RowHeight * (lines + newline));
						break;
                    case "09": sheet.Cells[16, 2].Value = row["Note"].ToString().Trim().Replace("\r", "").Replace("\t", "").Replace("\n", " ");                        
						newline = SearchMarchNumber(row["Note"].ToString().Trim());
						lines = row["Note"].ToString().Length / MaxCharPerLine;
						if ((newline + lines) > 1)
							sheet.Cells.set_RowHeight(16, RowHeight * (lines + newline));
						break;
				}
			}
		}

		//find how many new lines on the remarks
		private int SearchMarchNumber(string contents)
		{
			int retValue = 0;
			int pos = 0;	
			bool KeepLoop = true;
			
			while (KeepLoop) 
			{
				if ((pos = contents.IndexOf("\r\n", pos)) > -1)
				{
					retValue++;
					pos+=2;
				}
				else
					KeepLoop = false;
			}

			if (retValue > 0)
				retValue++;

			return retValue;
		}

		//if there is more than one state, create more tabs
		protected SAWorksheet CreateNewSheet(string State)
		{
			if (CurrentSheetNumber > 0)
				xlApp.Worksheets[CurrentSheetNumber].Copy();
			
			CurrentSheetNumber ++;
			
			SAWorksheet sheet = xlApp.Worksheets[CurrentSheetNumber];

			for (int i = 0; i < 12; i++)
			{
				sheet.Cells[5 + i, 2].ClearContents();
				sheet.Cells.set_RowHeight(5 + i, RowHeight);
			}

			//if the state has more than one agency report Form44, put tab name with sequence number
			if (xlApp.Worksheets[CurrentSheetNumber - 1].Name.IndexOf(State) >= 0)
			{
				StateAgencySeq++;
				xlApp.Worksheets[CurrentSheetNumber - 1].Name = xlApp.Worksheets[CurrentSheetNumber - 1].Name + StateAgencySeq.ToString();
				StateAgencySeq++;
				sheet.Name = State + StateAgencySeq.ToString();
			}
			else
			{
				StateAgencySeq = 0;
				sheet.Name = State;
			}

			return sheet;
		}

		//inheritated
		protected override void GetTimeList() 
		{
		}

		protected override  void GetLocationList()
		{
		}
	}
}
