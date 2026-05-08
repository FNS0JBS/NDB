#region File_Summary
	///<summary>
	///#################################################################################
	///
	/// File Name:			NdbFSPA002.cs
	/// Goal:				Implement CER 1360 to merge 2 reports, number and percentage 
	///						and develop a new report
	/// Summary:			FNS-101 - Racial Household Participation & Percentage 
	///						Distribution By Project Area Report
	/// Author:				Xiuping Xu
	/// Date:				07/16/2007
	/// Category:			Canned Report
	/// Related Form:		Form 101
	/// Related Elements:	
	///						For Form 101 
	///						Before 2007: 23001 -- 23006
	///						After 2007: 23007 -- 23030
	///	Element Details:		
	///								
	/// History:			First Version: 07/16/2007
	/// 
	///#################################################################################
	///</summary>
#endregion File_Summary

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{
	/// <summary>
	/// Summary description for NdbFSPA002.
	/// </summary>
	public abstract class NdbFSPA002 : NdbReport{
		protected int cyMonth, fiscalYear, sheetNumber;
		string errorString = "There is no data for the selected criteria.";
		string note = "Note: * indicates state, regional, national totals are incomplete; One or more project areas have not reported FNS-101 data.";
		string con = NdbConfiguration.ConnectionString;

		//new definitions
		const int CAPTIONBACKGROUNDCOLOR = 0x2f4f4f;
		const int WHITECOLOR = 0xFFFFFF;
		const int BLACKCOLOR = 0x0;
		const int FONTSIZE = 8;
		const string FONTNAME = "Arial";
		const int OFFSET = 20;
		const int STARTROW = 6;
		int startRowInt = STARTROW, startColumnInt = 1;
		int [,] dataArrayInt = new int [10, 2];
		int [,] dataArrayTotalInt = new int [10, 2];
		int NumOfAgencyInt = 0;
		int totalUsedRowsInt = 0;
		int maxLinesInPageInt = 0;
		
		public NdbFSPA002()
		{
			sheetNumber = 0;
		}

		public override SAExcelApplication GenerateWorkBook() {

			int locationId, stateId, regionId;
			string projectId, stateName, stateShort, regionName, regionShort;
			xlApp = new SAExcelApplication();
			if (LocationIn.Replace(",","") == "X")
				locationId = -10;
			else
				locationId = Convert.ToInt32(LocationIn.Replace(",",""));
			projectId = ProjectIn.Replace(",","");
			
			//before 2007 call data from old FNS101 form, otherwise call data from new FNS101 form
			if (this.fiscalYear < 2007)
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this._reportName+ "1.xlsx",false);
			else
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this._reportName+ "2.xlsx",false);

			if(locationId > 0){
				DataSet dsLocation = GetLocationInfo(locationId);
				DataTable dtLocation = dsLocation.Tables[0];
				stateId = Convert.ToInt32(dtLocation.Rows[0]["StateId"]);
				stateName = dtLocation.Rows[0]["StateName"].ToString();
				stateShort = dtLocation.Rows[0]["StateShort"].ToString();
				regionId = Convert.ToInt32(dtLocation.Rows[0]["RegionId"]);
				regionShort = dtLocation.Rows[0]["RegionShort"].ToString();
				regionName = dtLocation.Rows[0]["RegionName"].ToString().Replace(" Region","");

				AddState(xlApp, cyMonth, projectId, stateId, stateName, stateShort, regionName);		//single state
				AddSheet(xlApp, cyMonth, projectId, regionId, regionName, regionShort, "");	//region total
			}
			else if (locationId == -10) {
				for (int i=-8; i<0; i++){
					AddStates(xlApp, i, cyMonth, projectId);	//all states in the region
				}
			}
			else if (locationId < 0) {
				AddStates(xlApp, locationId, cyMonth, projectId);
			}
			AddSheet(xlApp, cyMonth, projectId, 0, "U.S.", "U.S.", "");		//US total			

			return xlApp;
		}

		private void AddStates(SAExcelApplication xlApp, int locationId, int cyMonth, string projectId){	//all states in the region

			DataSet dsLocation = GetLocationInfo(locationId);
			DataTable dtLocation = dsLocation.Tables[0];
			for (int i=0; i<dtLocation.Rows.Count; i++){	
				AddState(xlApp, cyMonth, projectId, Convert.ToInt32(dtLocation.Rows[i]["StateId"]), dtLocation.Rows[i]["StateName"].ToString(), dtLocation.Rows[i]["StateShort"].ToString(), dtLocation.Rows[0]["RegionName"].ToString().Replace(" Region",""));	
			}
			AddSheet(xlApp, cyMonth, projectId, Convert.ToInt32(dtLocation.Rows[0]["RegionId"]), dtLocation.Rows[0]["RegionName"].ToString().Replace(" Region",""), dtLocation.Rows[0]["RegionShort"].ToString(), "");	
			
		}

		private void AddState(SAExcelApplication xlApp, int cyMonth, string projectId, int locationId, string locationName, string locationShort, string parentName){
			
			DataSet dsActual = SqlAccess.ExecuteDataset(con, CommandType.Text, ActualSubmission(locationId, cyMonth, projectId));
			DataTable dtActual = dsActual.Tables[0];
			
			for (int i=0; i<dtActual.Rows.Count; i++){
				AddSheet(xlApp, cyMonth, dtActual.Rows[i]["ProgramId"].ToString(), locationId, locationName, locationShort, parentName);
			}
			if (dtActual.Rows.Count > 1)
				AddSheet(xlApp, cyMonth, "ALL", locationId, locationName, locationShort, parentName);
		}

		private string ActualSubmission(int locationId, int cyMonth, string projectId){
			StringBuilder sql;
			if (this.fiscalYear >= 2007)
			{
				sql = new StringBuilder(@"
				SELECT M.ProgramId, Count(distinct M.AgencyId) As ActualAgency FROM TSubmission101 M
				$LOCATIONJOIN$
				WHERE M.ForCyMonth = $CYMONTH$
				AND M.ProgramId $PROJECTID$
				AND M.StatusId = 'P'
				$LOCATIONID$
				GROUP BY M.ProgramId
				ORDER BY M.ProgramId
				");
			}
			else
			{
				//StringBuilder sql;
	
				if (locationId > 0)
				{
					sql = new StringBuilder (@"
							SELECT M.ProgramId, Count(distinct M.AgencyId) ActualAgency 
							FROM s1.dbo.TMeasure023 M $LOCATIONJOIN$
							Inner Join TAgency_Program_FormWhen APFW on A.Agencyid = APFW.AgencyId 
							WHERE M.CyMOnth = $CYMONTH$ AND M.ProgramId $PROJECTID$ $LOCATIONID$
							and M.Cymonth between APFW.CYMonthStart AND APFW.CYMonthEnd 
							AND M.IsUserEstimate = 0 AND M.IsSystemEstimate = 0
							GROUP BY M.ProgramId ORDER BY M.ProgramId
							");
				}
				else if ((locationId < 0) && (locationId > -10))
				{
					sql = new StringBuilder (@"
							SELECT M.ProgramId, Count(Distinct M.AgencyId) ActualAgency 
							FROM s1.dbo.TMeasure023 M $LOCATIONJOIN$
							Inner Join TAgency_Program_FormWhen APFW on A.Agencyid = APFW.AgencyId 
							WHERE M.CyMOnth = $CYMONTH$ AND M.ProgramId $PROJECTID$ $LOCATIONID$
							and M.Cymonth between APFW.CYMonthStart AND APFW.CYMonthEnd 
							AND M.IsUserEstimate = 0 AND M.IsSystemEstimate = 0
							GROUP BY M.ProgramId ORDER BY M.ProgramId
							");
				}
				else	//Nation
					sql = new StringBuilder (@"
							SELECT M.ProgramId, Count(Distinct M.AgencyId) ActualAgency 
							FROM s1.dbo.TMeasure023 M INNER JOIN TAgency A ON M.AgencyId = A.AgencyId
							Inner Join TAgency_Program_FormWhen APFW on A.Agencyid = APFW.AgencyId 
							WHERE M.CyMOnth = $CYMONTH$ AND M.ProgramId $PROJECTID$ 
							and M.Cymonth between APFW.CYMonthStart AND APFW.CYMonthEnd 
							AND M.IsUserEstimate = 0 AND M.IsSystemEstimate = 0
							GROUP BY M.ProgramId ORDER BY M.ProgramId
							");
	
			}
			ReplaceParameter(sql, cyMonth, locationId, projectId);
			return sql.ToString();
		}

		private string CheckTotal(int locationId, int cyMonth, string projectId){
//			StringBuilder sql = new StringBuilder(@"
//				SELECT M.ProgramId, COUNT(*) As NumAgency FROM TAgency_Program_FormWhen M
//				$LOCATIONJOIN$
//				WHERE $CYMONTH$ BETWEEN M.CYMonthStart AND M.CYMonthEnd
//				AND FormId = '101'
//				AND ProgramId $PROJECTID$
//				$LOCATIONID$
//				GROUP BY M.ProgramId
//				ORDER BY M.ProgramId
//			");

			StringBuilder sql;

			if ((locationId > 0) || ((locationId < 0) && (locationId > -10)))
				sql = new StringBuilder(@"
					SELECT M.ProgramId, COUNT(Distinct A.AgencyID) As NumAgency FROM TAgency_Program_FormWhen M
					$LOCATIONJOIN$
					Inner Join TAgency_Agencytype AT on A.AgencyId=AT.AgencyId 
					WHERE $CYMONTH$ BETWEEN M.CYMonthStart AND M.CYMonthEnd
					AND FormId = '101' And AT.AgencyTypeId <> 'SA' 
					AND ProgramId $PROJECTID$
					$LOCATIONID$
					GROUP BY M.ProgramId
					ORDER BY M.ProgramId
				");
			else
				sql = new StringBuilder(@"
					SELECT M.ProgramId, COUNT(Distinct AgencyID) As NumAgency FROM TAgency_Program_FormWhen M
					$LOCATIONJOIN$
					WHERE $CYMONTH$ BETWEEN M.CYMonthStart AND M.CYMonthEnd
					AND FormId = '101' 
					AND ProgramId $PROJECTID$
					$LOCATIONID$
					GROUP BY M.ProgramId
					ORDER BY M.ProgramId
				");

			ReplaceParameter(sql, cyMonth, locationId, projectId);
			return sql.ToString();
		}
			
		private void ReplaceParameter(StringBuilder sql, int cyMonth, int locationId, string projectId){
			sql.Replace("$CYMONTH$", cyMonth.ToString());

			if (projectId == "ALL"){
				sql.Replace("$PROJECTID$", " LIKE 'FSP.%'");
			}
			else {
				sql.Replace("$PROJECTID$", " = '" + projectId + "'");
			}

			if (locationId > 0){
				sql.Replace("$LOCATIONJOIN$", "INNER JOIN TAgency A ON A.AgencyId = M.AgencyId");
				sql.Replace("$LOCATIONID$", "AND A.StateId = " + locationId.ToString());
			}
			else if ((locationId < 0) && (locationId > -10)){
				sql.Replace("$LOCATIONJOIN$", @"INNER JOIN TAgency A ON M.AgencyId = A.AgencyId
												INNER JOIN TSTATE S ON A.StateId = S.StateId");
				sql.Replace("$LOCATIONID$", "AND S.RegionId = " + locationId.ToString());
			}
			else {
				sql.Replace("$LOCATIONJOIN$", "");
				sql.Replace("$LOCATIONID$", "");
			}
		}

		private DataSet GetLocationInfo(int locationId){
			StringBuilder sql = new StringBuilder(@"
				SELECT S.StateId, S.Name StateName, S.ShortName StateShort, R.RegionId, R.Name RegionName, R.ShortName RegionShort 
				FROM TState S
				INNER JOIN TRegion R ON S.RegionId = R.RegionId
				WHERE R.RegionId = $LOCATIONID$ OR S.StateId = $LOCATIONID$
			");
			sql.Replace("$LOCATIONID$", locationId.ToString());
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString());
		}

		private void AddSheet(SAExcelApplication xlApp, int cyMonth, string projectId, int locationId, string locationName, string locationShort, string parentName){
			int numColumns;
			string projectDesc;
			SAWorksheet sheet = createOneSheet();

			//set up the title/caption
			startRowInt = STARTROW;
			if (this.fiscalYear < 2007)	//merged report
				numColumns = 9;
			else
				numColumns = 8;
			
			if (projectId == "ALL"){
				sheet.Name = locationShort;
				projectDesc = "";
			}
			else{
//				sheet.Name = locationShort + " (" + projectId.Substring(4,8) + ")";
				sheet.Name = locationShort + " (" + projectId.Substring(4,8).Replace(".", "-") + ")";
//				projectDesc = projectId.Substring(4,8);
				projectDesc = projectId.Substring(4,8).Replace(".", "-");
			}

			if (this.fiscalYear < 2007)	//merged report
				sheet.Cells[3, 4].Value = "July " + fiscalYear.ToString();
			else
			{
				sheet.Cells[3, 2].Format.Font.Bold = 1; 
				sheet.Cells[3, 2].Value = "July " + fiscalYear.ToString();
			}

			if (parentName == ""){
				sheet.Cells[2,1].Value = locationName.ToUpper();
//				sheet.Cells[3,1].Value = projectDesc;
				sheet.Cells[3,1].Value = projectDesc.Replace(".", "-");
			}
			else {
				sheet.Cells[2,1].Value = parentName.ToUpper();
				sheet.Cells[3,1].Value = locationName.ToUpper();
//				sheet.Cells[4,1].Value = projectDesc;
				sheet.Cells[4,1].Value = projectDesc.Replace(".", "-");
			}

			if (fiscalYear < 2007)
			{
				sheet.Cells[1, 14].Value = "Date: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2, 14].Value = "Time: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			}
			else
			{
				sheet.Cells[1, 7].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2, 7].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			}

			DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetData(locationId, cyMonth, projectId));
			DataTable dt = ds.Tables[0];
			int row = dt.Rows.Count;
			int col = dt.Columns.Count;
			int actualTotal = 0;
			int shouldTotal = 0;
			int startRow = 7;
			int hasNote = 0;
			double [] sum = new double [6];
			double percent = 0.0;
			string rowHeader;

			//new definition
			int ii = 0;
			double [] dataArrayDouble = new double [col * 2]; 
			int totalAgencyNumInt = 0;
//			int columnInt = 0;

			//if no data return immediately
			if (row == 0)
			{
				sheet.Cells[startRow,2].Value = errorString;
				sheet.Cells[4, 1].Value = ""; 
				return;
			}

			for (ii = 0; ii < col * 2; ii++)
				dataArrayDouble[ii] = 0.0;

			if (fiscalYear < 2007)
			{
//				columnInt = 15;
				if (row > maxLinesInPageInt)
					maxLinesInPageInt = row + 10;
			}
			else
			{
//				columnInt = 7;
				if (row * OFFSET > maxLinesInPageInt)
					maxLinesInPageInt = row * OFFSET;
			}

			for (int r = 7; r < maxLinesInPageInt; r++)
				for (int c = 1; c < 7; c++)
				{
					sheet.Cells[r, c].ClearContents();
					//sheet.Cells[r, c].Format.set_BorderLineStyle(SACellBorderIndex.sabpAll,SABorderLineStyle.sadgNone);
				}
			
			if (this.fiscalYear >= 2007)	//new report
			{
				//intializing total data array
				for (int Row = 0; Row < 10; Row ++)
					for (int Column = 0; Column < 2; Column ++)
						dataArrayTotalInt[Row, Column] = 0; 

				for (int k = 0; k < row; k++)
				{
					//intializing data array
					for (int Row = 0; Row < 10; Row ++)
						for (int Column = 0; Column < 2; Column ++)
							dataArrayInt[Row, Column] = 0; 

					//storing data from query to data array
					dataArrayInt[0, 0] = Convert.ToInt32(dt.Rows[k][2]);
					dataArrayInt[0, 1] = Convert.ToInt32(dt.Rows[k][3]);

					dataArrayInt[1, 0] = Convert.ToInt32(dt.Rows[k][4]);
					dataArrayInt[1, 1] = Convert.ToInt32(dt.Rows[k][5]);

					dataArrayInt[2, 0] = Convert.ToInt32(dt.Rows[k][6]);
					dataArrayInt[2, 1] = Convert.ToInt32(dt.Rows[k][7]);

					dataArrayInt[3, 0] = Convert.ToInt32(dt.Rows[k][8]);
					dataArrayInt[3, 1] = Convert.ToInt32(dt.Rows[k][9]);

					dataArrayInt[4, 0] = Convert.ToInt32(dt.Rows[k][10]);
					dataArrayInt[4, 1] = Convert.ToInt32(dt.Rows[k][11]);

					dataArrayInt[5, 0] = Convert.ToInt32(dt.Rows[k][12]);
					dataArrayInt[5, 1] = Convert.ToInt32(dt.Rows[k][13]);

					dataArrayInt[6, 0] = Convert.ToInt32(dt.Rows[k][14]);
					dataArrayInt[6, 1] = Convert.ToInt32(dt.Rows[k][15]);

					dataArrayInt[7, 0] = Convert.ToInt32(dt.Rows[k][16]);
					dataArrayInt[7, 1] = Convert.ToInt32(dt.Rows[k][17]);

					dataArrayInt[8, 0] = Convert.ToInt32(dt.Rows[k][18]);
					dataArrayInt[8, 1] = Convert.ToInt32(dt.Rows[k][19]);

					dataArrayInt[9, 0] = Convert.ToInt32(dt.Rows[k][20]);
					dataArrayInt[9, 1] = Convert.ToInt32(dt.Rows[k][21]);

					//Calculating the total numbers
					for (int Row = 0; Row < 10; Row ++)
						for (int Column = 0; Column < 2; Column ++)
							dataArrayTotalInt [Row, Column] = dataArrayTotalInt [Row, Column] + dataArrayInt [Row, Column];

					//presenting data in the sheet for agency
					SetLayout(sheet, dt.Rows[k][0].ToString(), dt.Rows[k][1].ToString(), 0);
					startRowInt += OFFSET;
					NumOfAgencyInt++;

					totalAgencyNumInt++;
				}
				//show agencies total, inlcude state, region and U.S.
//				if (parentName.Trim().Length > 0 )
					SetLayout(sheet, "(" + totalAgencyNumInt.ToString(), "Project Areas)", 1);
                
				NumOfAgencyInt = 0;
			}
			else	//merged report
			{
				if (row == 0)
				{
					sheet.Cells[startRow,2].Value = errorString;
				}
				else
				{
					DataSet dsTotal = SqlAccess.ExecuteDataset(con, CommandType.Text, CheckTotal(locationId, cyMonth, projectId));
					DataTable dtTotal = dsTotal.Tables[0];
					DataSet dsActual = SqlAccess.ExecuteDataset(con, CommandType.Text, ActualSubmission(locationId, cyMonth, projectId));
					DataTable dtActual = dsActual.Tables[0];
					if (locationId > 0)
						rowHeader = "TOTAL STATE PROJECT AREAS"; 
					else if (locationId < 0)
						rowHeader = "TOTAL REGIONAL PROJECT AREAS"; 
					else
						rowHeader = "TOTAL NATIONAL PROJECT AREAS"; 
					//populate data
					if ((locationId > 0)&&(projectId != "ALL"))
					{	//for state
						for (int i=0; i<row; i++)
						{
							sheet.Cells[startRow+i,2].Format.Number = "0000000";
							for (int j=0; j<col; j++)
							{
								if (this.fiscalYear < 2007 || (j<2))	//merged report
								{
									if (j < 3)
										ii = j;
									else
										ii = j * 2 - 2;
									sheet.Cells[startRow+i,ii+2].Value = dt.Rows[i][j].ToString();
									if (ii >= 2)
										dataArrayDouble[ii + 2] = Convert.ToDouble (dt.Rows[i][j].ToString()); 
								}
								else
								{
									if (Convert.ToDouble(dt.Rows[i][col-1]) != 0.0)
										percent = Convert.ToDouble(dt.Rows[i][j])/Convert.ToDouble(dt.Rows[i][col-1])*100;
									else
										percent = 0;
									sheet.Cells[startRow+i,j+2].Value = percent;  
								}
								if (j>1)
									sum[j-2] = sum[j-2]+Convert.ToDouble(dt.Rows[i][j]);
							}

							//Calculating Percentage 
							for (int k = 4; k < col * 2; k += 2)
							{
								if (dataArrayDouble[col * 2 - 2] != 0.0)
								{
									sheet.Cells[startRow + i, k + 1].Value = dataArrayDouble[k] / dataArrayDouble[col * 2 - 2];
								}
							}
							ii = 0;
						}
					
						sheet.Cells[startRow+row,2].Value = locationName.ToUpper();           
						sheet.Cells[startRow+row,3].Value = projectDesc;
					
						for (int i = 0; i < col * 2; i++)
							dataArrayDouble[i] = 0.0;

						ii = 2;
						for (int k=0; k<numColumns-3; k++)
						{
							if (this.fiscalYear < 2007)	//merged report
							{
								ii+=2;	
								sheet.Cells[startRow+row, ii].Value = sum[k];
								dataArrayDouble[ii] = sum[k];
							}
							else
								sheet.Cells[startRow+row, k+4].Value = sum[k]/sum[numColumns-3]*100;
						}

						//Calculating percentage
						for (int i = 5; i < col * 2; i += 2)
						{
							if (dataArrayDouble[col * 2 - 2] != 0.0)
								sheet.Cells[startRow+row, i].Value = 
									dataArrayDouble[i - 1] / dataArrayDouble[col * 2 - 2];	
							else
								sheet.Cells[startRow+row, i].Value = 0;
						}

						for (int k=1; k<=numColumns + 6; k++)
						{
							sheet.Cells[startRow+row,k].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
							sheet.Cells[startRow+row,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgThin);
						}
						sheet.Cells[startRow+row+1,2].Value = rowHeader + ":  " + dtActual.Rows[0]["ActualAgency"].ToString();
						for (int k=1; k<=numColumns + 6; k++)
						{
							sheet.Cells[startRow+row+1,k].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
							sheet.Cells[startRow+row+1,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);
						}
						if (dtTotal.Rows.Count > 0)
							if (row < Convert.ToInt32(dtTotal.Rows[0]["NumAgency"]))
							{
								sheet.Cells[startRow+row,1].Value = "*";
								sheet.Cells[startRow+row+2,1].Value = note;
							}
					}
					else if ((projectId != "ALL")||(dtActual.Rows.Count == 1))
					{	//////Region?
						for (int i = 0; i < col * 2; i++)
							dataArrayDouble[i] = 0.0;

						for (int j=0; j<col; j++)
						{
							if (this.fiscalYear < 2007 || (j<2))	//merged report
							{
								if (j < 2)
//									sheet.Cells[startRow,j + 2].Value = dt.Rows[0][j].ToString();
									sheet.Cells[startRow,j + 2].Value = dt.Rows[0][j].ToString().Replace(".", "-");
								else
								{
									sheet.Cells[startRow,j * 2].Value = dt.Rows[0][j].ToString();	
									dataArrayDouble[j * 2] = Convert.ToDouble(dt.Rows[0][j].ToString()); 
								}
							} 
							else
							{
								if (Convert.ToDouble(dt.Rows[0][col-1]) != 0.0)
									percent = Convert.ToDouble(dt.Rows[0][j])/Convert.ToDouble(dt.Rows[0][col-1])*100;
								else
									percent = 0;
								sheet.Cells[startRow,j+2].Value = percent;
							}
						}
						//Calculating percentage
						for (int i = 5; i < col * 2; i += 2)
						{
							if (dataArrayDouble[col * 2 - 2] != 0.0)
								sheet.Cells[startRow, i].Value = 
									dataArrayDouble[i - 1] / dataArrayDouble[col * 2 - 2];	
							else
								sheet.Cells[startRow, i].Value =  0;
						}

						sheet.Cells[startRow+1,2].Value = rowHeader + ":  " + dtActual.Rows[0]["ActualAgency"].ToString();  
						for (int k=1; k<=numColumns + 6; k++)
						{
							sheet.Cells[startRow+1,k].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
							sheet.Cells[startRow+1,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);
						}
						if (Convert.ToInt32(dtActual.Rows[0]["ActualAgency"]) < Convert.ToInt32(dtTotal.Rows[0]["NumAgency"]))
						{
							sheet.Cells[startRow,1].Value = "*";
							sheet.Cells[startRow+2,1].Value = note;
						}
					}
					else 
					{
						for (int i=0; i<row; i++)
						{
							for (int j=0; j<col; j++)
							{
								if (j < 2)
									sheet.Cells[startRow+2*i,j+2].Value = dt.Rows[i][j].ToString();
								else
								{
									sheet.Cells[startRow+2*i,j*2].Value = dt.Rows[i][j].ToString();
									if (Convert.ToDouble(dt.Rows[i][col-1]) != 0.0)
										percent = Convert.ToDouble(dt.Rows[i][j])/Convert.ToDouble(dt.Rows[i][col-1]);
									else
										percent = 0;
									sheet.Cells[startRow+2*i,j*2+1].Value = percent;
								}

								if (j>1)
									sum[j-2] = sum[j-2]+Convert.ToDouble(dt.Rows[i][j]);
							}
							sheet.Cells[startRow+2*i+1,2].Value = rowHeader + ":  " + dtActual.Rows[i]["ActualAgency"].ToString();
							actualTotal = actualTotal + Convert.ToInt32(dtActual.Rows[i]["ActualAgency"]);
							for (int m=0; m<dtTotal.Rows.Count; m++)
							{	//dtTotal might have more rows than dtActual
								if ((dtActual.Rows[i]["ProgramId"].ToString() == dtTotal.Rows[m]["ProgramId"].ToString())
									&& (Convert.ToInt32(dtActual.Rows[i]["ActualAgency"]) < Convert.ToInt32(dtTotal.Rows[m]["NumAgency"])))
								{ 
									sheet.Cells[startRow+2*i,1].Value = "*";
									hasNote++;
								}
							}	
						}

						sheet.Cells[startRow+2*row,2].Value = dt.Rows[0]["Header1"].ToString() + " GRAND TOTAL";           
						for (int k=0; k<numColumns-3; k++)
						{
							sheet.Cells[startRow+2*row, k * 2 + 4].Value = sum[k];
							if (sum[5] != 0)
								sheet.Cells[startRow+2*row, k * 2 + 5].Value = sum[k]/sum[5];
						}
						for (int k=1; k<=numColumns + 6; k++)
						{
							sheet.Cells[startRow+2*row,k].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
							sheet.Cells[startRow+2*row,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgThin);
						}
						for (int m=0; m<dtTotal.Rows.Count; m++)
						{
							shouldTotal = shouldTotal + Convert.ToInt32(dtTotal.Rows[m]["NumAgency"]);
						}
							
						if (shouldTotal > actualTotal)
						{
							sheet.Cells[startRow+2*row,1].Value = "*";
							hasNote++;
						}
						sheet.Cells[startRow+2*row+1,2].Value = rowHeader + ":  " + actualTotal.ToString();
						for (int k=1; k<=numColumns + 6; k++)
						{
							sheet.Cells[startRow+2*row+1,k].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
							sheet.Cells[startRow+2*row+1,k].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);
						}
						if (hasNote>0)
						{
							sheet.Cells[startRow+2*row+2,1].Value = note;
						}
					}

//					if (this.ReportName == "FSPA002R2")
//					{  // clean last colum for FSPA002R2
//						for (int n=1; n<300; n++)
//						{
//							sheet.Cells[n,9].Value = "";
//						}
//					}
				}
			}
		}

		private string GetData(int locationId, int cyMonth, string projectId){
			
			StringBuilder sql;

			string columns;
			if (this.fiscalYear < 2007)
			{
				columns = @"
							SUM(Case M.ElementId When '23001' Then M.CellValue Else 0 End) Col1, 
							SUM(Case M.ElementId When '23002' Then M.CellValue Else 0 End) Col2,
							SUM(Case M.ElementId When '23003' Then M.CellValue Else 0 End) Col3,
							SUM(Case M.ElementId When '23004' Then M.CellValue Else 0 End) Col4,
							SUM(Case M.ElementId When '23005' Then M.CellValue Else 0 End) Col5,
							SUM(Case M.ElementId When '23006' Then M.CellValue Else 0 End) Col6
						   ";
			}
			else
			{
				columns = @"
							SUM(Case M.ElementId When '23007' Then M.CellValue Else 0 End) Col1, 
							SUM(Case M.ElementId When '23008' Then M.CellValue Else 0 End) Col2,
							SUM(Case M.ElementId When '23009' Then M.CellValue Else 0 End) Col3,
							SUM(Case M.ElementId When '23010' Then M.CellValue Else 0 End) Col4,
							SUM(Case M.ElementId When '23011' Then M.CellValue Else 0 End) Col5,
							SUM(Case M.ElementId When '23012' Then M.CellValue Else 0 End) Col6,
							SUM(Case M.ElementId When '23013' Then M.CellValue Else 0 End) Col7, 
							SUM(Case M.ElementId When '23014' Then M.CellValue Else 0 End) Col8,
							SUM(Case M.ElementId When '23015' Then M.CellValue Else 0 End) Col9,
							SUM(Case M.ElementId When '23016' Then M.CellValue Else 0 End) Col10,
							SUM(Case M.ElementId When '23017' Then M.CellValue Else 0 End) Col11,
							SUM(Case M.ElementId When '23018' Then M.CellValue Else 0 End) Col12,
							SUM(Case M.ElementId When '23019' Then M.CellValue Else 0 End) Col13, 
							SUM(Case M.ElementId When '23020' Then M.CellValue Else 0 End) Col14,
							SUM(Case M.ElementId When '23021' Then M.CellValue Else 0 End) Col15,
							SUM(Case M.ElementId When '23022' Then M.CellValue Else 0 End) Col16,
							SUM(Case M.ElementId When '23023' Then M.CellValue Else 0 End) Col17,
							SUM(Case M.ElementId When '23024' Then M.CellValue Else 0 End) Col18,
							SUM(Case M.ElementId When '23025' Then M.CellValue Else 0 End) Col19, 
							SUM(Case M.ElementId When '23026' Then M.CellValue Else 0 End) Col20,
							SUM(Case M.ElementId When '23027' Then M.CellValue Else 0 End) Col21,
							SUM(Case M.ElementId When '23028' Then M.CellValue Else 0 End) Col22,
							SUM(Case M.ElementId When '23029' Then M.CellValue Else 0 End) Col23,
							SUM(Case M.ElementId When '23030' Then M.CellValue Else 0 End) Col24
						   ";
			}

			if ((locationId > 0) && (projectId != "ALL")){
				sql = new StringBuilder(@"
				SELECT substring(M.AgencyId,1,2)+'-'+substring(M.AgencyId,3,3)+'-'+substring(M.AgencyId,6,2) Header1, A.Name Header2, $COLUMNS$
					FROM $DB$.dbo.TMeasure023 M
				INNER JOIN TAgency A ON M.AgencyId = A.AgencyId
				WHERE M.CyMOnth = $CYMONTH$ 
					AND M.ProgramId $PROJECTID$ 
					AND M.StateId = $LOCATIONID$ 
					AND M.IsUserEstimate = 0 AND M.IsSystemEstimate = 0
				GROUP BY M.AgencyId, A.Name 
				ORDER BY M.AgencyId
				");
			}
			else if (locationId > 0){
				sql = new StringBuilder(@"
				SELECT UPPER(S.Name) Header1, SUBSTRING(M.ProgramId,5,8) Header2, $COLUMNS$
				FROM $DB$.dbo.TMeasure023 M
				INNER JOIN TState S ON S.StateId = M.StateId
				WHERE CyMOnth = $CYMONTH$ 
					AND M.ProgramId $PROJECTID$ 
					AND M.StateId = $LOCATIONID$ 
					AND M.IsUserEstimate = 0 AND M.IsSystemEstimate = 0
				GROUP BY S.Name, M.ProgramId
				ORDER BY M.ProgramId
				");
			}
			else if (locationId < 0){
				sql = new StringBuilder(@"
				SELECT UPPER(R.ShortName) Header1, SUBSTRING(M.ProgramId,5,8) Header2, $COLUMNS$
				FROM $DB$.dbo.TMeasure023 M
				INNER JOIN TRegion R ON R.RegionId = M.RegionId
				WHERE CyMOnth = $CYMONTH$ 
					AND M.ProgramId $PROJECTID$ 
					AND M.RegionId = $LOCATIONID$ 
				AND M.IsUserEstimate = 0 AND M.IsSystemEstimate = 0
				GROUP BY R.ShortName, M.ProgramId
				ORDER BY M.ProgramId
				");
			}
			else {
				sql = new StringBuilder(@"
				SELECT 'NATIONAL' Header1, SUBSTRING(M.ProgramId,5,8) Header2, $COLUMNS$
				FROM $DB$.dbo.TMeasure023 M
				WHERE CyMOnth = $CYMONTH$ AND M.ProgramId $PROJECTID$ 
				AND M.IsUserEstimate = 0 AND M.IsSystemEstimate = 0
				GROUP BY M.ProgramId
				ORDER BY M.ProgramId
				");
			}

			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql.Replace("$CYMONTH$", cyMonth.ToString());
			sql.Replace("$LOCATIONID$", locationId.ToString());
			if (projectId == "ALL"){
				sql.Replace("$PROJECTID$", " LIKE 'FSP.%'");
			}
			else {
				sql.Replace("$PROJECTID$", " = '" + projectId + "'");
			}

			sql.Replace("$COLUMNS$", columns);
            
			return sql.ToString();
		}

		private SAWorksheet createOneSheet() {
			
			if ((sheetNumber > 0) && (fiscalYear >= 2007))
				xlApp.Worksheets.Add("sheet");
			else if (sheetNumber > 0)
				xlApp.Worksheets[sheetNumber].Copy();

			sheetNumber++;
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 

			if ((sheetNumber > 1) && (fiscalYear >= 2007))
			{
				//for addtional sheet re-apply the sheet layout 
				sheet.PageSetup.Orientation = SAXlPageOrientation.saxlLandscape; 
				sheet.Cells.set_ColumnWidth(1, 14.14); 
				sheet.Cells.set_ColumnWidth(2, 71.14); 
				sheet.Cells.set_ColumnWidth(3, 9.57); 
				sheet.Cells.set_ColumnWidth(4, 9.57); 

				sheet.Cells.set_ColumnWidth(5, 0.001);
							
				sheet.Cells.set_ColumnWidth(6, 9.57); 
				sheet.Cells.set_ColumnWidth(7, 9.57); 

				sheet.Cells.MergeCells(1, 2, 1, 3); 
				sheet.Cells.MergeCells(2, 2, 1, 3);
				sheet.Cells.MergeCells(3, 2, 1, 3);

				sheet.PageSetup.TopMargin = 0.65;
				sheet.PageSetup.BottomMargin = 0.65;
				sheet.PageSetup.LeftMargin = 0.5;
				sheet.PageSetup.RightMargin = 0.5;
				sheet.PageSetup.HeaderMargin = 0.5;
				sheet.PageSetup.FooterMargin = 0.5;

//				sheet.Cells [1, 1].Value = "FSP101.R2";
				sheet.Cells [1, 1].Value = "SNAP-R4";
//				sheet.Cells [1, 2].Value = "National Data Bank Version 8.2 - Food Stamp Program";
				sheet.Cells [1, 2].Value = "National Data Bank Version 8.2 - Supplemental Nutrition Assistance Program";
				sheet.Cells [1, 2].Format.Font.Bold = 1;
				sheet.Cells [1, 2].Format.Font.Size = FONTSIZE; 
				sheet.Cells [1, 2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
				sheet.Cells [2, 2].Value = "FNS-101 - Racial Household Participation & Percentage Distribution By Project Area";
				sheet.Cells [2, 2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
				sheet.Cells [2, 2].Format.VerticalAlignment = SACellVerticalAlignment.savaCenter;
				sheet.Cells [2, 2].Format.Font.Bold = 1;
				sheet.Cells [2, 2].Format.Font.Size = FONTSIZE;
				sheet.Cells [3, 2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;

				sheet.Cells [1, 1].Format.Font.Bold = 1; 
				sheet.Cells [1, 1].Format.Font.Size = FONTSIZE;
				sheet.Cells [1, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft ;
				sheet.Cells [2, 1].Format.Font.Bold = 1;
				sheet.Cells [2, 1].Format.Font.Size = FONTSIZE;
				sheet.Cells [2, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft ;
				sheet.Cells [3, 1].Format.Font.Bold = 1;
				sheet.Cells [3, 1].Format.Font.Size = FONTSIZE;
				sheet.Cells [3, 2].Format.Font.Size = FONTSIZE;
				sheet.Cells [3, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft ;
				sheet.Cells [4, 1].Format.Font.Bold = 1;
				sheet.Cells [4, 1].Format.Font.Size = FONTSIZE;
				sheet.Cells [4, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft ;
				sheet.Cells [1, 6].Value = "Date:";
				sheet.Cells [1, 6].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight; 
				sheet.Cells [2, 6].Value = "Time:";
				sheet.Cells [2, 6].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;

				sheet.Cells [1, 6].Format.Font.Size = FONTSIZE;
				sheet.Cells [1, 7].Format.Font.Size = FONTSIZE;
				sheet.Cells [2, 6].Format.Font.Size = FONTSIZE;
				sheet.Cells [2, 7].Format.Font.Size = FONTSIZE;
			}

//			ClearSheetContents(sheet);
			sheet.ShowGridlines = 0;
			if (sheetNumber > 1){
				sheet.Cells[4,8].ClearContents();
				sheet.Cells[4,9].ClearContents();
				sheet.Cells[2,1].ClearContents();
				sheet.Cells[3,1].ClearContents();
				sheet.Cells[4,1].ClearContents();
                //for (int row = 7; row < 44; row++)
                //{
                //    for (int col = 1; col < 7; col++)
                //    {
                //        sheet.Cells[row, col].ClearContents();
                //        sheet.Cells[row, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpAll, SABorderLineStyle.sadgNone);
                //    }
                //}
			}
			SetFooter(sheet);

			return sheet; 
		}

		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();
			fiscalYear = Convert.ToInt32(timeIn[0]);
			cyMonth = fiscalYear*100+7;
		}

		protected override void GetLocationList() {
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}

		public void SetFooter(SAWorksheet sheet) {
			sheet.PageSetup.LeftFooter = "&6Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
			sheet.PageSetup.CenterFooter = "&6Page &P of &N";
			sheet.PageSetup.LeftHeader = @"&""Arial""&B&I&UInternal Use Only. Not Authorized For Release.";
		}

		//ShowTotal = 0: normal; ShowTotal = 1: Show Total Agencies data
		private void SetLayout(SAWorksheet sheet, string AgencyID, string AgencyName, int ShowTotal)	
		{
			//set up the page title/caption
            //sheet.PageSetup.SetPrintTitleRows(1, 3); 

			//set first caption line
			sheet.Cells.set_RowHeight(startRowInt + 1, 1.5); 

			//set second line (in section) height
//			sheet.Cells.set_RowHeight(startRowInt + 1, 18.5); //25.5); 
			sheet.Cells.set_RowHeight(startRowInt + 1, 14.5); //25.5); 

			//set caption background color
			sheet.Cells[startRowInt, 3].Format.BackgroundColor = CAPTIONBACKGROUNDCOLOR;
			sheet.Cells[startRowInt, 6].Format.BackgroundColor = CAPTIONBACKGROUNDCOLOR;

			//set caption values
			sheet.Cells.MergeCells(startRowInt, startColumnInt + 2, 1, 2);
			sheet.Cells[startRowInt, startColumnInt + 2].Format.BackgroundColor = BLACKCOLOR;;
			sheet.Cells[startRowInt, startColumnInt + 2].Format.Font.Color = WHITECOLOR;
			sheet.Cells[startRowInt, startColumnInt + 2].Value = "Household Participation";
			sheet.Cells[startRowInt, startColumnInt + 2].Format.Font.Size = FONTSIZE;	
			sheet.Cells[startRowInt, startColumnInt + 2].Format.Font.Bold = 1; 
			sheet.Cells[startRowInt, startColumnInt + 2].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt, startColumnInt + 2].Format.Font.Name = FONTNAME;  
			sheet.Cells[startRowInt, startColumnInt + 2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;

			sheet.Cells.MergeCells(startRowInt, startColumnInt + 5, 1, 2);
			sheet.Cells[startRowInt, startColumnInt + 5].Format.BackgroundColor = BLACKCOLOR;;
			sheet.Cells[startRowInt, startColumnInt + 5].Format.Font.Color = WHITECOLOR;
			sheet.Cells[startRowInt, startColumnInt + 5].Value = "Percentage Distribution";
			sheet.Cells[startRowInt, startColumnInt + 5].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt, startColumnInt + 5].Format.Font.Bold = 1;	
			sheet.Cells[startRowInt, startColumnInt + 5].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt, startColumnInt + 5].Format.Font.Name = FONTNAME;
			sheet.Cells[startRowInt, startColumnInt + 5].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;

			//copy/set the following format just like the previous one
            //if (startRowInt > STARTROW)
            //{
            //    sheet.Cells[startRowInt, startColumnInt + 2].Format = sheet.Cells[startRowInt - OFFSET, startColumnInt + 2].Format;
            //    sheet.Cells[startRowInt, startColumnInt + 5].Format = sheet.Cells[startRowInt - OFFSET, startColumnInt + 5].Format;
            //}

			//merged cells
			sheet.Cells.MergeCells(startRowInt + 6, startColumnInt, 5, 1);
			sheet.Cells[startRowInt + 6, startColumnInt].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			sheet.Cells[startRowInt + 6, startColumnInt].Format.VerticalAlignment = SACellVerticalAlignment.savaCenter;
			sheet.Cells[startRowInt + 6, startColumnInt].Format.WrapText = 1;

			sheet.Cells.MergeCells(startRowInt + 12, startColumnInt, 5, 1);
			sheet.Cells[startRowInt + 12, startColumnInt].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			sheet.Cells[startRowInt + 12, startColumnInt].Format.VerticalAlignment = SACellVerticalAlignment.savaCenter;
			sheet.Cells[startRowInt + 12, startColumnInt].Format.WrapText = 1;

			sheet.Cells.MergeCells(startRowInt + 1, startColumnInt + 2, 5, 1);
			sheet.Cells[startRowInt + 1, startColumnInt + 2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			sheet.Cells[startRowInt + 1, startColumnInt + 2].Format.VerticalAlignment = SACellVerticalAlignment.savaCenter;
			sheet.Cells[startRowInt + 1, startColumnInt + 2].Format.WrapText = 1;

			sheet.Cells.MergeCells(startRowInt + 1, startColumnInt + 3, 5, 1);
			sheet.Cells[startRowInt + 1, startColumnInt + 3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			sheet.Cells[startRowInt + 1, startColumnInt + 3].Format.VerticalAlignment = SACellVerticalAlignment.savaCenter;
			sheet.Cells[startRowInt + 1, startColumnInt + 3].Format.WrapText = 1;

			sheet.Cells.MergeCells(startRowInt + 1, startColumnInt + 5, 5, 1);
			sheet.Cells[startRowInt + 1, startColumnInt + 5].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			sheet.Cells[startRowInt + 1, startColumnInt + 5].Format.VerticalAlignment = SACellVerticalAlignment.savaCenter;
			sheet.Cells[startRowInt + 1, startColumnInt + 5].Format.WrapText = 1;

			sheet.Cells.MergeCells(startRowInt + 1, startColumnInt + 6, 5, 1);
			sheet.Cells[startRowInt + 1, startColumnInt + 6].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			sheet.Cells[startRowInt + 1, startColumnInt + 6].Format.VerticalAlignment = SACellVerticalAlignment.savaCenter;
			sheet.Cells[startRowInt + 1, startColumnInt + 6].Format.WrapText = 1;

			sheet.Cells.MergeCells(startRowInt + 5, startColumnInt, 1, 2);
			sheet.Cells[startRowInt + 1, startColumnInt + 5].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;

			//section top column title
			sheet.Cells[startRowInt + 1, startColumnInt + 2].Format.Font.Bold = 1;  
			sheet.Cells[startRowInt + 1, startColumnInt + 2].Format.ForegroundColor = 0;
			sheet.Cells[startRowInt + 1, startColumnInt + 2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			sheet.Cells[startRowInt + 1, startColumnInt + 2].Value = "Number of Household Contacts by Race";
			sheet.Cells[startRowInt + 1, startColumnInt + 2].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt + 1, startColumnInt + 3].Format.Font.Bold = 1;  
			sheet.Cells[startRowInt + 1, startColumnInt + 3].Format.ForegroundColor = 0;
			sheet.Cells[startRowInt + 1, startColumnInt + 3].Value = "No. of Hispanic or Latino Household Contacts Ethnicity";
			sheet.Cells[startRowInt + 1, startColumnInt + 3].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt + 1, startColumnInt + 5].Format.Font.Bold = 1;  
			sheet.Cells[startRowInt + 1, startColumnInt + 5].Format.ForegroundColor = 0;
			sheet.Cells[startRowInt + 1, startColumnInt + 5].Value = "% Distribution of Household Contacts";
			sheet.Cells[startRowInt + 1, startColumnInt + 5].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt + 1, startColumnInt + 6].Format.Font.Bold = 1;  
			sheet.Cells[startRowInt + 1, startColumnInt + 6].Format.ForegroundColor = 0;
			sheet.Cells[startRowInt + 1, startColumnInt + 6].Value = "% Distribution of Hispanic or Latino Contacts Ethnicity";
			sheet.Cells[startRowInt + 1, startColumnInt + 6].Format.Font.Size = FONTSIZE;

			//copy/set the following format just like the previous one
            //if (startRowInt > STARTROW)
            //{
            //    sheet.Cells[startRowInt + 1, startColumnInt + 2].Format = sheet.Cells[startRowInt + 1 - OFFSET, startColumnInt + 2].Format;
            //    sheet.Cells[startRowInt + 1, startColumnInt + 3].Format = sheet.Cells[startRowInt + 1 - OFFSET, startColumnInt + 3].Format;
            //    sheet.Cells[startRowInt + 1, startColumnInt + 5].Format = sheet.Cells[startRowInt + 1 - OFFSET, startColumnInt + 5].Format;
            //    sheet.Cells[startRowInt + 1, startColumnInt + 6].Format = sheet.Cells[startRowInt + 1 - OFFSET, startColumnInt + 6].Format;
            //}

			//first part
			sheet.Cells[startRowInt + 5, startColumnInt].Format.Font.Bold = 1;  
			sheet.Cells[startRowInt + 5, startColumnInt].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt + 5, startColumnInt].Value = "Project Area: " + AgencyID + " " + AgencyName;
			
			//copy/set the following format just like the previous one
            //if (startRowInt > STARTROW)
            //    sheet.Cells[startRowInt + 5, startColumnInt].Format = sheet.Cells[startRowInt + 5 - OFFSET, startColumnInt].Format;

			for (int k = 1; k <= 7; k ++)
			{
				sheet.Cells[startRowInt + 6, k].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
				sheet.Cells[startRowInt + 6, k].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
			}

			//section row title
			sheet.Cells[startRowInt + 6, startColumnInt].Format.Font.Bold = 1;
			sheet.Cells[startRowInt + 6, startColumnInt].Value = "Household Contacts Who Marked Only One Race";
			sheet.Cells[startRowInt + 6, startColumnInt].Format.Font.Size = FONTSIZE;

			//copy/set the following format just like the previous one
            //if (startRowInt > STARTROW)
            //    sheet.Cells[startRowInt + 6, startColumnInt].Format = sheet.Cells[startRowInt + 6 - OFFSET, startColumnInt].Format;

			sheet.Cells[startRowInt + 6, startColumnInt + 1].Format.Font.Bold = 0;
			sheet.Cells[startRowInt + 6, startColumnInt + 1].Value = "American Indian Or Alaska Native";
			sheet.Cells[startRowInt + 6, startColumnInt + 1].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt + 7, startColumnInt + 1].Format.Font.Bold = 0;
			sheet.Cells[startRowInt + 7, startColumnInt + 1].Value = "Asian";
			sheet.Cells[startRowInt + 7, startColumnInt + 1].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt + 8, startColumnInt + 1].Format.Font.Bold = 0;
			sheet.Cells[startRowInt + 8, startColumnInt + 1].Value = "Black Or African American";
			sheet.Cells[startRowInt + 8, startColumnInt + 1].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt + 9, startColumnInt + 1].Format.Font.Bold = 0;
			sheet.Cells[startRowInt + 9, startColumnInt + 1].Value = "Native Hawaiian Or Other Pacific Islander";
			sheet.Cells[startRowInt + 9, startColumnInt + 1].Format.Font.Size = FONTSIZE;
			sheet.Cells[startRowInt + 10, startColumnInt + 1].Format.Font.Bold = 0;
			sheet.Cells[startRowInt + 10, startColumnInt + 1].Value = "White";
			sheet.Cells[startRowInt + 10, startColumnInt + 1].Format.Font.Size = FONTSIZE;

			//copy/set the following format just like the previous one
            //if (startRowInt > STARTROW)
            //{
            //    sheet.Cells[startRowInt + 6, startColumnInt + 1].Format = sheet.Cells[startRowInt + 6 - OFFSET, startColumnInt + 1].Format;
            //    sheet.Cells[startRowInt + 7, startColumnInt + 1].Format = sheet.Cells[startRowInt + 7 - OFFSET, startColumnInt + 1].Format;
            //    sheet.Cells[startRowInt + 8, startColumnInt + 1].Format = sheet.Cells[startRowInt + 8 - OFFSET, startColumnInt + 1].Format;
            //    sheet.Cells[startRowInt + 9, startColumnInt + 1].Format = sheet.Cells[startRowInt + 9 - OFFSET, startColumnInt + 1].Format;
            //    sheet.Cells[startRowInt + 10, startColumnInt + 1].Format = sheet.Cells[startRowInt + 10 - OFFSET, startColumnInt + 1].Format;
            //}

			//set horizental delimiter
			sheet.Cells.set_RowHeight(startRowInt + 11, 3);

			for (int k = 1; k < 8; k ++)
				sheet.Cells[startRowInt + 11, k].Format.BackgroundColor = 12632256;

			//set vertical delimiter
			for (int k = 1; k < 12; k ++)	
			{
				sheet.Cells[startRowInt + 5 + k, 5].Format.BackgroundColor = 12632256;
				sheet.Cells[startRowInt + 5 + k, 5].Format.Pattern = SACellBackgroundPattern.saptrnThinDiagonalCrosshatch;
			}

			//second part
			sheet.Cells[startRowInt + 12, startColumnInt].Format.Font.Bold = 1;  
			sheet.Cells[startRowInt + 12, startColumnInt].Value = "Household Contacts Who Marked Two Races";
			sheet.Cells[startRowInt + 12, startColumnInt].Format.Font.Size = FONTSIZE;	

			//copy/set the following format just like the previous one
            //if (startRowInt > STARTROW)
            //    sheet.Cells[startRowInt + 12, startColumnInt].Format = sheet.Cells[startRowInt + 12 - OFFSET, startColumnInt].Format;

			sheet.Cells[startRowInt + 12, startColumnInt + 1].Format.Font.Bold = 0;
			sheet.Cells[startRowInt + 12, startColumnInt + 1].Value = "American Indian Or Alaska Native And White";
			sheet.Cells[startRowInt + 12, startColumnInt + 1].Format.Font.Size = FONTSIZE;	
			sheet.Cells[startRowInt + 13, startColumnInt + 1].Format.Font.Bold = 0;
			sheet.Cells[startRowInt + 13, startColumnInt + 1].Value = "Asian And White";
			sheet.Cells[startRowInt + 13, startColumnInt + 1].Format.Font.Size = FONTSIZE;	
			sheet.Cells[startRowInt + 14, startColumnInt + 1].Format.Font.Bold = 0;
			sheet.Cells[startRowInt + 14, startColumnInt + 1].Value = "Black Or African American And White";
			sheet.Cells[startRowInt + 14, startColumnInt + 1].Format.Font.Size = FONTSIZE;	
			sheet.Cells[startRowInt + 15, startColumnInt + 1].Format.Font.Bold = 0;
			sheet.Cells[startRowInt + 15, startColumnInt + 1].Value = "American Indian Or Alaska Native And Black Or African American";
			sheet.Cells[startRowInt + 15, startColumnInt + 1].Format.Font.Size = FONTSIZE;	
			sheet.Cells[startRowInt + 16, startColumnInt + 1].Format.Font.Bold = 0;
			sheet.Cells[startRowInt + 16, startColumnInt + 1].Value = "Balance Reporting More Than One Race";
			sheet.Cells[startRowInt + 16, startColumnInt + 1].Format.Font.Size = FONTSIZE;	

			sheet.Cells[startRowInt + 17, startColumnInt + 1].Format.Font.Bold = 1;
			sheet.Cells[startRowInt + 17, startColumnInt + 1].Value = "Total:";
			sheet.Cells[startRowInt + 17, startColumnInt + 1].Format.Font.Size = FONTSIZE;	
			sheet.Cells[startRowInt + 17, startColumnInt + 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;

			//copy/set the following format just like the previous one
            //if (startRowInt > STARTROW)
            //{
            //    sheet.Cells[startRowInt + 12, startColumnInt + 1].Format = sheet.Cells[startRowInt + 12 - OFFSET, startColumnInt + 1].Format;
            //    sheet.Cells[startRowInt + 13, startColumnInt + 1].Format = sheet.Cells[startRowInt + 13 - OFFSET, startColumnInt + 1].Format;
            //    sheet.Cells[startRowInt + 14, startColumnInt + 1].Format = sheet.Cells[startRowInt + 14 - OFFSET, startColumnInt + 1].Format;
            //    sheet.Cells[startRowInt + 15, startColumnInt + 1].Format = sheet.Cells[startRowInt + 15 - OFFSET, startColumnInt + 1].Format;
            //    sheet.Cells[startRowInt + 16, startColumnInt + 1].Format = sheet.Cells[startRowInt + 16 - OFFSET, startColumnInt + 1].Format;
            //    sheet.Cells[startRowInt + 17, startColumnInt + 1].Format = sheet.Cells[startRowInt + 17 - OFFSET, startColumnInt + 1].Format;
            //}

			//set left/right vertical bar
			for (int i = 0; i < 11; i ++)
			{
				sheet.Cells[startRowInt + 6 + i, 1].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
				sheet.Cells[startRowInt + 6 + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);

				sheet.Cells[startRowInt + 6 + i, 7].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
				sheet.Cells[startRowInt + 6 + i, 7].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
			}

			//set the close underline mark for the section
			for (int k = 1; k <= 7; k ++)
			{
				sheet.Cells[startRowInt + 17, k].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
				sheet.Cells[startRowInt + 17, k].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
			}
			
			sheet.Cells[2, 6].Format.Font.Bold = 0;

			BindData(sheet, ShowTotal);

			totalUsedRowsInt = startRowInt + 18;

            SAPageSetup pageSetup = sheet.PageSetup;
            pageSetup.PrintArea = sheet.Cells.get_Range(1, 1, totalUsedRowsInt, 7);
		    
            return;
		}

		//fill the data in the appropriate position in the sheet
		private void BindData(SAWorksheet sheet, int ShowTotal)
		{
			int TotalNumber1Int = 0, TotalNumber2Int = 0, i = 0; 
			int [,] dataArrayTempInt = new int [10, 2];
			double tp1 = 0;	

			//set section title for total
			if (ShowTotal == 1)
			{
				if (sheet.Name.Length > 4)	//for state
				{
					sheet.Cells [startRowInt + 5, 1].Value = "State Total: (" + NumOfAgencyInt.ToString() + " Project Areas)";
					sheet.Cells [startRowInt + 17, startColumnInt + 1].Value = " State Total:";
				}
				else if (sheet.Name != "U.S.")	//for region
				{
					sheet.Cells [startRowInt + 5, 1].Value = "Region Total: (" + NumOfAgencyInt.ToString() + " Project Areas)";
					sheet.Cells [startRowInt + 17, startColumnInt + 1].Value = " Region Total:";
				}
				else if (sheet.Name == "U.S.")	//for U.S.
				{
					sheet.Cells [startRowInt + 5, 1].Value = "U.S. Total: (" + NumOfAgencyInt.ToString() + " Project Areas)";
					sheet.Cells [startRowInt + 17, startColumnInt + 1].Value = " U.S. Total:";
				}
				sheet.Cells [startRowInt + 5, 1].Format.Font.Size = FONTSIZE;	
				sheet.Cells [startRowInt + 17, startColumnInt + 1].Format.Font.Size = FONTSIZE;	
			}

			//initializing and assigning the data to temporary data array
			for (int row = 0; row < 10; row++)
				for (int col = 0; col < 2; col++)
				{
					dataArrayTempInt[row, col] = 0;

					if (ShowTotal == 0)	//normal agency data
						dataArrayTempInt[row, col] = dataArrayInt[row, col]; 
					else if (ShowTotal == 1)	//total data
						dataArrayTempInt[row, col] = dataArrayTotalInt[row, col];
				}

			//for numbers
			for (i = 0; i < 11; i ++)	//including one divider line
			{
				//passing over the format style
                //if (startRowInt > STARTROW)
                //{
                //    sheet.Cells [startRowInt + 6 + i, 3].Format = sheet.Cells [startRowInt + 6 + i - OFFSET, 3].Format; 
                //    sheet.Cells [startRowInt + 6 + i, 4].Format = sheet.Cells [startRowInt + 6 + i - OFFSET, 4].Format;
                //    sheet.Cells [startRowInt + 6 + i, 6].Format = sheet.Cells [startRowInt + 6 + i - OFFSET, 6].Format;
                //    sheet.Cells [startRowInt + 6 + i, 7].Format = sheet.Cells [startRowInt + 6 + i - OFFSET, 7].Format;
                //}

				sheet.Cells [startRowInt + 6 + i, 3].Format.Font.Size = FONTSIZE;
				sheet.Cells [startRowInt + 6 + i, 4].Format.Font.Size = FONTSIZE;

				sheet.Cells [startRowInt + 6 + i, 6].Format.Font.Size = FONTSIZE;
				sheet.Cells [startRowInt + 6 + i, 7].Format.Font.Size = FONTSIZE;

				//assigning cells with data
				if (i != 5)
				{
					//numbers
					if (i < 5)
					{
						sheet.Cells [startRowInt + 6 + i, 3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter; 
						if (dataArrayTempInt[i, 0] != 0)
							sheet.Cells [startRowInt + 6 + i, 3].Value = dataArrayTempInt[i, 0];

						sheet.Cells [startRowInt + 6 + i, 4].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
						if (dataArrayTempInt[i, 1] != 0)
							sheet.Cells [startRowInt + 6 + i, 4].Value = dataArrayTempInt[i, 1];
					}
					else	//skip the divider line
					{
						sheet.Cells [startRowInt + 6 + i, 3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter; 
						if (dataArrayTempInt[i - 1, 0] != 0)
							sheet.Cells [startRowInt + 6 + i, 3].Value = dataArrayTempInt[i - 1, 0];

						sheet.Cells [startRowInt + 6 + i, 4].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
						if (dataArrayTempInt[i - 1, 1] != 0)
							sheet.Cells [startRowInt + 6 + i, 4].Value = dataArrayTempInt[i - 1, 1];
					}
				}
			}

			//calculating the total numbers in section
			for (int m = 0; m < 10; m++)
			{
				TotalNumber1Int = TotalNumber1Int + dataArrayTempInt[m, 0]; 
				TotalNumber2Int = TotalNumber2Int + dataArrayTempInt[m, 1];
			}

			//assigning total number
			sheet.Cells [startRowInt + 6 + i, 3].Format.Font.Size = FONTSIZE;
			sheet.Cells [startRowInt + 6 + i, 3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			if (TotalNumber1Int != 0)
				sheet.Cells [startRowInt + 6 + i, 3].Value = TotalNumber1Int;

			sheet.Cells [startRowInt + 6 + i, 4].Format.Font.Size = FONTSIZE;
			sheet.Cells [startRowInt + 6 + i, 4].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			if (TotalNumber2Int != 0)
				sheet.Cells [startRowInt + 6 + i, 4].Value = TotalNumber2Int;

			//for percentage
			for (i = 0; i < 11; i ++)	//including one divider line
			{
				if ((i != 5) && (TotalNumber1Int != 0))
				{
					//percentage
                    //sheet.Cells [startRowInt + 6 + i, 6].Format.Number = "9";	//9 and 10 are percentage format
                    //sheet.Cells [startRowInt + 6 + i, 7].Format.Number = "9";

					if (i < 5)
					{
						sheet.Cells [startRowInt + 6 + i, 6].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						if (dataArrayTempInt[i, 0] * 1.0 / TotalNumber1Int > 0.0)
						{
							sheet.Cells [startRowInt + 6 + i, 6].Value = dataArrayTempInt[i, 0] * 100 / TotalNumber1Int;
							tp1 += dataArrayTempInt[i, 0] *100 / TotalNumber1Int;
						}

						sheet.Cells [startRowInt + 6 + i, 7].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						if (dataArrayTempInt[i, 1] * 1.0 / TotalNumber1Int > 0.0)
							sheet.Cells [startRowInt + 6 + i, 7].Value = dataArrayTempInt[i, 1] * 100 / TotalNumber2Int;
					}
					else
					{
						sheet.Cells [startRowInt + 6 + i, 6].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight; 
						sheet.Cells [startRowInt + 6 + i, 6].Value = dataArrayTempInt[i - 1, 0] * 100 / TotalNumber1Int;
						tp1 += dataArrayTempInt[i - 1, 0] *100 / TotalNumber1Int;

						sheet.Cells [startRowInt + 6 + i, 7].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        if(TotalNumber2Int > 0)
						    sheet.Cells [startRowInt + 6 + i, 7].Value = dataArrayTempInt[i - 1, 1] * 100 / TotalNumber2Int;
					}
				}
			}
			
			//Calculating the total percentage
            //sheet.Cells [startRowInt + 6 + i, 6].Format.Number = "9";
			sheet.Cells [startRowInt + 6 + i, 6].Format.Font.Size = FONTSIZE;
			sheet.Cells [startRowInt + 6 + i, 6].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			if (tp1 > 0.0)
				sheet.Cells [startRowInt + 6 + i, 6].Value = tp1;

            //sheet.Cells [startRowInt + 6 + i, 7].Format.Number = "9";
			sheet.Cells [startRowInt + 6 + i, 7].Format.Font.Size = FONTSIZE;
			sheet.Cells [startRowInt + 6 + i, 7].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			if (TotalNumber2Int * 1.0 / TotalNumber1Int > 0.0)
				sheet.Cells [startRowInt + 6 + i, 7].Value = TotalNumber2Int * 100 / TotalNumber2Int;

			return;
		}
	}
}
