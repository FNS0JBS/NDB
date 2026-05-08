using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Xml;
using System.Xml.XPath;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbRASNAPR1 : NdbReport {
		protected int cyMonth,sheetNumber,forCYMonthStart,OnCYMonthEnd;
		string fiscalYear, sheetName; 
		protected bool isFY; //determine whether we choose Quarter or Year in the time Tree. If Year is chosen, isFY=true else isFY=false

		//private string[] regionName = {"Northeast", "Mid-Atlantic", "Southeast", "Midwest","Southwest","Mountain Plains","Western", "Dept. of Defence", "U.S."};
		string errorString = "There is no data for the selected criteria.";
		string con = NdbConfiguration.ConnectionString;

		public NdbRASNAPR1()
		{
		   sheetNumber = 0;	
		}
		public override SAExcelApplication GenerateWorkBook() 
		{
			//string runtime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();
			int locationId;
			string projectId="RA-SNAP";
			xlApp = new SAExcelApplication();
			if (LocationIn.Replace(",","") == "X")
				locationId = -10;
			else
				locationId = Convert.ToInt32(LocationIn.Replace(",",""));

			if (cyMonth.ToString().Substring(4,2) == "10" || cyMonth.ToString().Substring(4,2) == "11" || cyMonth.ToString().Substring(4,2) == "12")
				fiscalYear = (cyMonth+100).ToString().Substring(0,4);
			else
				fiscalYear = cyMonth.ToString().Substring(0,4);
				
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/RASNAPR1.xls",false);
				if(locationId > 0)
				{	
					AddState(xlApp, locationId, cyMonth, projectId);		//single state
					AddTotal(xlApp, Convert.ToInt32(GetRegion(locationId)), cyMonth, projectId);//region total
				}
				else if (locationId == -10) 
				{
					for (int i=-8; i<0; i++)
					{
						AddRegion(xlApp, i, cyMonth, projectId);	//all states in the region
						AddTotal(xlApp, i, cyMonth, projectId);	//region total	
					}
				}
				else if (locationId < 0) 
				{	
					AddRegion(xlApp, locationId, cyMonth, projectId);	//all states in the region
					AddTotal(xlApp, locationId, cyMonth, projectId);	//region total	
				}

				AddTotal(xlApp, 0, cyMonth, projectId);		//US total			
			
			if ((xlApp.Worksheets.Count == 1) && (xlApp.Worksheets[1].Name == "Sheet1"))
			{
				SAWorksheet sheet = xlApp.Worksheets[1];
				sheet.Cells[5,1].Value = errorString;
				if(isFY==true)
				{
					sheet.Cells[3,3].Value = "Fiscal Year " + this.TimeList;
				}
				else 
				{
					sheet.Cells[3,3].Value = "Fiscal Year " + this.TimeList.Substring(0,4) + " " + this.TimeList.Substring(4,2);
				}
				if ((locationId == 0) || (locationId == -10))
					sheet.Cells[2,1].Value = "U.S.";
				else 
					sheet.Cells[2,1].Value = GetLocationName(locationId);
				//sheet.Cells[3,1].Value = projectId;
				sheet.Cells[3,1].Value = ConvertDisplay.SwitchDisplay(projectId.ToString(), 0, "ProgramId");
				sheet.Cells[1,10].Value = "Date: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
				sheet.Cells[2,10].Value = "Time: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
                SetFooter(sheet);
				ClearForm(sheet);
			}			
			return xlApp;
		}
		
		private void AddTotal(SAExcelApplication xl, int locationId, int cyMonth, string projectId)
		{ 
			//to add region/US total
			string regionShortName = "";
			string regionName = "";
			DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetProjectGroup(locationId, cyMonth, projectId));
			DataTable dt = ds.Tables[0];
			int count = dt.Rows.Count;
			if (count>0)
			{
				regionShortName = dt.Rows[0]["RegionShortName"].ToString();
				regionName = dt.Rows[0]["RegionName"].ToString();
				if (projectId == "ALL")
				{
					for (int i=0; i<count; i++)
					{
						AddSheet(locationId.ToString(), regionShortName, regionName, cyMonth, dt.Rows[i]["ProgramId"].ToString(), true, true);
					}
					if (count>1)
						AddSheet(locationId.ToString(), regionShortName, regionName, cyMonth, "ALL", true, true);
				}
				else
					AddSheet(locationId.ToString(), regionShortName, regionName, cyMonth, dt.Rows[0]["ProgramId"].ToString(), true, false);
			}
		}
		
		private void AddRegion(SAExcelApplication xl, int regionId, int cyMonth, string projectId)
		{
			//add all states in a region 
			int stateId;
			string regionName = "";
			SqlDataReader drSL = SqlAccess.ExecuteReader(con, CommandType.Text, GetStateList(regionId.ToString()));
			while (drSL.Read())
			{
				regionName = drSL["StateId"].ToString();
				stateId = Convert.ToInt32(drSL["StateId"]);
				AddState(xl, stateId, cyMonth, projectId);
			}
		}

		private void AddState(SAExcelApplication xl, int stateId, int cyMonth, string projectId) 
		{ 
			string stateName = "";
			string stateShortName = "";
			string agencyId = "";
			int isDemo = 0;
			int isOper = 0;
			int isFSP = 0;
			SqlDataReader drAP = SqlAccess.ExecuteReader(con, CommandType.Text, GetAgencyProject(stateId, cyMonth, projectId));
			while (drAP.Read()) 
			{

				agencyId = drAP["AgencyId"].ToString();
				string displayAgencyId = agencyId.Substring(0,2)+"-"+agencyId.Substring(2,3)+"-"+agencyId.Substring(5,2);
				stateName = drAP["StateName"].ToString();
				stateShortName = drAP["StateShortName"].ToString();
				projectId = drAP["ProgramId"].ToString();
				//				if (projectId == "FSP.FSPO1.FS"){
				if (projectId == "SNAP-OP")
				{
					isFSP++;
				}
				else if (projectId.Substring(projectId.Length-1,1) == "D")
				{
					isDemo++;
				}
				else 
				{
					isOper++;
				}
				//TX has two state agencies that submit 269fs FSPO1
				if (drAP.GetInt32(5) > 1)    
					AddSheet(agencyId, drAP["AgencyId"].ToString(), drAP["AgencyName"].ToString()+" "+displayAgencyId, cyMonth, projectId, false, false);
				else 
				{
					stateName = drAP["StateName"].ToString()+" "+displayAgencyId;
					AddSheet(agencyId, stateShortName, stateName, cyMonth, projectId, false, false);
				}
			}
			drAP.Close();
			if (isFSP > 1) 
			{
				//projectId = "FSP.FSPO1.FS";
				projectId = "SNAP-OP";
				AddSheet(stateId.ToString(), stateShortName, stateName, cyMonth, projectId, true, true);
			}
			if (isDemo > 1) 
			{
				projectId = "Demo";
				AddSheet(stateId.ToString(), stateShortName, stateName, cyMonth, projectId, true, true);
			}
			if (isOper > 1) 
			{
				//projectId = "Operational";
				//AddSheet(stateId.ToString(), stateShortName, stateName, cyMonth, projectId, true, true);
			}
			if (isFSP + isDemo + isOper > 1)
			{
				projectId = "RA-SNAP";
				AddSheet(stateId.ToString(), stateShortName, stateName, cyMonth, projectId, true, true);
			}
	
		}

		private void AddSheet(string locationId, string locationShortName, string locationName, int cyMonth, string programId, bool isSum, bool isGroup)
		{
			int dynamicRow;
			SAWorksheet sheet = createOneSheet();
			if ((sheetNumber == 1) && (cyMonth <= 200209)) 
			{	//put correct column header for different version
				FormatColumnHeader(sheet, cyMonth);
			}
			if (programId.Length == 12)
				sheetName = locationShortName + "(" + programId.Substring(4,8) + ")";
			else
				sheetName = locationShortName + "(" + programId + ")";
			//	sheet.Name = sheetName;
			sheet.Name = ConvertDisplay.SwitchDisplay(sheetName, 0, "ProgramId").Replace(".", "-");

			if (Convert.ToInt32(locationId) > 0)
			{
				sheet.Cells[2,1].Value = GetParentName(locationId);
				sheet.Cells[3,1].Value = locationName.ToString();
				dynamicRow = 2;
			}
			else 
			{
				sheet.Cells[2,1].Value = locationName.ToString();
				dynamicRow = 1;
			}
			sheet.Cells[3,3].Value = "Fiscal Year " + fiscalYear.ToString();

			if (!isGroup)
				if (programId.Length == 12)					
					sheet.Cells[2+dynamicRow,1].Value = programId.Replace(".", "-");
				else					
					sheet.Cells[2+dynamicRow,1].Value = programId.Replace(",", "-");
			else
			{
				if (programId == "FSP.FSPO1.FS")					
					sheet.Cells[2+dynamicRow,1].Value = "SNAP-OP";
				else if (programId == "Demo")
					sheet.Cells[2+dynamicRow,1].Value = "Demonstration Project";
				else if (programId == "Operational")
					sheet.Cells[2+dynamicRow,1].Value = "Operational Project";
				else 
					sheet.Cells[2+dynamicRow,1].Value = "Grand Total";
			}

			sheet.Cells[1,10].Value = "Date: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,10].Value = "Time: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();

			DataSet dsD2;
			DataTable dtD2;
			if (!isSum){
				//If we choose specific quarter in the time tree,we will call GetSubmissionHeader function
				//elseif we choose Fiscal Year in the time tree, we will call GetSubmissionHeaderFY function 
				if(isFY==true)
				{
					dsD2 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetSubmissionHeaderFY(locationId, cyMonth, programId));
				}
				else 
				{
					dsD2 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetSubmissionHeader(locationId, cyMonth, programId));
				}
				dtD2 = dsD2.Tables[0];
				if (dtD2.Rows.Count > 0)
				{
					//sheet.Cells[5,1].Value = "Letter of Credit Number: " + dtD2.Rows[0]["LOC"].ToString();
					if (dtD2.Rows[0]["SubmissionTypeId"].ToString() == "CLOSE")
						sheet.Cells[5,2].Value = "Final Report: YES";
					else
						sheet.Cells[5,2].Value = "Final Report: NO";
					sheet.Cells[5,7].Value = "Date Received: " + dtD2.Rows[0]["ProcessDate"].ToString();
				}
			}
			sheet.Cells[5,9].Value = "Report Period Through: " + TimeList;

			//if we choose specific quarter in the time tree, we will call GetSubmissionData function 
			//else if we choose Fiscal Year in the time tree, we will call GetSubmissionDataFY function 
			if(isFY==true)
			{
               populateData(sheet, GetSubmissionDataFY(locationId, cyMonth, programId), cyMonth);
			}
			else 
			{
				populateData(sheet, GetSubmissionData(locationId, cyMonth, programId), cyMonth);
			}
			if (cyMonth <= 199309)
				sheet.PageSetup.PrintArea = sheet.Cells.get_Rows(1,68);
		}
		private void FormatColumnHeader(SAWorksheet sheet, int cyMonth)
		{
			if (cyMonth > 199309)	
			{
				sheet.Cells[54,9].Value = "";
				sheet.Cells[55,9].Value = "";
			}
			else 
			{
				for (int i = 54; i <= 55; i++)
				{
					for (int j = 2; j < 12; j++)
					{
						sheet.Cells[i,j].ClearContents();
					}
				}
				if (cyMonth >199109) 
				{
					if (cyMonth > 199209)
					{
						sheet.Cells[54,4].Value = "ENHANCED";
						sheet.Cells[55,4].Value = "FUND-QC";
					}
					sheet.Cells[8,6].Value = "FUNDING";
					sheet.Cells[9,6].Value = "FRAUD CNTL.";
					sheet.Cells[8,7].Value = "63% ADP"; 
					sheet.Cells[9,7].Value = "DEV. COST";
					sheet.Cells[8,8].Value = "ADP OPER.";
					sheet.Cells[9,8].Value = "COST";
					sheet.Cells[31,7].Value = "SAVE";
					sheet.Cells[32,7].Value = "";
					sheet.Cells[31,8].Value = "75% ADP";				
					sheet.Cells[32,8].Value = "DEV. COST";
					sheet.Cells[31,9].Value = "50% ADP";
					sheet.Cells[32,9].Value = "DEV. COST";
					sheet.Cells[31,10].Value = "OUTREACH";
					sheet.Cells[32,10].Value = "";
					sheet.Cells[31,11].Value = "UNSPECIFIED";
					sheet.Cells[32,11].Value = "OTHER";
					sheet.Cells[54,2].Value = "CONTROL";
					sheet.Cells[55,2].Value = "TOTAL";
					sheet.Cells[54,3].Value = "BENEFIT";
					sheet.Cells[55,3].Value = "DATA";
				}
				else 
				{
					if (cyMonth > 198909)
						sheet.Cells[32,5].Value = "TRANS. & OTHER";
					else
						sheet.Cells[32,5].Value = "PART REIMB.";
					sheet.Cells[8,6].Value = "FUNDING";
					sheet.Cells[9,6].Value = "FRAUD CNTL.";
					sheet.Cells[8,7].Value = "ADP DEV.";
					sheet.Cells[9,7].Value = "COSTS";
					sheet.Cells[8,8].Value = "FAIR";
					sheet.Cells[9,8].Value = "HEARINGS";
					sheet.Cells[8,9].Value = "OTHER";	
					sheet.Cells[9,9].Value = "ACTIVITIES";
					sheet.Cells[8,10].Value = "ADP OPER.";
					sheet.Cells[9,10].Value = "COSTS";
					sheet.Cells[31,5].Value = "E&T";	
					sheet.Cells[31,7].Value = "SAVE";
					sheet.Cells[32,7].Value = "";
					sheet.Cells[31,8].Value = "RES/DEMO";
					sheet.Cells[32,8].Value = "EVAL PR";
					sheet.Cells[31,9].Value = "ST/LOCAL";	
					sheet.Cells[32,9].Value = "DEMO PR";
					sheet.Cells[31,10].Value = "ADP DEV";	
					sheet.Cells[32,10].Value = "& MAINT.";
					sheet.Cells[31,11].Value = "UNSPECIFIED";
					sheet.Cells[32,11].Value = "OTHER";
					sheet.Cells[54,2].Value = "CONTROL";	
					sheet.Cells[55,2].Value = "TOTAL";
					sheet.Cells[54,3].Value = "BENEFIT";
					sheet.Cells[55,3].Value = "DATA";
				}
				for (int i = 70; i < 92; i++)
				{
					for (int j = 1; j < 12; j++)
					{
						sheet.Cells[i,j].ClearContents();
						sheet.Cells[i,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpAll,SABorderLineStyle.sadgNone);
					}
				}
			}
		}
			
		private DataSet GetSubmissionData(string locationId, int cyMonth, string programId)
		{
			StringBuilder sql = new StringBuilder(@"
				SELECT SD.FormCellId, 
					CASE FC.RowNumber WHEN '10a' THEN 1 WHEN '10b' THEN 2 WHEN '10c' THEN 3 WHEN '10d' THEN 4 WHEN '10e' THEN 5 
					WHEN '10f' THEN 6 WHEN '10g' THEN 7 WHEN '10h' THEN 8 WHEN '10i' THEN 9 WHEN '10j' THEN 10 
					WHEN '10k' THEN 11 WHEN '10l' THEN 12 WHEN '10m' THEN 13 ELSE 14 END RowNumber, 
					FC.ColumnNumber, 
					CASE WHEN CAST(FC.ColumnNumber AS INT)<11 THEN 0 WHEN CAST(FC.ColumnNumber AS INT)<21 THEN 1
					WHEN CAST(FC.ColumnNumber AS INT)<31 THEN 2 ELSE 3 END PageNumber,
					SUM(SD.CellValue) CellValue
				FROM (SELECT SUB.FormId, SUB.ProgramId, SUB.ForCYMonth, SUB.SubmissionTypeId, SD.FormCellId, SUM(SD.CellValue) CellValue
					FROM TSubmission269FS SUB
					INNER JOIN ($MAXSUBMISSION$) MSUB
						ON SUB.AgencyId = MSUB.AgencyId
							AND SUB.ForCYMonth = MSUB.ForCYMonth
							AND SUB.ProgramId = MSUB.ProgramId
							AND SUB.SubmissionTypeId = MSUB.SubmissionTypeId
							AND SUB.Revision = MSUB.MaxRevision 
					INNER JOIN TSubmissionData269FS SD ON SUB.SubmissionId = SD.SubmissionId
					GROUP BY SUB.FormId, SUB.ProgramId, SUB.ForCYMonth, SUB.SubmissionTypeId, SD.FormCellId) SD
				INNER JOIN TFormcell FC ON SD.FormCellId = FC.FormCellId
				GROUP BY SD.FormCellId, FC.RowNumber, FC.ColumnNumber
				ORDER BY PageNumber, SD.FormCellId, FC.RowNumber, FC.ColumnNumber 
				");
			sql.Replace("$MAXSUBMISSION$", GetMaxSubmission(cyMonth, programId, locationId, false));
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString()); 
		}

		/*
		 * Description: GetSubmissionDataFY
		 * Parameters: 
		 * locationId: US, RegionID or StateID or AgencyID
		 * cyMonth: 
		 * ProgramId:
		 * Results: Get a Dataset for getting submission Data
		 */ 
		private DataSet GetSubmissionDataFY(string locationId, int cyMonth, string programId)
		{
			StringBuilder sql = new StringBuilder(@"
				SELECT SD.FormCellId, 
					CASE FC.RowNumber WHEN '10a' THEN 1 WHEN '10b' THEN 2 WHEN '10c' THEN 3 WHEN '10d' THEN 4 WHEN '10e' THEN 5 
					WHEN '10f' THEN 6 WHEN '10g' THEN 7 WHEN '10h' THEN 8 WHEN '10i' THEN 9 WHEN '10j' THEN 10 
					WHEN '10k' THEN 11 WHEN '10l' THEN 12 WHEN '10m' THEN 13 ELSE 14 END RowNumber, 
					FC.ColumnNumber, 
					CASE WHEN CAST(FC.ColumnNumber AS INT)<11 THEN 0 WHEN CAST(FC.ColumnNumber AS INT)<21 THEN 1
					WHEN CAST(FC.ColumnNumber AS INT)<31 THEN 2 ELSE 3 END PageNumber,
					SUM(SD.CellValue) CellValue
				FROM (SELECT SUB.FormId, SUB.ProgramId, SUB.ForCYMonth, SUB.SubmissionTypeId, SD.FormCellId, SUM(SD.CellValue) CellValue
					FROM TSubmission269FS SUB
					INNER JOIN ($MAXSUBMISSION$) MSUB
						ON SUB.SubmissionId = MSUB.SubmissionId
					INNER JOIN TSubmissionData269FS SD ON SUB.SubmissionId = SD.SubmissionId
					GROUP BY SUB.FormId, SUB.ProgramId, SUB.ForCYMonth, SUB.SubmissionTypeId, SD.FormCellId) SD
				INNER JOIN TFormcell FC ON SD.FormCellId = FC.FormCellId
				GROUP BY SD.FormCellId, FC.RowNumber, FC.ColumnNumber
				ORDER BY PageNumber, SD.FormCellId, FC.RowNumber, FC.ColumnNumber 
				");
			sql.Replace("$MAXSUBMISSION$", GetMaxSubmissionFY(cyMonth, programId, locationId, false));
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString()); 
		}


		private string GetMaxSubmission(int cyMonth, string programId, string locationId, bool isRemark)
		{
			
			StringBuilder sql = new StringBuilder(@"
				SELECT R.RegionId RegionId, R.Name RegionName, S.Name StateName, Sub.AgencyId AgencyId, ForCYMonth, ProgramId, SubmissionTypeId, MAX(Revision) MaxRevision
				FROM TSubmission269FS Sub
				$LOCATIONJOIN$
				WHERE ForCYMonth $CYMONTH$ $LOCATION$ $PROGRAMID$ $SUBMISSIONTYPE$ AND Sub.StatusId = 'P' 
				GROUP BY R.RegionId, R.Name, S.Name, R.RegionId, Sub.AgencyId, ForCYMonth, ProgramId, SubmissionTypeId");
				
			if (TimeList.Length==4 && isRemark)
			{
                sql.Replace("$SUBMISSIONTYPE$", "");
			}
			else if (TimeList.Substring(4,2) == "QF" && !isRemark)
				sql.Replace("$SUBMISSIONTYPE$", " AND SubmissionTypeId = 'CLOSE'");
			else if (TimeList.Substring(4,2) == "Q4")
				sql.Replace("$SUBMISSIONTYPE$", " AND SubmissionTypeId = 'INITIAL'");
			else
				sql.Replace("$SUBMISSIONTYPE$", "");

			if (programId == "ALL")    //replace project
				sql.Replace("$PROGRAMID$", "");
			else if (programId == "Demo")
				sql.Replace("$PROGRAMID$", " AND ProgramId like '_______D____'");
			else if (programId == "Operational")
				sql.Replace("$PROGRAMID$", " AND (ProgramId like '_______O____' AND ProgramId <> 'FSP.FSPO1.FS')");
			else
				sql.Replace("$PROGRAMID$", " AND ProgramId = '" + programId + "'");

			int locationType = Convert.ToInt32(locationId);
			sql.Replace("$LOCATIONJOIN$", @"INNER JOIN TAgency A ON A.AgencyId = SUB.AgencyId       
												INNER JOIN TState S ON S.StateId = A.StateId      
												INNER JOIN TRegion R ON R.RegionId = S.RegionId ");
				
			if (locationType >= 0){
				//sql.Replace("$LOCATIONJOIN$", "");
				if (locationType > 100)				
					sql.Replace("$LOCATION$", "AND Sub.AgencyId = '" + locationId + "'");
				else if (locationType > 0)
					sql.Replace("$LOCATION$", "AND CAST(Substring(Sub.AgencyId,1,2) AS INT) = " + locationId);
				else 
					sql.Replace("$LOCATION$", "");
			}
			else {
				sql.Replace("$LOCATION$", "AND R.RegionId = " + locationId);
			}
			

			if (isRemark && (cyMonth % 100 != 12))
				sql.Replace("$CYMONTH$", " BETWEEN " + Convert.ToString(cyMonth/100-1) + "12 AND " + cyMonth.ToString());
			else 
				sql.Replace("$CYMONTH$", " = " + cyMonth.ToString());
			
			return sql.ToString();
		}

	/*
	 * Get the latest Submission data 
	 * Parameters: 
	 *  cyMonth: 
	 *  programId: 
	 * LocationID: 
	 * isRemark: 
	 */
	private string GetMaxSubmissionFY(int cyMonth, string programId, string locationId, bool isRemark){

		StringBuilder sql = new StringBuilder(@"
            select RI.REGIONID,RI.RegionName, RI.STATEName,  RI.AGENCYID, RI.FORCYMONTH, RI.ProgramID,RI.SUBMISSIONTYPEID, 
            RI.REVISION,RI.SUBMISSIONID, RI.WEIGHT, RI.OnCYMonth FROM 
	         (SELECT TS.AGENCYID, AG.STATEName, AG.NAME, AG.REGIONID, AG.RegionName, TS.SUBMISSIONID, TS.ProgramID,
               (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
                SUBMISSIONTYPEID, REVISION, TS.FORCYMONTH,TS.ONCYMonth FROM TSUBMISSION269FS TS,  
		       (SELECT APFW.AgencyId, S.NAME STATEName, R.Name RegionName, A.NAME, S.REGIONID FROM
		       (Select distinct Agencyid FROM TAgency_Program_FormWhen where  formid='269FS' AND 
                $CM$ between CYMonthStart AND CYMonthEnd $PROGRAMID$) APFW
		        INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId $AGENCY$ 
                INNER JOIN TState S ON A.StateId = S.StateId 
			    Inner Join TRegion R on R.RegionID=S.RegionID $REGION$
		       ) AG WHERE TS.AGENCYID = AG.AGENCYID AND  TS.StatusId = 'P' AND 
                TS.OnCYmonth between $SM$ and $EM$ and TS.FORCYMONTH between $SM$ and $CM$ $PROGRAMID$
		      )RI, 
              (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM 
                      (SELECT   TS.AGENCYID,
		               (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
					    FROM TSUBMISSION269FS TS,  
                       (SELECT APFW.AgencyId FROM (Select Agencyid FROM TAgency_Program_FormWhen where formid='269FS' AND 
                        $CM$ between CYMonthStart AND CYMonthEnd $PROGRAMID$) APFW
					    INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId  $AGENCY$
                        INNER JOIN TState S ON A.StateId = S.StateId 
		                ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.StatusId = 'P' and 
                       TS.OnCYmonth between $SM$ and $EM$ and TS.FORCYMONTH between $SM$ and $CM$ $PROGRAMID$
		      ) MX GROUP BY AGENCYID) MA 
		      WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT ");

		if (programId == "ALL")    //replace project
			sql.Replace("$PROGRAMID$", "  And ProgramId<>'RA-SNAP'");
		else if (programId == "Demo")
			sql.Replace("$PROGRAMID$", " AND (ProgramId like '_______D____' And ProgramId<>'RA-SNAP')");
		else if (programId == "Operational")
			sql.Replace("$PROGRAMID$", " AND (ProgramId like '_______O____' AND ProgramId <> 'FSP.FSPO1.FS' And ProgramId<>'RA-SNAP')");
		else
			sql.Replace("$PROGRAMID$", " AND ProgramId = '" + programId + "'");

		int locationType = Convert.ToInt32(locationId);				
		if (locationType >= 0)
		{
			//sql.Replace("$LOCATIONJOIN$", "");
			if (locationType > 100)	
			{
				sql.Replace("$AGENCY$", "AND APFW.AgencyId = '" + locationId + "'");
				sql.Replace("$REGION$", "");
			}
			else if (locationType > 0)
			{
				sql.Replace("$AGENCY$", "AND CAST(Substring(APFW.AgencyId,1,2) AS INT) = " + locationId);
				sql.Replace("$REGION$", "");
			}
			else 
			{
				sql.Replace("$AGENCY$", "");
				sql.Replace("$REGION$", "");
			}
		}
		else 
		{
			sql.Replace("$AGENCY$", "");
			sql.Replace("$REGION$", "AND R.RegionId = " + locationId);
		}
		sql.Replace("$CM$", cyMonth.ToString());
		sql.Replace("$SM$",forCYMonthStart.ToString());
		sql.Replace("$EM$", OnCYMonthEnd.ToString());

       return sql.ToString();

	}

		private string GetStateList(string regionId){
			StringBuilder sql = new StringBuilder(@"
				SELECT TR.ShortName, TS.StateId FROM TState TS
					INNER JOIN TRegion TR ON TR.RegionID = TS.RegionID
				WHERE TR.RegionId = '$REGIONID$'");
			sql.Replace("$REGIONID$", regionId);
			return sql.ToString(); 
		}

		private string GetRegion(int stateId){
			StringBuilder sql = new StringBuilder(@"
				SELECT RegionId	FROM TState WHERE StateId = $STATEID$");
			sql.Replace("$STATEID$", stateId.ToString());
			return SqlAccess.ExecuteScalar(con, CommandType.Text, sql.ToString()).ToString();
		}

		private string GetProjectGroup(int locationId, int cyMonth, string projectId){
			StringBuilder sql;
			if (locationId == 0)
				sql = new StringBuilder(@"
					SELECT DISTINCT 'U.S.' RegionShortName, 'U.S.' RegionName, $PROJECT$
					FROM TAgency_Program_Formwhen TAPFW
					WHERE TAPFW.FormId = '269fs'
						AND $CYMONTH$ BETWEEN TAPFW.CYMonthStart AND TAPFW.CYMonthEnd 
						$PROJECTID$ $PROJECTLIMIT$
					Order by POrder");
			else { 
				sql = new StringBuilder(@"
					SELECT DISTINCT TR.ShortName RegionShortName, TR.Name RegionName, $PROJECT$
					FROM TAgency_Program_Formwhen TAPFW
					INNER JOIN TAgency TA ON TA.AgencyId = TAPFW.AgencyId
					INNER JOIN TState TS ON TS.StateId = TA.StateId
					INNER JOIN TRegion TR ON TR.RegionId = TS.RegionId
					WHERE TS.RegionId = $LOCATIONID$ 
						AND TAPFW.FormId = '269fs' 
						AND $CYMONTH$ BETWEEN TAPFW.CYMonthStart AND TAPFW.CYMonthEnd 
						$PROJECTID$ $PROJECTLIMIT$
					Order by POrder");
				sql.Replace("$LOCATIONID$", locationId.ToString());
			}
			//there is no EBTO1 submission after 199309
			sql.Replace("$CYMONTH$", cyMonth.ToString());
			if (cyMonth > 199309)
				sql.Replace("$PROJECTLIMIT$", "AND TAPFW.ProgramId <> 'FSP.EBTO1.EB'");
			else
				sql.Replace("$PROJECTLIMIT$", "");
			if (projectId == "ALL")
			{
				sql.Replace("$PROJECTID$", "");
				sql.Replace("$PROJECT$", "CASE TAPFW.ProgramId WHEN 'FSP.FSPO1.FS' THEN 'FSP.FSPO1.FS' WHEN 'FSP.EBTO1.EB' THEN 'Operational' WHEN 'FSP.SSIO1.CA' THEN 'Operational' ELSE 'Demo' END ProgramId, CASE TAPFW.ProgramId WHEN 'FSP.FSPO1.FS' THEN 1 WHEN 'FSP.EBTO1.EB' THEN 3 WHEN 'FSP.SSIO1.CA' THEN 3 ELSE 2 END POrder");
			}
			else 
			{
				sql.Replace("$PROJECTID$", "AND TAPFW.ProgramId = '" + projectId + "'");
				sql.Replace("$PROJECT$", "TAPFW.ProgramId ProgramId, 1 POrder");
			}
		
			return sql.ToString();
		}

		private string GetAgencyProject(int locationId, int cyMonth, string projectId)
		{
			//TN has two agencies in FSP program
			StringBuilder sql = new StringBuilder(@"
				SELECT DISTINCT TA.AgencyId AgencyId, TA.Name AgencyName, TS.ShortName StateShortName, TS.Name StateName, TAPFW.ProgramId ProgramId, TSP.Count  
					FROM TAgency_Program_Formwhen TAPFW
					INNER JOIN TAgency TA ON TA.AgencyId = TAPFW.AgencyId
					INNER JOIN TState TS ON TS.StateId = TA.StateId
					INNER JOIN (SELECT DISTINCT CAST(SUBSTRING(AgencyId,1,2) AS INT) StateId, ProgramId, COUNT(*) Count
							FROM TAgency_Program_Formwhen
							WHERE FormId = '269fs' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd
							GROUP BY CAST(SUBSTRING(AgencyId,1,2) AS INT), ProgramId) TSP 
						ON TSP.StateId = TS.StateId AND TSP.ProgramId = TAPFW.ProgramId
					WHERE TS.StateId = $LOCATIONID$ 
						AND TAPFW.FormId = '269fs' 
						AND $CYMONTH$ BETWEEN TAPFW.CYMonthStart AND TAPFW.CYMonthEnd
						$PROGRAMID$ $PROJECTLIMIT$
				");
			sql.Replace("$LOCATIONID$", locationId.ToString());
			sql.Replace("$CYMONTH$", cyMonth.ToString());
			if (projectId == "ALL")
				sql.Replace("$PROGRAMID$", "");
			else
				sql.Replace("$PROGRAMID$", "AND TAPFW.ProgramId = '" + projectId + "'");
			if (cyMonth > 199309)
				sql.Replace("$PROJECTLIMIT$", "AND TAPFW.ProgramId <> 'FSP.EBTO1.EB'");
			else
				sql.Replace("$PROJECTLIMIT$", "");
			return sql.ToString();
		}

		private string GetSubmissionHeader(string locationId, int cyMonth, string programId)
		{			
			StringBuilder sql = new StringBuilder(@"
				SELECT S.AgencyId AgencyId, S.ForCYMonth ForCYMonth, S.SubmissionTypeId SubmissionTypeId, S.Revision Revision, CONVERT(VARCHAR, S.StampDate, 101) ProcessDate 
				FROM TSubmission269FS S
				WHERE S.AgencyId = '$LOCATIONID$' 
					AND S.ForCYMonth = '$CYMONTH$' 
					AND S.ProgramId = '$PROGRAMID$'
					AND S.SubmissionTypeId = $SUBMISSIONTYPE$
					AND S.StatusId = 'P'
				ORDER BY SubmissionTypeId ASC, Revision DESC");

			sql.Replace("$LOCATIONID$", locationId);
			sql.Replace("$CYMONTH$", cyMonth.ToString());
			sql.Replace("$PROGRAMID$", programId);
			if (this.TimeList.Substring(5,1) == "F")
				sql.Replace("$SUBMISSIONTYPE$", "'CLOSE'");
			else 
				sql.Replace("$SUBMISSIONTYPE$", "'INITIAL'");
			return sql.ToString();
		}


		/*
		 * Description: GetSubmissionHeaderFY will get the Header information for the latest submission Data
		 * Parameters:
		 * LocationId:
		 * cyMonth:
		 * programId:
		 * Results: Return the script to get the submission Header 
		 * 
		 */
		private string GetSubmissionHeaderFY(string locationId, int cyMonth, string programId)
		{
			StringBuilder sql = new StringBuilder(@" 
             SELECT S.AgencyId AgencyId, S.ForCYMonth ForCYMonth, S.SubmissionTypeId SubmissionTypeId, S.Revision Revision, CONVERT(VARCHAR, S.StampDate, 101) ProcessDate 
             FROM TSubmission269FS S
             Inner Join 
             ( select RI.REGIONID,RI.RegionName, RI.STATEName,  RI.AGENCYID, RI.FORCYMONTH, RI.ProgramID,RI.SUBMISSIONTYPEID, RI.REVISION,RI.SUBMISSIONID, RI.WEIGHT, RI.OnCYMonth FROM 
			   (SELECT TS.AGENCYID, AG.STATEName, AG.NAME, AG.REGIONID, AG.RegionName, TS.SUBMISSIONID, TS.ProgramID,
			     (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION,
			      TS.FORCYMONTH,TS.ONCYMonth FROM TSUBMISSION269FS TS,  
			    (SELECT APFW.AgencyId, S.NAME STATEName, R.Name RegionName, A.NAME, S.REGIONID FROM
			      (Select Agencyid 
                   FROM TAgency_Program_FormWhen 
                   where Programid = '$PROGRAMID$' and formid='269FS' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			       INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId and APFW.AgencyID='$LOCATIONID$'
			       INNER JOIN TState S ON A.StateId = S.StateId 
                    Inner Join TRegion R on R.RegionID=S.RegionID
			     ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='$PROGRAMID$' And TS.StatusId = 'P' AND 
                   TS.OnCYmonth between $SM$ and $CM$ and TS.FORCYMONTH between $SM$ and $EM$ 
			     )RI, 
                (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			       (SELECT   TS.AGENCYID,
			         (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			         FROM TSUBMISSION269FS TS,  (SELECT APFW.AgencyId FROM
			         (Select Agencyid FROM TAgency_Program_FormWhen where Programid = '$PROGRAMID$' and formid='269FS' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			          INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId and APFW.AgencyID='$LOCATIONID$'
			          INNER JOIN TState S ON A.StateId = S.StateId 
			       ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = '$PROGRAMID$' And TS.StatusId = 'P' and 
                     TS.OnCYmonth between $SM$ and $CM$ and TS.FORCYMONTH between $SM$ and $EM$
		     	) MX GROUP BY AGENCYID) MA 
			    WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
               )	SU
              on S.SubmissionID=Su.SubmissionID");
			sql.Replace("$LOCATIONID$", locationId);			
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$",forCYMonthStart.ToString());
			sql.Replace("$EM$", OnCYMonthEnd.ToString());
			sql.Replace("$PROGRAMID$", programId);
            return sql.ToString();

		}
		private DataSet GetRemark(int locationId, int cyMonth, string programId){

			StringBuilder sql = new StringBuilder(@"
				SELECT S.RegionName RegionName, S.StateName StateName,
					substring(S.AgencyId,1,2)+'-'+substring(S.AgencyId,3,3)+'-'+substring(S.AgencyId,6,2) AgencyId, 
 					SUBSTRING(S.ProgramId,5,5) ProgramId, 
					ForQuarter = CASE WHEN RTRIM(S.SubmissionTypeId)='INITIAL' AND S.ForCYMonth %10  = 2 Then '1'
						WHEN RTRIM(S.SubmissionTypeId)='INITIAL' AND S.ForCYMonth %10  = 3 Then '2'
						WHEN RTRIM(S.SubmissionTypeId)='INITIAL' AND S.ForCYMonth %10  = 6 Then '3'
						WHEN RTRIM(S.SubmissionTypeId)='INITIAL' AND S.ForCYMonth %10  = 9 Then '4'
						WHEN RTRIM(S.SubmissionTypeId)='CLOSE'   AND S.ForCYMonth %10  = 9 Then 'F'
						ELSE 'REQUIRE TEST' END, 
					S.MaxRevision Revision, 
					LTRIM(RTRIM(REPLACE(S.Note, '~', ' '))) Remark       
				FROM (SELECT S1.RegionId, S1.RegionName, S1.StateName, S1.Agencyid, S1.ProgramId, S1.ForCYMonth, S1.SubmissionTypeId, S1.MaxRevision, S2.Note
					FROM ($MAXSUBMISSION$) S1
					INNER JOIN TSubmission269FS S2 ON S1.Agencyid=S2.Agencyid AND S1.ProgramId=S2.ProgramId AND S1.ForCYMonth=S2.ForCYMonth AND S1.SubmissionTypeId=S2.SubmissionTypeId AND S1.MaxRevision=S2.Revision
				) S      
				ORDER BY S.RegionId, S.AgencyId, S.ProgramId, ForQuarter				
				");
			sql.Replace("$MAXSUBMISSION$", GetMaxSubmission(cyMonth, programId, locationId.ToString(), true));
			DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString());
			if (ds.Tables[0].Rows.Count == 0){
				if (locationId > 0)
					ds = SqlAccess.ExecuteDataset(con, CommandType.Text, "SELECT Name StateName FROM TState WHERE StateId = '"+locationId+"'");
				else 
					ds = SqlAccess.ExecuteDataset(con, CommandType.Text, "SELECT Name RegionName FROM TRegion WHERE RegionId = '"+locationId+"'");
			}
			return ds;
		}

		

		private SAWorksheet createOneSheet() 
		{
			
			if (sheetNumber > 0 )
				xlApp.Worksheets[sheetNumber].Copy(); 
			sheetNumber++;
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;
            for (int i = 0; i < 4; i++)
            {
                for (int row = 10; row < 23; row++)
                {
                    for (int col = 2; col < 12; col++)
                    {
                        sheet.Cells[23 * i + row, col].ClearContents();
                    }
                }
            }
            for (int i = 1; i < 5; i++)
            {
                for (int col = 2; col < 12; col++)
                {
                    sheet.Cells[23 * i, col].ClearContents();
                }
            }
            sheet.Cells[2, 1].ClearContents();
            sheet.Cells[3, 1].ClearContents();
            sheet.Cells[4, 1].ClearContents();
            sheet.Cells[5, 1].ClearContents();
            sheet.Cells[5, 2].ClearContents();
            sheet.Cells[5, 7].ClearContents();
            //SetFooter(sheet);
			return sheet; 
		}
	
		private void populateData(SAWorksheet sheet, DataSet ds1, int cyMonth) 
		{	
			DataTable table1 = 	ds1.Tables[0]; 
			int nRowCount = table1.Rows.Count;
			int row = 0;
			int col = 0;
			int page = 0;
			//FormCellId   RowNumber   ColumnNumber PageNumber  CellValue
			if (nRowCount == 0)
			{
				sheet.Cells[5,1].Value = "There is no data for this page.";
				//ClearForm(sheet);    //can not clear sheet because this sheet will be used to create next sheet.
			}
			else
			{
				for (int i=0; i<nRowCount; i++)
				{
					page = Convert.ToInt32(table1.Rows[i]["PageNumber"].ToString());
					row = Convert.ToInt32(table1.Rows[i]["RowNumber"].ToString()) + page*23;
					col = Convert.ToInt32(table1.Rows[i]["ColumnNumber"].ToString())-page*10;
					sheet.Cells[row+9,col+1].Value = Convert.ToDecimal(table1.Rows[i]["CellValue"].ToString());
				}
			}
			for (int i=1; i<5; i++)
			{
				for (int c=2; c<12; c++)
				{
					sheet.Cells[23*i,c].ClearContents();
				}
			}
		} 		

		private void mergeCells(SAWorksheet sheet, int numrows, int rowStart)
		{

			for (int col = 1; col < 3; col++)
			{
				string tmp= "";
				int count = 0;
				for ( int row=rowStart; row<=rowStart+numrows; row++) 
				{
					string testStr = (sheet.Cells[row,col].Value != null) ? sheet.Cells[row,col].Value.ToString() : "";
					if(testStr.Equals(tmp))
						count = count+1;
					else 
					{
						if ( count > 0) 
						{
							sheet.Cells.MergeCells(row-count,col,count,1);
							if (count==1)
								sheet.Cells.set_RowHeight(row-count,24.0);
						}
						tmp=testStr;
						count = 1;
					}
				}
			}

			for(int row=rowStart; row<rowStart+numrows; row++)
			{
				sheet.Cells.MergeCells(row,5,1,2);				
				for (int col=1; col<7; col++)
				{
					sheet.Cells[row,col].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);                //12632256: gray 25%
					
					if (row == rowStart+numrows -1)
						sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgMedium);
					else 
						sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);

					if (col < 5)
						sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin);
				}
			}			
		}

		private void ClearForm(SAWorksheet sheet)
		{
			for (int rowc=6; rowc<100; rowc++)
			{
				for (int colc=1; colc<12; colc++)
				{
					sheet.Cells[rowc,colc].ClearContents();
					sheet.Cells[rowc,colc].Format.set_BorderLineStyle(SACellBorderIndex.sabpAll,SABorderLineStyle.sadgNone);
				}
			}
		}

		protected string GetLocationName(int locationId)
		{
			StringBuilder sql = new StringBuilder(@"
				SELECT Name FROM TRegion WHERE RegionId = $LOCATIONID$
				UNION
				SELECT Name FROM TState WHERE StateId = $LOCATIONID$
			");
			sql.Replace("$LOCATIONID$", locationId.ToString());
			return SqlAccess.ExecuteScalar(con, CommandType.Text, sql.ToString()).ToString();
		}

		protected string GetParentName(string locationId)
		{
			StringBuilder sql;
			if (locationId.Length > 2)
				sql = new StringBuilder(@"SELECT R.Name FROM TRegion R 
					INNER JOIN TState S ON R.RegionId = S.RegionId
					INNER JOIN TAgency A ON A.StateId = S.StateId
					WHERE A.AgencyId = '$LOCATIONID$'
				");
			else
				sql = new StringBuilder(@"SELECT R.Name FROM TRegion R 
					INNER JOIN TState S ON R.RegionId = S.RegionId
					WHERE S.StateId = $LOCATIONID$
				");
			sql.Replace("$LOCATIONID$", locationId.ToString());
			return SqlAccess.ExecuteScalar(con, CommandType.Text, sql.ToString()).ToString().Replace(" Region", "");
		}
		
			
		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();


			//In here we will determine whether we choose Quarter or Year in the time Tree 
			//We choose Year in the time tree

			if (timeIn[0].Length==4) 
			{
				cyMonth=Convert.ToInt32(timeIn[0].ToString())*100+9;
				forCYMonthStart=(Convert.ToInt32(timeIn[0].ToString())-1)*100+10; 
				OnCYMonthEnd=cyMonth; 
				isFY=true; 
			}
			//We choose Quarter in the time Tree 
			else 
			{
				int year = Convert.ToInt32(timeIn[0].Substring(0,4));
				isFY=false;
                forCYMonthStart=(year-1)*100+10; // for future use if the grant is multiple year grant
				switch (timeIn[0].Substring(4,2))
				{
					case "Q1":
						cyMonth = (year-1)*100+12;
						OnCYMonthEnd=cyMonth; // for future use if the grant is multiple year grant
						break;
					case "Q2":
						cyMonth = year*100+3;
						OnCYMonthEnd=cyMonth; //for future use if the grant is multiple year grant
						break;
					case "Q3":
						cyMonth = year*100+6;
						OnCYMonthEnd=cyMonth; //for future use if the grant is multiple year grant
						break;
					case "Q4":
						cyMonth = year*100+9;
						OnCYMonthEnd=cyMonth; //for future use if the grant is multiple year grant
						break;
					default:
						cyMonth = year*100+9;
						OnCYMonthEnd=cyMonth; //for future use if the grant is multiple year grant
						break;
				}
			}
		}

		protected override void GetLocationList() 
		{
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}

		public void SetFooter(SAWorksheet sheet) 
		{
			sheet.PageSetup.LeftFooter = "&6Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
			sheet.PageSetup.CenterFooter = "&6Page &P of &N";
			sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Release.";
		}
		
	}
}

