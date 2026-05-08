/*
 * SNAPR1A
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAPR1A.cs 2     6/05/13 3:58p Jshi $
 */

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

	public class NdbSNAPR1A : NdbReport {
		protected int cyMonth,sheetNumber,forCYMonthStart,OnCYMonthEnd;
		string fiscalYear, sheetName; 
		protected bool isFY; //determine whether we choose Quarter or Year in the time Tree. If Year is chosen, isFY=true else isFY=false

		//private string[] regionName = {"Northeast", "Mid-Atlantic", "Southeast", "Midwest","Southwest","Mountain Plains","Western", "Dept. of Defence", "U.S."};
		string errorString = "There is no data for the selected criteria.";
		string con = NdbConfiguration.ConnectionString;

        public NdbSNAPR1A()
        {
			sheetNumber = 0;
		}

		public override SAExcelApplication GenerateWorkBook() {
			//string runtime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();
			int locationId;
			string projectId;
			xlApp = new SAExcelApplication();
			if (LocationIn.Replace(",","") == "X")
				locationId = -10;
			else
				locationId = Convert.ToInt32(LocationIn.Replace(",",""));
			projectId = ProjectIn.Replace(",","");

			if (cyMonth.ToString().Substring(4,2) == "10" || cyMonth.ToString().Substring(4,2) == "11" || cyMonth.ToString().Substring(4,2) == "12")
				fiscalYear = (cyMonth+100).ToString().Substring(0,4);
			else
				fiscalYear = cyMonth.ToString().Substring(0,4);
			
			//If "Remark only" Checkbox is check 
			//We check Remark values for every quarter during or before the quarter we choose in the same Fiscal Year 
            //However, we don't check the value for the submission
			//Noted that in this situition, we don't call Get GetMaxSubmissionFY function. 
			//We still follow the old workflow to handle it
			if (this.Remark.ToString() == "on"){          //value will be null if not checked
				if (LocationIn.Replace(",","") == "X")
					locationId = 0;
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR1ARemark.xlsx",false);
				InsertRemarks(xlApp, GetRemark(locationId, cyMonth, projectId), locationId, projectId);
				
				//InsertRemarks(xlApp, locationId, Convert.ToInt32(fiscalYear));
			
			}
			//If "Remark only" is uncheck
			//If we choose the specific quarter in the time tree, we only get the latest submission data for the specific quarter
			//If the specific quarter there is no submission data, we won't show the latest submission data before the specific quarter. 
			//If we choose the Fiscal year in the time tree, we will show the latest submission data fot the fiscal year. 
		    // In this point, we need to add addition workflow to handle the issue.
			else {

                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR1A.xlsx", false);
				if(locationId > 0){	
					AddState(xlApp, locationId, cyMonth, projectId);		//single state
					AddTotal(xlApp, Convert.ToInt32(GetRegion(locationId)), cyMonth, projectId);//region total
				}
				else if (locationId == -10) {
					for (int i=-8; i<0; i++){
						AddRegion(xlApp, i, cyMonth, projectId);	//all states in this region
						AddTotal(xlApp, i, cyMonth, projectId);	//region total	
					}
				}
				else if (locationId < 0) {	
					AddRegion(xlApp, locationId, cyMonth, projectId);	//all states in a single region
					AddTotal(xlApp, locationId, cyMonth, projectId);	//region total	
				}

				AddTotal(xlApp, 0, cyMonth, projectId);		//US total			
			}
			if ((xlApp.Worksheets.Count == 1) && (xlApp.Worksheets[1].Name == "Sheet1")){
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
				sheet.Cells[3,1].Value = ConvertDisplay.SwitchDisplay(projectId.ToString(), 0, "ProgramId");
				sheet.Cells[1,10].Value = "Date: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
				sheet.Cells[2,10].Value = "Time: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
                //ClearForm(sheet);
			}
            else
                {
                    SAWorksheet sheet = xlApp.Worksheets[1];
                    sheet.Cells[1, 10].Value = "Date: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
                    sheet.Cells[2, 10].Value = "Time: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
                }
            
            return xlApp;
		}
		
		private void AddTotal(SAExcelApplication xl, int locationId, int cyMonth, string projectId){ 
			//to add region/US total
			string regionShortName = "";
			string regionName = "";
			DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetProjectGroup(locationId, cyMonth, projectId));
			DataTable dt = ds.Tables[0];
			int count = dt.Rows.Count;
			if (count>0){
				regionShortName = dt.Rows[0]["RegionShortName"].ToString();
				regionName = dt.Rows[0]["RegionName"].ToString();
				if (projectId == "ALL"){
					for (int i=0; i<count; i++){
						AddSheet(locationId.ToString(), regionShortName, regionName, cyMonth, dt.Rows[i]["ProgramId"].ToString(), true, true);
					}
					if (count>1)
						AddSheet(locationId.ToString(), regionShortName, regionName, cyMonth, "ALL", true, true);
				}
				else
					AddSheet(locationId.ToString(), regionShortName, regionName, cyMonth, dt.Rows[0]["ProgramId"].ToString(), true, false);
			}
		}
		
		private void AddRegion(SAExcelApplication xl, int regionId, int cyMonth, string projectId){
			//add all states in a region 
			int stateId;
			string regionName = "";
			SqlDataReader drSL = SqlAccess.ExecuteReader(con, CommandType.Text, GetStateList(regionId.ToString()));
			while (drSL.Read()){
				regionName = drSL["StateId"].ToString();
				stateId = Convert.ToInt32(drSL["StateId"]);
				AddState(xl, stateId, cyMonth, projectId);
			}
			drSL.Close();
		}

		private void AddState(SAExcelApplication xl, int stateId, int cyMonth, string projectId) { 
			string stateName = "";
			string stateShortName = "";
			string agencyId = "";
			int isOper = 0;
			int isFSP = 0;
			SqlDataReader drAP = SqlAccess.ExecuteReader(con, CommandType.Text, GetAgencyProject(stateId, cyMonth, projectId));
			while (drAP.Read()) {

				agencyId = drAP["AgencyId"].ToString();
				string displayAgencyId = agencyId.Substring(0,2)+"-"+agencyId.Substring(2,3)+"-"+agencyId.Substring(5,2);
				stateName = drAP["StateName"].ToString();
				stateShortName = drAP["StateShortName"].ToString();
				projectId = drAP["ProgramId"].ToString();
				if (projectId == "SNAP-OP"){
					isFSP++;
				}
				else {
					isOper++;
				}
				if (drAP.GetInt32(5) > 1)    
					AddSheet(agencyId, drAP["AgencyId"].ToString(), drAP["AgencyName"].ToString()+" "+displayAgencyId, cyMonth, projectId, false, false);
				else 
				{
					stateName = drAP["StateName"].ToString()+" "+displayAgencyId;
					AddSheet(agencyId, stateShortName, stateName, cyMonth, projectId, false, false);
				}
			}
			drAP.Close();
			if (isFSP > 1) {
				projectId = "SNAP-OP";
				AddSheet(stateId.ToString(), stateShortName, stateName, cyMonth, projectId, true, true);
			}
            //CR 2635
            //if (isOper > 1)
            //{
            //    projectId = "Operational";
            //    AddSheet(stateId.ToString(), stateShortName, stateName, cyMonth, projectId, true, true);
            //}
            if (isFSP + isOper > 1){
				projectId = "ALL";
				AddSheet(stateId.ToString(), stateShortName, stateName, cyMonth, projectId, true, true);
			}
	
		}

		private void AddSheet(string locationId, string locationShortName, string locationName, int cyMonth, string programId, bool isSum, bool isGroup){
			int dynamicRow;
			SAWorksheet sheet = createOneSheet();
			if (programId.Length == 12)
				sheetName = locationShortName + "(" + programId.Substring(4,8) + ")";
			else
				sheetName = locationShortName + "(" + programId + ")";
//			sheet.Name = sheetName;
			sheet.Name = ConvertDisplay.SwitchDisplay(sheetName, 0, "ProgramId").Replace(".", "-");

			if (Convert.ToInt32(locationId) > 0){
				sheet.Cells[2,1].Value = GetParentName(locationId);
				sheet.Cells[3,1].Value = locationName.ToString();
				dynamicRow = 2;
			}
			else {

				sheet.Cells[2,1].Value = locationName.ToString();
				dynamicRow = 1;
			}
			sheet.Cells[3,3].Value = "Fiscal Year " + fiscalYear.ToString();

			if (!isGroup)
				if (programId.Length == 12)
					sheet.Cells[2+dynamicRow,1].Value = programId.Replace(".", "-");
				else
					sheet.Cells[2+dynamicRow,1].Value = programId.Replace(",", "-");
			else{
				if (programId == "SNAP-OP")
					sheet.Cells[2+dynamicRow,1].Value = "SNAP-OP";
                //CR 2635
                //else if (programId == "Operational")
                //    sheet.Cells[2 + dynamicRow, 1].Value = "Operational Project";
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
				if (dtD2.Rows.Count > 0){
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
		}
	

		private DataSet GetSubmissionData(string locationId, int cyMonth, string programId){
			StringBuilder sql = new StringBuilder(@"
				SELECT SD.FormCellId, FC.RowNumber, FC.ColumnNumber, FC.PageNumber,
					SUM(SD.CellValue) CellValue
				FROM (SELECT SUB.FormId, SUB.ProgramId, SUB.ForCYMonth, SUB.SubmissionTypeId, SD.FormCellId, SUM(SD.CellValue) CellValue
					FROM TSubmission778 SUB
					INNER JOIN ($MAXSUBMISSION$) MSUB
						ON SUB.AgencyId = MSUB.AgencyId
							AND SUB.ForCYMonth = MSUB.ForCYMonth
							AND SUB.ProgramId = MSUB.ProgramId
							AND SUB.SubmissionTypeId = MSUB.SubmissionTypeId
							AND SUB.Revision = MSUB.MaxRevision 
					INNER JOIN TSubmissionData778 SD ON SUB.SubmissionId = SD.SubmissionId
					GROUP BY SUB.FormId, SUB.ProgramId, SUB.ForCYMonth, SUB.SubmissionTypeId, SD.FormCellId) SD
				INNER JOIN (
					SELECT 
						FormCellId,
						ASCII(SUBSTRING(RowNumber, 3, 1 ))-ASCII('a')+1 AS RowNumber,						
						ColumnNumber, 
						CASE WHEN CAST(ColumnNumber AS INT)<11 THEN 0 
							 WHEN CAST(ColumnNumber AS INT)<21 THEN 1
							 WHEN CAST(ColumnNumber AS INT)<31 THEN 2 
							 ELSE 3 
						END PageNumber
					FROM dbo.TFormCell WHERE FormId='778' AND FormCellId LIKE '778.______.10%'
					UNION ALL
					SELECT 
						FormCellId,
						CASE RowNumber 
							WHEN '10a' THEN 1 WHEN '10b' THEN 2 WHEN '10c' THEN 3 WHEN '10d' THEN 6 WHEN '10e' THEN 7 
							WHEN '10f' THEN 8 WHEN '10g' THEN 9 WHEN '10h' THEN 10 WHEN '10i' THEN 12 WHEN '10j' THEN 13 
							WHEN '10k' THEN 14 WHEN '10l' THEN 16 WHEN '10m' THEN 17 WHEN '10n' THEN 18 WHEN '10o' THEN 19
						END RowNumber, 
						ColumnNumber,
						-1 AS PageNumber
					FROM dbo.TFormCell WHERE FormId='778' AND FormCellId LIKE '778.______.N10%'
				) FC ON SD.FormCellId = FC.FormCellId
				GROUP BY SD.FormCellId, FC.RowNumber, FC.ColumnNumber, FC.PageNumber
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
				SELECT SD.FormCellId, FC.RowNumber, FC.ColumnNumber, FC.PageNumber,
					SUM(SD.CellValue) CellValue
				FROM (SELECT SUB.FormId, SUB.ProgramId, SUB.ForCYMonth, SUB.SubmissionTypeId, SD.FormCellId, SUM(SD.CellValue) CellValue
					FROM TSubmission778 SUB 
					INNER JOIN ($MAXSUBMISSION$) MSUB
						ON SUB.SubmissionId = MSUB.SubmissionId
					INNER JOIN TSubmissionData778 SD ON SUB.SubmissionId = SD.SubmissionId
					GROUP BY SUB.FormId, SUB.ProgramId, SUB.ForCYMonth, SUB.SubmissionTypeId, SD.FormCellId) SD
				INNER JOIN  (
					SELECT 
						FormCellId,
						ASCII(SUBSTRING(RowNumber, 3, 1 ))-ASCII('a')+1 AS RowNumber,						
						ColumnNumber, 
						CASE WHEN CAST(ColumnNumber AS INT)<11 THEN 0 
							 WHEN CAST(ColumnNumber AS INT)<21 THEN 1
							 WHEN CAST(ColumnNumber AS INT)<31 THEN 2 
							 ELSE 3 
						END PageNumber
					FROM dbo.TFormCell WHERE FormId='778' AND FormCellId LIKE '778.______.10%'
					UNION ALL
					SELECT 
						FormCellId,
						CASE RowNumber 
							WHEN '10a' THEN 1 WHEN '10b' THEN 2 WHEN '10c' THEN 3 WHEN '10d' THEN 6 WHEN '10e' THEN 7 
							WHEN '10f' THEN 8 WHEN '10g' THEN 9 WHEN '10h' THEN 10 WHEN '10i' THEN 12 WHEN '10j' THEN 13 
							WHEN '10k' THEN 14 WHEN '10l' THEN 16 WHEN '10m' THEN 17 WHEN '10n' THEN 18 WHEN '10o' THEN 19
						END RowNumber, 
						ColumnNumber,
						-1 AS PageNumber
					FROM dbo.TFormCell WHERE FormId='778' AND FormCellId LIKE '778.______.N10%'
				) FC ON SD.FormCellId = FC.FormCellId
				GROUP BY SD.FormCellId, FC.RowNumber, FC.ColumnNumber, FC.PageNumber
				ORDER BY PageNumber, SD.FormCellId, FC.RowNumber, FC.ColumnNumber 
				");
			sql.Replace("$MAXSUBMISSION$", GetMaxSubmissionFY(cyMonth, programId, locationId, false));
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString()); 
		}


		private string GetMaxSubmission(int cyMonth, string programId, string locationId, bool isRemark)
		{
			
			StringBuilder sql = new StringBuilder(@"
				SELECT R.RegionId RegionId, R.Name RegionName, S.Name StateName, Sub.AgencyId AgencyId, ForCYMonth, ProgramId, SubmissionTypeId, MAX(Revision) MaxRevision
				FROM TSubmission778 Sub
				$LOCATIONJOIN$
				WHERE ForCYMonth $CYMONTH$ $LOCATION$ $PROGRAMID$ $SUBMISSIONTYPE$ AND Sub.StatusId = 'P' and ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM')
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
                sql.Replace("$PROGRAMID$", " ");
            else if (programId == "Operational")
                sql.Replace("$PROGRAMID$", " AND ProgramId like 'FSP.%' ");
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
                SUBMISSIONTYPEID, REVISION, TS.FORCYMONTH,TS.ONCYMonth FROM TSUBMISSION778 TS,  
		       (SELECT APFW.AgencyId, S.NAME STATEName, R.Name RegionName, A.NAME, S.REGIONID FROM
		       (Select distinct Agencyid FROM TAgency_Program_FormWhen where  formid='778' and ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM') AND 
                $CM$ between CYMonthStart AND CYMonthEnd $PROGRAMID$) APFW
		        INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId $AGENCY$ 
                INNER JOIN TState S ON A.StateId = S.StateId 
			    Inner Join TRegion R on R.RegionID=S.RegionID $REGION$
		       ) AG WHERE TS.AGENCYID = AG.AGENCYID AND  TS.StatusId = 'P' and TS.ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM') AND
                TS.OnCYmonth between $SM$ and $EM$ and TS.FORCYMONTH between $SM$ and $CM$ $PROGRAMID$
		      )RI, 
              (select MX.AGENCYID, MX.ProgramId, MAX(WEIGHT) WEIGHT FROM 
                      (SELECT   TS.AGENCYID, TS.ProgramId,
		               (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
					    FROM TSUBMISSION778 TS,  
                       (SELECT APFW.AgencyId, APFW.ProgramId FROM (Select Agencyid, Programid FROM TAgency_Program_FormWhen where formid='778' and ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM') AND
                        $CM$ between CYMonthStart AND CYMonthEnd $PROGRAMID$) APFW
					    INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId  $AGENCY$
                        INNER JOIN TState S ON A.StateId = S.StateId 
		                ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.StatusId = 'P' and TS.ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM') and 
                       TS.OnCYmonth between $SM$ and $EM$ and TS.FORCYMONTH between $SM$ and $CM$ $PROGRAMID2$
		      ) MX GROUP BY AGENCYID, ProgramId) MA 
		      WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT AND RI.ProgramId = MA.ProgramId ");

            if (programId == "ALL")    //replace project
            {
                sql.Replace("$PROGRAMID$", " ");
                sql.Replace("$PROGRAMID2$", " ");
            }
            else if (programId == "Operational")
            {
                sql.Replace("$PROGRAMID$", " AND ProgramId like 'FSP.%' ");
                sql.Replace("$PROGRAMID2$", " AND TS.ProgramId like 'FSP.%' ");
            }
            else
            {
                sql.Replace("$PROGRAMID$", " AND ProgramId = '" + programId + "'");
                sql.Replace("$PROGRAMID2$", " AND TS.ProgramId = '" + programId + "'");
            }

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
					WHERE TAPFW.FormId = '778' and TAPFW.ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM')
						AND $CYMONTH$ BETWEEN TAPFW.CYMonthStart AND TAPFW.CYMonthEnd 
						$PROJECTID$ 
					Order by POrder");
			else { 
				sql = new StringBuilder(@"
					SELECT DISTINCT TR.ShortName RegionShortName, TR.Name RegionName, $PROJECT$
					FROM TAgency_Program_Formwhen TAPFW
					INNER JOIN TAgency TA ON TA.AgencyId = TAPFW.AgencyId
					INNER JOIN TState TS ON TS.StateId = TA.StateId
					INNER JOIN TRegion TR ON TR.RegionId = TS.RegionId
					WHERE TS.RegionId = $LOCATIONID$ 
						AND TAPFW.FormId = '778' and TAPFW.ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM')
						AND $CYMONTH$ BETWEEN TAPFW.CYMonthStart AND TAPFW.CYMonthEnd 
						$PROJECTID$ 
					Order by POrder");
				sql.Replace("$LOCATIONID$", locationId.ToString());
			}
			sql.Replace("$CYMONTH$", cyMonth.ToString());

            if (projectId == "ALL"){
				sql.Replace("$PROJECTID$", "");
                // CR 2635
                //sql.Replace("$PROJECT$", "CASE TAPFW.ProgramId WHEN 'SNAP-OP' THEN 'SNAP-OP' ELSE 'Operational' END ProgramId, CASE TAPFW.ProgramId WHEN 'SNAP-OP' THEN 1 ELSE 2 END POrder");
                sql.Replace("$PROJECT$", "TAPFW.ProgramId ProgramId, CASE TAPFW.ProgramId WHEN 'SNAP-OP' THEN 1 ELSE 2 END POrder");
            }
			else {
                if (projectId == "SNAPOP")
                    projectId = "SNAP-OP";
                sql.Replace("$PROJECTID$", "AND TAPFW.ProgramId = '" + projectId + "'");
				sql.Replace("$PROJECT$", "TAPFW.ProgramId ProgramId, 1 POrder");
			}
		
			return sql.ToString();
		}

		private string GetAgencyProject(int locationId, int cyMonth, string projectId){
			//TN has two agencies in FSP program
			StringBuilder sql = new StringBuilder(@"
				SELECT DISTINCT TA.AgencyId AgencyId, TA.Name AgencyName, TS.ShortName StateShortName, TS.Name StateName, TAPFW.ProgramId ProgramId, TSP.Count  
					FROM TAgency_Program_Formwhen TAPFW
					INNER JOIN TAgency TA ON TA.AgencyId = TAPFW.AgencyId
					INNER JOIN TState TS ON TS.StateId = TA.StateId
					INNER JOIN (SELECT DISTINCT CAST(SUBSTRING(AgencyId,1,2) AS INT) StateId, ProgramId, COUNT(*) Count
							FROM TAgency_Program_Formwhen
							WHERE FormId = '778' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd and ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM')
							GROUP BY CAST(SUBSTRING(AgencyId,1,2) AS INT), ProgramId) TSP 
						ON TSP.StateId = TS.StateId AND TSP.ProgramId = TAPFW.ProgramId
					WHERE TS.StateId = $LOCATIONID$ 
						AND TAPFW.FormId = '778' and TAPFW.ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM')
						AND $CYMONTH$ BETWEEN TAPFW.CYMonthStart AND TAPFW.CYMonthEnd
						$PROGRAMID$ 
				");
			sql.Replace("$LOCATIONID$", locationId.ToString());
			sql.Replace("$CYMONTH$", cyMonth.ToString());
            if (projectId == "ALL")
                sql.Replace("$PROGRAMID$", "");
            else
            {
                if (projectId == "SNAPOP")
                    projectId = "SNAP-OP";
                sql.Replace("$PROGRAMID$", "AND TAPFW.ProgramId = '" + projectId + "'");
            }
			return sql.ToString();
		}

		private string GetSubmissionHeader(string locationId, int cyMonth, string programId){
			StringBuilder sql = new StringBuilder(@"
				SELECT S.AgencyId AgencyId, S.ForCYMonth ForCYMonth, S.SubmissionTypeId SubmissionTypeId, S.Revision Revision, CONVERT(VARCHAR, S.StampDate, 101) ProcessDate 
				FROM TSubmission778 S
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
             FROM TSubmission778 S
             Inner Join 
             ( select RI.REGIONID,RI.RegionName, RI.STATEName,  RI.AGENCYID, RI.FORCYMONTH, RI.ProgramID,RI.SUBMISSIONTYPEID, RI.REVISION,RI.SUBMISSIONID, RI.WEIGHT, RI.OnCYMonth FROM 
			   (SELECT TS.AGENCYID, AG.STATEName, AG.NAME, AG.REGIONID, AG.RegionName, TS.SUBMISSIONID, TS.ProgramID,
			     (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION,
			      TS.FORCYMONTH,TS.ONCYMonth FROM TSubmission778 TS,  
			    (SELECT APFW.AgencyId, S.NAME STATEName, R.Name RegionName, A.NAME, S.REGIONID FROM
			      (Select distinct Agencyid 
                   FROM TAgency_Program_FormWhen 
                   where Programid = '$PROGRAMID$' and formid='778' and ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM') AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			       INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId and APFW.AgencyID='$LOCATIONID$'
			       INNER JOIN TState S ON A.StateId = S.StateId 
                    Inner Join TRegion R on R.RegionID=S.RegionID
			     ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='$PROGRAMID$' And TS.StatusId = 'P' AND TS.ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM') AND
                   TS.OnCYmonth between $SM$ and $CM$ and TS.FORCYMONTH between $SM$ and $EM$ 
			     )RI, 
                (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			       (SELECT   TS.AGENCYID,
			         (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			         FROM TSubmission778 TS,  (SELECT APFW.AgencyId FROM
			         (Select distinct Agencyid FROM TAgency_Program_FormWhen where Programid = '$PROGRAMID$' and formid='778' and ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM') AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			          INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId and APFW.AgencyID='$LOCATIONID$'
			          INNER JOIN TState S ON A.StateId = S.StateId 
			       ) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = '$PROGRAMID$' And TS.StatusId = 'P' and TS.ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM') and 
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
					INNER JOIN TSubmission778 S2 ON S1.Agencyid=S2.Agencyid AND S1.ProgramId=S2.ProgramId AND S1.ForCYMonth=S2.ForCYMonth AND S1.SubmissionTypeId=S2.SubmissionTypeId AND S1.MaxRevision=S2.Revision
                    AND S2.ProgramId not in ('S-EBT', 'P-SNP-ARP-SE', 'P-SNP-CRR-SE', 'SNAP.PBT.ADM')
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
            int startRow778 = 43, startRow425 = 10;

			if (sheetNumber > 0 )
				xlApp.Worksheets[sheetNumber].Copy(); 
			sheetNumber++;
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;

            //425 part
            for (int row = 1; row <= 19; row++)
            {
                if (row != 4 && row != 5 && row != 11 && row != 15) sheet.Cells[startRow425 + row, 10].ClearContents();
            }

            //778 part
            for (int i = 0; i < 4; i++)
            {
                for (int row = 1; row < 14; row++)
                {
                    for (int col = 2; col < 12; col++)
                    {
                        sheet.Cells[23 * i + row + startRow778, col].ClearContents();
                    }
                }
            }
			sheet.Cells[2,1].ClearContents();
			sheet.Cells[3,1].ClearContents();
			sheet.Cells[4,1].ClearContents();
			sheet.Cells[5,1].ClearContents();
			sheet.Cells[5,2].ClearContents();
			sheet.Cells[5,7].ClearContents();
			SetFooter(sheet);
			return sheet; 
		}
	
		private void populateData(SAWorksheet sheet, DataSet ds1, int cyMonth) 
		{	
			DataTable table1 = 	ds1.Tables[0]; 
			int nRowCount = table1.Rows.Count;
			int row = 0;
			int col = 0;
			int page = 0;
            int startRow778=43, startRow425=10;

			//FormCellId   RowNumber   ColumnNumber PageNumber  CellValue
			if (nRowCount == 0)
			{
				sheet.Cells[5,1].Value = "There is no data for this sheet.";
//				ClearForm(sheet);    //can not clear sheet because this sheet will be used to create next sheet.
			}
			else
			{
				for (int i=0; i<nRowCount; i++)
				{
					page = Convert.ToInt32(table1.Rows[i]["PageNumber"].ToString());

                    if (page < 0){ //425 part
                        row = Convert.ToInt32(table1.Rows[i]["RowNumber"].ToString());
					    col = Convert.ToInt32(table1.Rows[i]["ColumnNumber"].ToString());
                        sheet.Cells[row + startRow425, col + 9].Value = table1.Rows[i]["CellValue"];
                    }
                    else { //778 part
					    row = Convert.ToInt32(table1.Rows[i]["RowNumber"].ToString()) + page*23;
					    col = Convert.ToInt32(table1.Rows[i]["ColumnNumber"].ToString())-page*10;
                        sheet.Cells[row + startRow778, col + 1].Value = table1.Rows[i]["CellValue"];
                    }
				}
			}
		} 

		private void InsertRemarks(SAExcelApplication xl, DataSet drRemark, int locationId, string projectId){
			int rowStart = 5;
			SAWorksheet sheet = xl.Worksheets[1];
			SetFooter(sheet);
			
			DataTable tRemark = drRemark.Tables[0];
			if (locationId == 0)
				sheet.Cells[2,1].Value = "U.S.";
			else if (locationId > 0)
				sheet.Cells[2,1].Value = tRemark.Rows[0]["StateName"].ToString();
			else
				sheet.Cells[2,1].Value = tRemark.Rows[0]["RegionName"].ToString().Replace(" Region","");
			
			sheet.Cells[3,3].Value = "Fiscal Year " + fiscalYear.ToString();
			sheet.Cells[1,6].Value = "Date: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,6].Value = "Time: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			if (tRemark.Columns.Count > 1){
				int numrows = tRemark.Rows.Count;	//total number of rows in the dataset
				string remark = ""; 
				//RegionName,AgencyId,AgencyName,ProgramId,Quarter,SubmissionTypeId,Revision,Remark
				for ( int row = 0; row < numrows; row++) { 
					remark = tRemark.Rows[row]["Remark"].ToString().Replace("PREVIOUS QTR PROCESSING-SYSTEM GENERATED","");
					sheet.Cells[row+rowStart,1].Value = tRemark.Rows[row]["RegionName"].ToString().Replace(" Region","");
					sheet.Cells[row+rowStart,2].Value = tRemark.Rows[row]["AgencyId"].ToString() + " " + tRemark.Rows[row]["ProgramId"].ToString() + " " + tRemark.Rows[row]["StateName"].ToString(); 
					sheet.Cells[row+rowStart,3].Value = tRemark.Rows[row]["ForQuarter"].ToString();
					sheet.Cells[row+rowStart,4].Value = tRemark.Rows[row]["Revision"].ToString();
					if (remark == "")
						sheet.Cells[row+rowStart,5].Value = "No Comments";
					else
						sheet.Cells[row+rowStart,5].Value = remark;
				}
				mergeCells(sheet, numrows, rowStart);
			}
			else {
				sheet.Cells[5,1].Value = errorString;
				sheet.Cells.MergeCells(5,1,1,6);
			}
		}

		private void mergeCells(SAWorksheet sheet, int numrows, int rowStart){

			for (int col = 1; col < 3; col++){
				string tmp= "";
				int count = 0;
				for ( int row=rowStart; row<=rowStart+numrows; row++) {
					string testStr = (sheet.Cells[row,col].Value != null) ? sheet.Cells[row,col].Value.ToString() : "";
					if(testStr.Equals(tmp))
						count = count+1;
					else {
						if ( count > 0) {
							sheet.Cells.MergeCells(row-count,col,count,1);
							if (count==1)
								sheet.Cells.set_RowHeight(row-count,24.0);
						}
						tmp=testStr;
						count = 1;
					}
				}
			}

			for(int row=rowStart; row<rowStart+numrows; row++){
				sheet.Cells.MergeCells(row,5,1,2);
				//for (int datarow=5; datarow<5+numrows; datarow++){
				//	sheet.Cells.set_RowHeight(row,36);
				//}
				for (int col=1; col<7; col++){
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

        //private void ClearForm(SAWorksheet sheet)
        //{
        //    for (int rowc=6; rowc<100; rowc++)
        //    {
        //        for (int colc=1; colc<12; colc++)
        //        {
        //            sheet.Cells[rowc,colc].ClearContents();
        //            sheet.Cells[rowc,colc].Format.set_BorderLineStyle(SACellBorderIndex.sabpAll,SABorderLineStyle.sadgNone);
        //        }
        //    }
        //}

		protected string GetLocationName(int locationId){
			StringBuilder sql = new StringBuilder(@"
				SELECT Name FROM TRegion WHERE RegionId = $LOCATIONID$
				UNION
				SELECT Name FROM TState WHERE StateId = $LOCATIONID$
			");
			sql.Replace("$LOCATIONID$", locationId.ToString());
			return SqlAccess.ExecuteScalar(con, CommandType.Text, sql.ToString()).ToString();
		}

		protected string GetParentName(string locationId){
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

		protected override void GetLocationList() {
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}

		public void SetFooter(SAWorksheet sheet) {
            //sheet.PageSetup.LeftFooter = "&6Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
            //sheet.PageSetup.CenterFooter = "&6Page &P of &N";
            //sheet.PageSetup.LeftHeader = @"&""Arial""&L&09&B&I&UInternal Use Only. Not Authorized For Release.";
		}

	}
}
