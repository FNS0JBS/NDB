using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Diagnostics;

namespace Ndb8.Business 
{

	public class NdbSNFA038LR1 : NdbReport 
	{
		string errorString = "There is no data for the selected criteria.";
	
		protected string[] timeArray;
		protected string ProgramId;					
		private string sqlTime,CYMonthStart,CYMonthEnd,OnCYMonthStart,OnCYMonthEnd,Ordering, Excluding, ColNumber;//sqlLocation,
		
		int worksheetCount,count=0,cntvalue=0;//countEBT;
		int GrantYear,c3, OnFiscalYear;
		int countrows; //This is the number of rows the dataset returns for each AgencyId.
		string sql,sql1;
		SAWorksheet sheet;
		//DateTime a = new DateTime();
		//DateTime b = new DateTime();
		DataSet dataSR;
		DataSet dataSRregion;
		DataSet dataheader;
		string RegionShortname;
		string  regionId,Oncymonth,timeStr,FiscalYearDef;
		string  formID;
				
		int[] A = new int[8];int[] B = new int[8];int[] C = new int[8];
		public string Note = "Users should anticipate changes in future reports until states submit final report.";
		public string Note1 = "F indicates Final Report, Revisions are numbered.";		
		
		public NdbSNFA038LR1() 
		{
			this.ReportName = "SNFA038LR1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	
			string sql, Region, State, WorksheetName,StateId;
			

			sql = "SELECT RegionId, Name, Shortname from TRegion where regionid <> -1";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];
			
			//string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			
			//FiscalYear = Convert.ToInt32(timeStr.Substring(0,4));
			sqlTime = "FiscalYear = " + GrantYear;
			string FYHeader = "GRANT YEAR " + GrantYear;
			CYMonthStart = (GrantYear-1) + "10";
			CYMonthEnd = GrantYear + "09";

			ProgramId = GetProjectList();

			//Added to give condition for Fiscal year along with Grant year (i.e - Oncymonth along with forcymonth)
			//This below gets passed on from GetReport.aspx.cs file's 'Report.Fiscalyear' value.
			if (this.FiscalYear != "")
			{
				OnFiscalYear = Convert.ToInt32(this.FiscalYear);
				OnCYMonthStart = (OnFiscalYear-1) + "10";
				OnCYMonthEnd = OnFiscalYear + "09";
			}
			else 
			{
				if (ProgramId == "ProgramId = 'WIC-EBT'")
				  FiscalYearDef = Convert.ToString(GrantYear+6);
				else FiscalYearDef = Convert.ToString(GrantYear+1);
				OnFiscalYear = Convert.ToInt32(FiscalYearDef);
				OnCYMonthStart = (OnFiscalYear-1) + "10";
				OnCYMonthEnd = OnFiscalYear + "09";
			}

			

			if (ProgramId == "ProgramId = 'WIC-EBT'")
			{
				//Quarter
				if (this.FiscalQuarter != "")
				{
					string Quarter = this.FiscalQuarter;
					string Quarter1 = Quarter.Substring(1,1);

					switch (Quarter1)
					{
						case "1":	Oncymonth = (OnFiscalYear-1) + "12"; 
							break;
						case "2":	Oncymonth = OnFiscalYear + "03";	
							break;
						case "3":	Oncymonth = OnFiscalYear + "06";	
							break;
						case "4":	Oncymonth = OnFiscalYear + "09"; 
							break;
					}
				}
				else 
				{
					Oncymonth = OnFiscalYear + "09";
				}
			}
						
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA038LR1.xlsx", false);


			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			//now1 DataSet dataSR = GetSql(timeStr,locationStr);
			if (Convert.ToInt32(timeStr)>2009)
			{
				formID = "425";
				Ordering = "14";
				ColNumber = "1";
                Excluding = "'12','1','8','10A','10B','10C','10I','10K','10L','10M','10N','10O'";
				countrows = 6;
			}
			else 
			{				
				formID = "269S";
				Ordering = "15";
				ColNumber = "3";
				Excluding = "'10d'";
				countrows = 8;
			}
			
			if (locationStr == "X")
			{
				for(int i=-8;i<=-2;i++)
				{
					string RegionId = dtRegion.Rows[i+8][0].ToString();
					RegionShortname = dtRegion.Rows[i+8][2].ToString();
					Region = dtRegion.Rows[i+8][1].ToString();
					Region = "Region:  " + Region.Replace(" Region", "");
					
					locationStr = RegionId;

					WorksheetName = RegionShortname;
					State = "";StateId = "";
					BindData(timeStr,locationStr, WorksheetName, FYHeader, Region, State, RegionShortname, regionId, ProgramId);
					
					
				}
				//
				// US Total
				//
				
				locationStr = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				BindData(timeStr,locationStr, WorksheetName, FYHeader, Region, State, RegionShortname, regionId, ProgramId);
												
			}//loop ends for X.
               
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				//
				//	 Region
				//	
				
				Region = GetRegionName(dtRegion, locationStr);
				Region = "Region:  " + Region.Replace(" Region", "");
                 
				sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + locationStr;
				SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
								
				
				//
				//  Region Total
				//
					
				WorksheetName = GetRegionShortName(dtRegion, locationStr);
				State = "";StateId = "";
				BindData(timeStr,locationStr, WorksheetName, FYHeader, Region, State, RegionShortname, regionId, ProgramId);
			
				//
				// US Total
				//
				locationStr = "";
				//sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				BindData(timeStr,locationStr, WorksheetName, FYHeader, Region, State, RegionShortname, regionId, ProgramId);
												
			}
				//Location : one State
			else if (Convert.ToInt32(locationStr) > 0 && Convert.ToInt32(locationStr.Length) < 4) 
			{
				/**********
					 * State
					 *********/
				//
				//	Process the selected individual state
				//
				
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname, S.StateId FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				string RegionId = dsState.Tables[0].Rows[0][0].ToString();
				Region = dsState.Tables[0].Rows[0][1].ToString();
				Region = "Region:  " + Region.Replace(" Region", "");
				RegionShortname = dsState.Tables[0].Rows[0][2].ToString();
	            regionId = dsState.Tables[0].Rows[0][0].ToString();
				
				State = "State Name:  " + dsState.Tables[0].Rows[0][3].ToString();
				WorksheetName = dsState.Tables[0].Rows[0][4].ToString();
				StateId = dsState.Tables[0].Rows[0][5].ToString();
				//
				//	State Total
				//
					
				BindData(timeStr,locationStr, WorksheetName, FYHeader, Region, State, RegionShortname, regionId, ProgramId);
				
				//
				// US Total
				//
					
				//sqlLocation = "";
				locationStr = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				
				BindData(timeStr,locationStr, WorksheetName, FYHeader, Region, State, RegionShortname, regionId, ProgramId);
							
			}
			else
			{			
				//
				// US Total
				//
				locationStr = "";
				//sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";RegionShortname = "";regionId = "";
				BindData(timeStr,locationStr, WorksheetName, FYHeader, Region, State, RegionShortname, regionId, ProgramId);
			}
             
		
			if (worksheetCount == 0)
			{
				sheet= xlApp.Worksheets[1];
				sheet.Cells.MergeCells(6,1,1,3);
				sheet.Cells[9,1].Value = errorString;
				sheet.Cells[6,1].Format.Font.Bold = 2;
				sheet.Cells[6,1].Format.Font.Color = 255;
							
				sheet.Cells[1,17].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,17].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[5,8].Value = "";
                sheet.Cells[6,8].Value = "";
				
				for(int row=10; row<=209; row++)
				{
					for(int col=1; col<=18; col++)
					{
						sheet.Cells[row,col].ClearContents();
					}
				}				
					for (int col=1; col<=18; col++)
					{
						sheet.Cells[10, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgNone);				
					}				
					for (int col=1; col<=18; col++)
					{
						sheet.Cells[11, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgNone);				
					}
			   			
			}
							
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	

			xlApp.Worksheets[xlApp.Worksheets.Count].Visible = 0;
			return xlApp;
		}

		private string Getheader()
		{
			StringBuilder sql = new StringBuilder(@"select distinct T2.RowDescription, '(' + SUBSTRING(T2.formcellid, $Ordering$,1) + ')' Ordering , 0 Cellvalue  from 
            TFormcell T2 
            where formid = '$FormId$' and columnnumber = '$ColNumber$' and rownumber not in ($Excluding$)  
            order by Ordering");
			sql.Replace("$Ordering$",Ordering);
			sql.Replace("$FormId$",formID);
			sql.Replace("$ColNumber$",ColNumber);
			sql.Replace("$Excluding$",Excluding);

			return sql.ToString();
		}
		
		private string GetSql(string timeStr, string location, string CYMonthStart,string CYMonthEnd,string ProgramId,string OnCYMonthStart,string OnCYMonthEnd, string Oncymonth)
		{
			StringBuilder sql = new StringBuilder(@"
			
DECLARE @TMAXREVISION TABLE
			(FORMID VARCHAR(5),
		     PROGRAMID VARCHAR(12),
		     SUBMISSIONID DECIMAL,
			 AGENCYID VARCHAR(10),
		     FORCYMONTH INT,
			 ONCYMONTH  INT,
			 SUBMISSIONTYPEID VARCHAR(10),
		     SUBMISSIONTYPEWEIGHT INT, 
			 REVISION INT,
			 VERSION INT
			)

		INSERT INTO @TMAXREVISION (FORMID,PROGRAMID,AGENCYID, FORCYMONTH,ONCYMONTH,SUBMISSIONTYPEID,SUBMISSIONTYPEWEIGHT,REVISION)
---THE FOLLOWING QUERY WILL FETCH THE MOST RECENT RECORDS FOR GIVEN AGENCY,FORCYMONTH
  SELECT T1.FORMID,T1.PROGRAMID,RTrim(T1.AGENCYID) AGENCYID, T1.FORCYMONTH,T1.ONCYMONTH, T1.SUBMISSIONTYPEID ,T2.SUBMISSIONTYPEWEIGHT, MAX(REVISION) MaxRevision
 FROM TSubmission T1
 INNER JOIN TSUBMISSIONTYPE T2 ON T1.SUBMISSIONTYPEID = T2.SUBMISSIONTYPEID  AND T2.SUBMISSIONTYPEID IN (select submissiontypeid from Tsubmissiontype TS1
where  TS1.SUBMISSIONTYPEID  IN ( select submissiontypeid from tprogram_form_submissiontype 
where formid = '$formID$' and ($P1$))
) 
INNER JOIN (
SELECT RTRIM(T1.AGENCYID) AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH, MAX(T2.SUBMISSIONTYPEWEIGHT) MaxSubmissionTypeWeight 
		FROM   TSubmission T1
		INNER JOIN TSUBMISSIONTYPE T2 ON T1.SUBMISSIONTYPEID =T2.SUBMISSIONTYPEID
		INNER JOIN 

	   ----SUBQ2:THE FOLLOWING SUB-QUERY WILL FIND MAXIMUM ONCYMONTH FOR A GIVEN FORM, AGENCY AND TIME PERIOD
		  (SELECT RTRIM(S3.AgencyId) AGENCYID, S3.ForCYMonth, MAX(OnCYMonth) AS MAXONCYMONTH
		   FROM TSubmission S3
		    INNER JOIN TAgency_Program_FormWhen APFW on APFW.FORMID =S3.FORMID AND APFW.ProgramId =S3.ProgramId
					And S3.ForCymonth between APFW.Cymonthstart and APFW.CymonthEnd
 		    Where S3.$P1$ --(1)
                    AND S3.ForCYMonth BETWEEN  $CYMonthStart$ and $CYMonthEnd$ --(2) 
and S3.oncymonth $ONCYMONTH$ --added now for new change 
			AND (S3.StatusId = 'P')  and S3.Formid = '$formID$'
		    GROUP BY S3.AgencyId,S3.Forcymonth)	AS T3
			ON T1.AGENCYID =T3.AGENCYID AND T1.FORCYMONTH =T3.FORCYMONTH AND T1.ONCYMONTH=T3.MAXONCYMONTH 
				 WHERE  T1.FORMID ='$formID$' and T1.statusid = 'P' 
                      and  (t1.$P1$) --(3)
		GROUP BY T1.AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH  ) AS  T3 
		ON T1.AGENCYID =T3.AGENCYID AND T1.FORCYMONTH =T3.FORCYMONTH AND T1.ONCYMONTH=T3.ONCYMONTH 
and T1.statusid = 'P' --Added now 
	 AND T2.SUBMISSIONTYPEWEIGHT = T3.MAXSUBMISSIONTYPEWEIGHT
			WHERE 
		T1.FORMID ='$formID$' 
		
and t1.agencyid = $LocationSQL$ and t1.$P1$ 
		AND T2.SUBMISSIONTYPEWEIGHT= T3.MaxSubmissionTypeWeight
		GROUP BY  T1.FORMID,T1.PROGRAMID,T1.AGENCYID, T1.FORCYMONTH,T1.ONCYMONTH, T1.SUBMISSIONTYPEID,T2.SUBMISSIONTYPEWEIGHT
		  ORDER BY T1.AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH


	  UPDATE @TMAXREVISION
	  SET SUBMISSIONID = T1.SUBMISSIONID
	  ,VERSION=T1.VERSION
	   FROM @TMAXREVISION TM
		INNER JOIN TSubmission T1 ON 
			T1.AGENCYID =TM.AGENCYID 
		AND T1.FORCYMONTH=TM.FORCYMONTH
			AND T1.ONCYMONTH=TM.ONCYMONTH
			AND T1.SUBMISSIONTYPEID=TM.SUBMISSIONTYPEID
			AND T1.REVISION=TM.REVISION
			AND T1.FORMID ='$formID$' AND (T1.$P1$)
		AND (T1.STATUSID = 'P') 

		--SELECT * FROM @TMAXREVISION

	SELECT LOC.LetterOfCreditNumber, S.Name AS StateName, 
	S1.AgencyId, A.Name AS AgencyName,max(S6.ForCYMonth),  max(S6.ONCYMONTH),
--SUBSTRING(CAST(S6.ONCYMONTH AS VARCHAR(6)),1,4) ONYEAR,
CASE WHEN SUBSTRING(CAST(max(S6.ONCYMONTH) AS VARCHAR(6)),5,2) = 12 THEN SUBSTRING(CAST(max(S6.ONCYMONTH) AS VARCHAR(6)),1,4)+1 ELSE 
SUBSTRING(CAST(max(S6.ONCYMONTH) AS VARCHAR(6)),1,4) END AS ONYEAR , 
case when MAX(ST.SUBMISSIONTYPEWEIGHT)=99 then  'F' + cast((select max(Revision) from @TMaxRevision where submissiontypEweight='99') AS VARCHAR(5)) 
else case when SUBSTRING(CAST(max(S6.ONCYMONTH) AS VARCHAR(6)),5,2)= '12' then 'Q1'
          when SUBSTRING(CAST(max(S6.ONCYMONTH) AS VARCHAR(6)),5,2)= '03' then 'Q2'
          when SUBSTRING(CAST(max(S6.ONCYMONTH) AS VARCHAR(6)),5,2)= '06' then 'Q3'
          when SUBSTRING(CAST(max(S6.ONCYMONTH) AS VARCHAR(6)),5,2)= '09' then 'Q4'
          ELSE '' END 
end MaxSubmissionWeight, 
MAX(ST.SUBMISSIONTYPEWEIGHT) Submissionwt,
	(select max(Revision) from @TMaxRevision where submissiontypEweight='99') Revision, TF.FormCellId, TF.RowDescription,
                         --case when TF.formcellid like '$formID$.%10A.%' then '(A)' 
                         --     when TF.formcellid like '$formID$.%10B.%' then '(B)'
                         --     when TF.formcellid like '$formID$.%10C.%' then '(C)' 
                         --     when TF.formcellid like '$formID$.%10E.%' then '(E)'
                         --     when TF.formcellid like '$formID$.%10F.%' then '(F)' 
                         --     when TF.formcellid like '$formID$.%10G.%' then '(G)'
                         --     when TF.formcellid like '$formID$.%10H.%' then '(H)' 
                         --     when TF.formcellid like '$formID$.%10I.%' then '(I)' 
                         --     else '' end 
                    '(' + SUBSTRING(TF.formcellid, $Ordering$,1) + ')' Ordering ,ISNULL(MAX(SD.CellValue) ,NULL) CELLVALUE 
		FROM TSubmission S1 
		INNER JOIN TSUBMISSIONTYPE ST ON S1.SUBMISSIONTYPEID = ST.SUBMISSIONTYPEID 
		  INNER JOIN @TMaxRevision S6
		ON S1.AgencyId = S6.AgencyId   AND S1.ForCYMonth = S6.ForCYMonth AND S1.OnCYMonth = S6.OnCYMonth 
		AND S1.SubmissionTypeId = S6.SubmissionTypeId AND S1.Revision = S6.Revision 
		INNER JOIN TFORMCELL TF 
		 ON TF.FORMID=S6.FORMID AND TF.VERSION=S6.VERSION 
		  LEFT JOIN TSubmissionData SD 
		ON TF.FORMCELLID = SD.FORMCELLID AND S6.FORMID=SD.FORMID AND S1.SUBMISSIONID = SD.SUBMISSIONID 
		INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId
		INNER JOIN TState S ON A.StateId = S.StateId
		LEFT JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId
		AND (LOC.$P1$)
		AND S6.ForCYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd
			--WHERE SD.FormCellId IS NOT NULL  AND SD.CellValue IS NOT NULL
	 where TF.COLUMNNUMBER='$ColNumber$' AND TF.ROWNUMBER not in ($Excluding$) and (S1.$P1$) and S1.SUBMISSIONID in (select submissionid from @TMaxRevision where ONCYMONTH in (select max(oncymonth) from @TMaxRevision))
		GROUP BY S1.AGENCYID,TF.FORMCELLID , LOC.LetterOfCreditNumber, S.Name , A.Name ,TF.RowDescription             
			ORDER BY S1.AgencyId,TF.FormCellId");

			sql.Replace("$Ordering$",Ordering);
			sql.Replace("$ColNumber$",ColNumber);
			sql.Replace("$Excluding$",Excluding);
			sql.Replace("$timeStr$",timeStr);
			sql.Replace("$CYMonthStart$",CYMonthStart);
			sql.Replace("$CYMonthEnd$",CYMonthEnd);
			sql.Replace("$P1$",ProgramId);
			sql.Replace("$formID$",formID);
			if (ProgramId == "ProgramId = 'WIC-EBT'")
			sql.Replace("$ONCYMONTH$","BETWEEN " + CYMonthStart+ " AND "+ Oncymonth);
			else 
            sql.Replace("$ONCYMONTH$","BETWEEN " + CYMonthStart+ " AND "+ OnCYMonthEnd);
						 
			sql.Replace("$LocationSQL$","'" + location.ToString() + "'");
			return sql.ToString();
		}

		private string GetSqlRegion(string timeStr, string regionId, string CYMonthStart,string CYMonthEnd,string ProgramId,string WorksheetName,string OnCYMonthEnd,string Oncymonth)
		{
			StringBuilder sql = new StringBuilder(@"
			DECLARE @TMAXREVISION TABLE
			(FORMID VARCHAR(5),
		     PROGRAMID VARCHAR(12),
		     SUBMISSIONID DECIMAL,
			 AGENCYID VARCHAR(10),
		     FORCYMONTH INT,
			 ONCYMONTH  INT,
			 SUBMISSIONTYPEID VARCHAR(10),
		     SUBMISSIONTYPEWEIGHT INT, 
			 REVISION INT,
			 VERSION INT
			)

		INSERT INTO @TMAXREVISION (FORMID,PROGRAMID,AGENCYID, FORCYMONTH,ONCYMONTH,SUBMISSIONTYPEID,SUBMISSIONTYPEWEIGHT,REVISION)
---THE FOLLOWING QUERY WILL FETCH THE MOST RECENT RECORDS FOR GIVEN AGENCY,FORCYMONTH
  SELECT T1.FORMID,T1.PROGRAMID,RTrim(T1.AGENCYID) AGENCYID, T1.FORCYMONTH,T1.ONCYMONTH, T1.SUBMISSIONTYPEID ,T2.SUBMISSIONTYPEWEIGHT, MAX(REVISION) MaxRevision
 FROM TSubmission T1
 INNER JOIN TSUBMISSIONTYPE T2 ON T1.SUBMISSIONTYPEID = T2.SUBMISSIONTYPEID  AND T2.SUBMISSIONTYPEID IN (select submissiontypeid from Tsubmissiontype TS1
where TS1.SUBMISSIONTYPEID  IN ( select submissiontypeid from tprogram_form_submissiontype 
where formid = '$formID$' and ($P1$))
) 
INNER JOIN (
SELECT RTRIM(T1.AGENCYID) AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH, MAX(T2.SUBMISSIONTYPEWEIGHT) MaxSubmissionTypeWeight 
		FROM   TSubmission T1
		INNER JOIN TSUBMISSIONTYPE T2 ON T1.SUBMISSIONTYPEID =T2.SUBMISSIONTYPEID
		INNER JOIN 

	   ----SUBQ2:THE FOLLOWING SUB-QUERY WILL FIND MAXIMUM ONCYMONTH FOR A GIVEN FORM, AGENCY AND TIME PERIOD
		  (SELECT RTRIM(S3.AgencyId) AGENCYID, S3.ForCYMonth, MAX(OnCYMonth) AS MAXONCYMONTH
		   FROM TSubmission S3
		    INNER JOIN TAgency_Program_FormWhen APFW on APFW.FORMID =S3.FORMID AND APFW.ProgramId =S3.ProgramId
					And S3.ForCymonth between APFW.Cymonthstart and APFW.CymonthEnd
 		    Where S3.$P1$ --(1)
                    AND S3.ForCYMonth BETWEEN  $CYMonthStart$ and $CYMonthEnd$ --(2) 
and S3.Oncymonth between $CYMonthStart$ and $OnCYMonth$ --added now for new change
			AND (S3.StatusId = 'P')  and S3.Formid = '$formID$'
		    GROUP BY S3.AgencyId,S3.Forcymonth)	AS T3
			ON T1.AGENCYID =T3.AGENCYID AND T1.FORCYMONTH =T3.FORCYMONTH AND T1.ONCYMONTH=T3.MAXONCYMONTH 
inner join tagency TA on T3.agencyid = TA.agencyid 
inner join tstate S on TA.stateid = S.stateid 
				 WHERE  T1.FORMID ='$formID$' and T1.statusid = 'P' $LocationSQL$
                      and  (t1.$P1$) --(3)
		GROUP BY T1.AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH  ) AS  T3 
		ON T1.AGENCYID =T3.AGENCYID AND T1.FORCYMONTH =T3.FORCYMONTH AND T1.ONCYMONTH=T3.ONCYMONTH 
	 AND T2.SUBMISSIONTYPEWEIGHT = T3.MAXSUBMISSIONTYPEWEIGHT
			WHERE 
		T1.FORMID ='$formID$' 
	And T1.statusid = 'P'
		
and 
  t1.$P1$ 
		AND T2.SUBMISSIONTYPEWEIGHT= T3.MaxSubmissionTypeWeight
		GROUP BY  T1.FORMID,T1.PROGRAMID,T1.AGENCYID, T1.FORCYMONTH,T1.ONCYMONTH, T1.SUBMISSIONTYPEID,T2.SUBMISSIONTYPEWEIGHT
		  ORDER BY T1.AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH 


	  UPDATE @TMAXREVISION
	  SET SUBMISSIONID = T1.SUBMISSIONID
	  ,VERSION=T1.VERSION
	   FROM @TMAXREVISION TM
		INNER JOIN TSubmission T1 ON 
			T1.AGENCYID =TM.AGENCYID 
		AND T1.FORCYMONTH=TM.FORCYMONTH
			AND T1.ONCYMONTH=TM.ONCYMONTH
			AND T1.SUBMISSIONTYPEID=TM.SUBMISSIONTYPEID
			AND T1.REVISION=TM.REVISION
			AND T1.FORMID ='$formID$' AND (T1.$P1$)
		AND (T1.STATUSID = 'P') 

		--SELECT * FROM @TMAXREVISION

--this below sql works for wic-inf
/*SELECT 	 TF.ROWDESCRIPTION, 
	 TF.FormCellId,case when TF.formcellid like '$formID$.%10A.%' then '(A)' 
                              when TF.formcellid like '$formID$.%10B.%' then '(B)'
                              when TF.formcellid like '$formID$.%10C.%' then '(C)' 
                              when TF.formcellid like '$formID$.%10E.%' then '(E)'
                              when TF.formcellid like '$formID$.%10F.%' then '(F)' 
                              when TF.formcellid like '$formID$.%10G.%' then '(G)'
                              when TF.formcellid like '$formID$.%10H.%' then '(H)' 
                              when TF.formcellid like '$formID$.%10I.%' then '(I)' 
                              else '' end Ordering ,  SUM(isnull(SD.CellValue,0))  CELLVALUE
		FROM TSubmission S1 
		INNER JOIN TSUBMISSIONTYPE ST ON S1.SUBMISSIONTYPEID = ST.SUBMISSIONTYPEID 
		  INNER JOIN @TMaxRevision S6
		ON S1.AgencyId = S6.AgencyId   AND S1.ForCYMonth = S6.ForCYMonth AND S1.OnCYMonth = S6.OnCYMonth 
		AND S1.SubmissionTypeId = S6.SubmissionTypeId AND S1.Revision = S6.Revision 
		INNER JOIN TFORMCELL TF 
		 ON TF.FORMID=S6.FORMID AND TF.VERSION=S6.VERSION 
		  LEFT JOIN TSubmissionData SD 
		ON TF.FORMCELLID = SD.FORMCELLID AND S6.FORMID=SD.FORMID AND S1.SUBMISSIONID = SD.SUBMISSIONID 
		INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId 
		INNER JOIN TState S ON A.StateId = S.StateId 			
	 where TF.COLUMNNUMBER='$ColNumber$' AND TF.ROWNUMBER not in ($Excluding$) and (S1.$P1$)
         GROUP BY TF.FORMCELLID,  TF.ROWDESCRIPTION         
  	 ORDER BY TF.FormCellId*/

DECLARE @TMAXREVISION1 TABLE
(
formid varchar(5),
Revision int,
PROGRAMID VARCHAR(12),
AGENCYID VARCHAR(10),
FORCYMONTH INT,
ONCYMONTH  INT,	
submissiontypeid varchar(10),			
Formcellid varchar(20),
Rowdescription varchar(100),
Ordering varchar(10)
)

Insert into @TMAXREVISION1(formid,REVISION,programid,AGENCYID,FORCYMONTH,ONCYMONTH,submissiontypeid,FORMCELLID,Rowdescription,Ordering) 
SELECT  A.formid,MAX(S2.Revision) REVISION,
A.programid,A.agencyid,A.MAXFORCYMONTH AS FORCYMONTH, A.MAXONCYMONTH AS ONCYMONTH,A.submissiontypeid,
	A.FormCellId,A.ROWDESCRIPTION ,
                         --case when A.formcellid like '$formID$.%10A.%' then '(A)' 
                         --    when A.formcellid like '$formID$.%10B.%' then '(B)'
                         --     when A.formcellid like '$formID$.%10C.%' then '(C)' 
                         --     when A.formcellid like '$formID$.%10E.%' then '(E)'
                         --     when A.formcellid like '$formID$.%10F.%' then '(F)' 
                         --     when A.formcellid like '$formID$.%10G.%' then '(G)'
                         --     when A.formcellid like '$formID$.%10H.%' then '(H)' 
                         --     when A.formcellid like '$formID$.%10I.%' then '(I)' 
                         --     else '' end  
'(' + SUBSTRING(A.formcellid, $Ordering$,1) + ')' Ordering  FROM 
(
SELECT 	s6.formid,
 s6.programid,s6.agencyid,max(S6.ForCYMonth) MAXFORCYMONTH,  max(S6.ONCYMONTH) MAXONCYMONTH,S6.submissiontypeid,
	TF.FormCellId,TF.ROWDESCRIPTION ,
                        /*case when TF.formcellid like '$formID$.%10A.%' then '(A)' 
                              when TF.formcellid like '$formID$.%10B.%' then '(B)'
                              when TF.formcellid like '$formID$.%10C.%' then '(C)' 
                              when TF.formcellid like '$formID$.%10E.%' then '(E)'
                              when TF.formcellid like '$formID$.%10F.%' then '(F)' 
                              when TF.formcellid like '$formID$.%10G.%' then '(G)'
                              when TF.formcellid like '$formID$.%10H.%' then '(H)' 
                              when TF.formcellid like '$formID$.%10I.%' then '(I)' 
                              else '' end */
        '(' + SUBSTRING(TF.formcellid, $Ordering$,1) + ')' Ordering 
		FROM 
--TSubmission S1 INNER JOIN TSUBMISSIONTYPE ST ON S1.SUBMISSIONTYPEID = ST.SUBMISSIONTYPEID 	
--INNER JOIN @TMaxRevision S6 ON S1.AgencyId = S6.AgencyId   AND S1.ForCYMonth = S6.ForCYMonth AND S1.OnCYMonth = S6.OnCYMonth 
--AND S1.SubmissionTypeId = S6.SubmissionTypeId AND S1.Revision = S6.Revision 
--and S1.submissionid = S6.submissionid 
@TMaxRevision S6 INNER JOIN TFORMCELL TF ON TF.FORMID=S6.FORMID AND TF.VERSION=S6.VERSION 		 
INNER JOIN TAgency A ON S6.AgencyId = A.AgencyId 
INNER JOIN TState S ON A.StateId = S.StateId 			
Where TF.COLUMNNUMBER='$ColNumber$' AND TF.ROWNUMBER not in ($Excluding$) and (S6.$P1$) 

and s6.submissionid in (select submissionid from @TMaxRevision nn, (SELECT agencyid, max(wt) wtt from (select AGENCYID, (oncymonth*1000 + SUBMISSIONTYPEWEIGHT*10 + REVISION) WT FROM @TMaxRevision
where ForCYMonth BETWEEN  $CYMonthStart$ and $CYMonthEnd$ and Oncymonth between $CYMonthStart$ and $OnCYMonth$) qq group by agencyid
) mm where nn.agencyid = mm.agencyid and (nn.oncymonth*1000 + nn.SUBMISSIONTYPEWEIGHT*10 + nn.REVISION)=mm.wtt)

GROUP BY TF.FORMCELLID,  TF.ROWDESCRIPTION,s6.formid,s6.programid,s6.agencyid,s6.submissiontypeid 
) A  
INNER JOIN TSubmission S2 ON A.MAXFORCYMONTH=S2.FORCYMONTH AND A.MAXONCYMONTH=S2.ONCYMONTH AND 
A.AGENCYID=S2.AGENCYID AND A.PROGRAMID=S2.PROGRAMID and A.submissiontypeid  = S2.submissiontypeid and A.formid=S2.formid 
Where S2.Statusid = 'P'
GROUP BY  A.programid,A.formid,A.agencyid,A.submissiontypeid,A.MAXFORCYMONTH,A.MAXONCYMONTH,A.FormCellId,A.ROWDESCRIPTION ,A.ORDERING 
ORDER BY a.programid,a.agencyid,a.FormCellId

--SELECT * FROM @TMAXREVISION1

SELECT 	   Substring(S6.FORMCELLID, LEN(S6.FORMCELLID)-4,5) as formcellid, S6.Rowdescription,S6.Ordering ,SUM(isnull(SD.CellValue,NULL))  CELLVALUE
		FROM 
TSubmission$formID$ S1 INNER JOIN @TMaxRevision1 S6 
		ON S1.AgencyId = S6.AgencyId   AND S1.ForCYMonth = S6.ForCYMonth AND S1.OnCYMonth = S6.OnCYMonth 
		AND   S1.programid = S6.programid and s1.revision=s6.revision and s1.formid=s6.formid and 
s1.submissiontypeid = s6.submissiontypeid  
		 LEFT JOIN TSubmissionData SD 
		ON Substring(S6.FORMCELLID, LEN(S6.FORMCELLID)-4,5) = Substring(SD.FORMCELLID, LEN(SD.FORMCELLID)-4,5) AND S1.SUBMISSIONID = SD.SUBMISSIONID 
		--INNER JOIN TAgency A ON S6.AgencyId = A.AgencyId 
		--INNER JOIN TState S ON A.StateId = S.StateId 			
	 where (S1.$P1$) 
         GROUP BY  Substring(S6.FORMCELLID, LEN(S6.FORMCELLID)-4,5),S6.Rowdescription,S6.Ordering 

");

			sql.Replace("$timeStr$",timeStr);
			sql.Replace("$CYMonthStart$",CYMonthStart);
			sql.Replace("$CYMonthEnd$",CYMonthEnd);
			sql.Replace("$formID$",formID);
			sql.Replace("$Ordering$",Ordering);
			sql.Replace("$ColNumber$",ColNumber);
			sql.Replace("$Excluding$",Excluding);
			if (WorksheetName == "US") sql.Replace("$LocationSQL$","");
			else sql.Replace("$LocationSQL$"," AND S.RegionId = " + regionId);
			sql.Replace("$P1$",ProgramId);
			
			if (ProgramId == "ProgramId = 'WIC-EBT'")
			sql.Replace("$OnCYMonth$", Oncymonth);
			else sql.Replace("$OnCYMonth$", OnCYMonthEnd);
			
			return sql.ToString();
		
		}

		private string GetSqlAgencyIds(string timeStr, string location, string CYMonthStart,string CYMonthEnd, string ProgramId)
		{						
			StringBuilder sqlAgencyId = new StringBuilder(@"SELECT APFW.AGENCYID,APFW.FORMID,APFW.PROGRAMID
                           FROM TAgency_Program_FormWhen APFW 
                                INNER JOIN TAgency A 
                                           ON APFW.AgencyId = A.AgencyId
				                           AND APFW.FormId = '$formID$' 
                                           AND APFW.$ProgramId$ --(APFW.ProgramId = 'WIC-INF' OR APFW.PROGRAMID = 'WIC')
				                           AND APFW.CYMonthStart <= $CYMonthEnd$
									       AND APFW.CYMonthEnd >= $CYMonthStart$
				                 INNER JOIN TState S 
                                           ON A.StateId = S.StateId  WHERE  $LocationSQL$
                          order by APFW.AGENCYID ");

			sqlAgencyId.Replace("$CYMonthStart$",CYMonthStart);
			sqlAgencyId.Replace("$CYMonthEnd$",CYMonthEnd);
            sqlAgencyId.Replace("$ProgramId$",ProgramId);
			sqlAgencyId.Replace("$formID$",formID);
			if (location == "")
				sqlAgencyId.Replace("$LocationSQL$","");
			else if (Convert.ToInt32(location) > 0)
				sqlAgencyId.Replace("$LocationSQL$"," S.StateId = " + location.ToString());
			else if (Convert.ToInt32(location) < 0)
				sqlAgencyId.Replace("$LocationSQL$"," S.RegionId = " + location.ToString());
			
			return sqlAgencyId.ToString();
		}

		private string GetcheckSubmissionid(string timeStr, string location, string CYMonthStart,string CYMonthEnd, string ProgramId,string OnCYMonthStart,string OnCYMonthEnd,string Oncymonth)
		{						
			StringBuilder sqlAgencyId = new StringBuilder(@"SELECT top 1 T2.SUBMISSIONID,T1.FORMID,
T1.Agencyid,T1.programid,T1.CymonthStart FORCYMONTH ,T1.CymonthEnd ONCYMONTH
from TAgency_Program_Formwhen T1 left join Tsubmission$formID$ T2 
on T1.AgencyId=T2.AgencyId and T1.formid=T2.formid and T1.programid=T2.programid 
and T2.forcymonth between $CYMonthStart$ and $CYMonthEnd$ 
and T2.oncymonth between $OnCYMonthStart$ and $OnCYMonthEnd$  and T2.statusid = 'P' 
where T1.agencyid = $LocationSQL$ and T1.$ProgramId$ and T1.FormId ='$formID$' 
and (T2.submissionid is null or T2.submissionid is not null)
");

			sqlAgencyId.Replace("$CYMonthStart$",CYMonthStart);
			sqlAgencyId.Replace("$CYMonthEnd$",CYMonthEnd);
			sqlAgencyId.Replace("$OnCYMonthStart$",CYMonthStart);			
			sqlAgencyId.Replace("$ProgramId$",ProgramId);
			sqlAgencyId.Replace("$formID$",formID);

			if (ProgramId == "ProgramId = 'WIC-EBT'") 
				sqlAgencyId.Replace("$OnCYMonthEnd$", Oncymonth);
			else sqlAgencyId.Replace("$OnCYMonthEnd$", OnCYMonthEnd);

					
			sqlAgencyId.Replace("$LocationSQL$","'" + location.ToString() + "'");
			
			return sqlAgencyId.ToString();
		}

		//to populate zeroes for the agencyid not having any submission
		/*private string GetnoSubmissionid(string timeStr, string location, string CYMonthStart,string CYMonthEnd,string ProgramId)
		{						
			StringBuilder sqlAgencyId = new StringBuilder(@"select A1.AGENCYID,A1.LOC LetterofCreditNumber,A1.AgencyName,A1.StateName,T2.rowdescription,case when T2.formcellid like '269S.%10A.%' then '(A)' 
                              when T2.formcellid like '269S.%10B.%' then '(B)'
                              when T2.formcellid like '269S.%10C.%' then '(C)' 
                              when T2.formcellid like '269S.%10E.%' then '(E)'
                              when T2.formcellid like '269S.%10F.%' then '(F)' 
                              when T2.formcellid like '269S.%10G.%' then '(G)'
                              when T2.formcellid like '269S.%10H.%' then '(H)' 
                              when T2.formcellid like '269S.%10I.%' then '(I)' 
                              else '' end Ordering , 0 Cellvalue, '' MaxSubmissionWeight, '' ONYEAR  from 
(Select distinct top 1 
T1.SUBMISSIONID,T2.FORMID,T2.AGENCYID AGENCYID,T2.PROGRAMID,T2.CymonthStart FORCYMONTH ,T2.CymonthEnd ONCYMONTH,T1.VERSION,
T1.SUBMISSIONTYPEID,T1.REVISION,T1.FORMCELLID,IsNull(T1.CELLVALUE  ,0.00) CELLVALUE,        
LOC.LetterofCreditNumber LOC, A.NAME AgencyName,  S.NAME Statename, T1.STATEID, T1.REGIONID 
from DBO.FGETRECENTSUBMISSION('269S', $CYMonthStart$,$CYMonthEnd$) T1
RIGHT JOIN TAGency_Program_FormWhen T2 On T1.PROGRAMID = T2.PROGRAMID AND T1.FORMID = T2.FORMID AND T1.AGENCYID = T2.AGENCYID 
inner join TAgency A on T2.AgencyId = A.AgencyId  AND T2.FormId = '269s' 
AND (T2.$P1$) AND T2.CYMonthStart <= $CYMonthEnd$ AND T2.CYMonthEnd >= $CYMonthStart$ 

LEFT JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId
                                                  AND (LOC.$P1$)
                                                 AND T2.CymonthStart BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd
INNER JOIN TSTATE S ON A.StateId = S.StateId  
where T2.AgencyId = $LocationSQL$  
and (T1.Submissionid is null or T1.SubmissionId is not null)) A1
right join Tformcell T2 
on A1.formid = T2.formid 
where T2.formid = '269S' and T2.columnnumber = '3' and T2.rownumber <> '10D'");
			sqlAgencyId.Replace("$CYMonthStart$",CYMonthStart);
			sqlAgencyId.Replace("$CYMonthEnd$",CYMonthEnd);					
			sqlAgencyId.Replace("$LocationSQL$","'" + location.ToString() + "'");
			sqlAgencyId.Replace("$P1$",ProgramId);						
			return sqlAgencyId.ToString();		
		}*/
//To populate zeroes for the agencyid not having any submission
		private string GetnoSubmissionid(string timeStr, string location, string CYMonthStart,string CYMonthEnd,string ProgramId)
		{
			StringBuilder sqlAgencyId = new StringBuilder(@"select A1.AGENCYID,A1.LOC LetterofCreditNumber,A1.AgencyName,A1.StateName,T2.rowdescription,
                         --case when T2.formcellid like '$formID$.%10A.%' then '(A)' 
                         --     when T2.formcellid like '$formID$.%10B.%' then '(B)'
                         --     when T2.formcellid like '$formID$.%10C.%' then '(C)' 
                         --     when T2.formcellid like '$formID$.%10E.%' then '(E)'
                         --     when T2.formcellid like '$formID$.%10F.%' then '(F)' 
                         --     when T2.formcellid like '$formID$.%10G.%' then '(G)'
                         --     when T2.formcellid like '$formID$.%10H.%' then '(H)' 
                         --     when T2.formcellid like '$formID$.%10I.%' then '(I)' 
                         --      else '' end 
             '(' + SUBSTRING(T2.formcellid, $Ordering$,1) + ')' Ordering, '' Cellvalue, '' MaxSubmissionWeight, '' ONYEAR  from 
(
Select T2.FORMID,LOC.LetterofCreditNumber LOC,T2.AGENCYID AGENCYID,T2.PROGRAMID,T2.CymonthStart FORCYMONTH ,T2.CymonthEnd ONCYMONTH,0 CELLVALUE,        
 A.NAME AgencyName,  S.NAME Statename
from TAGency_Program_FormWhen T2 
inner join  TAgency A on T2.AgencyId = A.AgencyId  AND T2.FormId = '$formID$' 
AND (T2.$P1$) 
LEFT JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId
                                                  AND (LOC.$P1$)
                                                 AND T2.CymonthStart BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd
INNER JOIN TSTATE S ON A.StateId = S.StateId  
where T2.AgencyId = $LocationSQL$ 
) A1
right join Tformcell T2 
on A1.formid = T2.formid 
where T2.formid = '$formID$' and T2.columnnumber = '$ColNumber$' and T2.rownumber not in ($Excluding$)");

			sqlAgencyId.Replace("$LocationSQL$","'" + location.ToString() + "'");
			sqlAgencyId.Replace("$P1$",ProgramId);
			sqlAgencyId.Replace("$formID$",formID);	
			sqlAgencyId.Replace("$Ordering$",Ordering);
			sqlAgencyId.Replace("$ColNumber$",ColNumber);
			sqlAgencyId.Replace("$Excluding$",Excluding);
			return sqlAgencyId.ToString();		
		}

		private void BindData(string timeStr,string locationStr,string WorksheetName, 
			string FYHeader, string Region, string State, string RegionShortname, string regionId,string ProgramId)
		{ 
			dataheader = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, Getheader());
			if (WorksheetName == "US")
			{
				worksheetCount++;
				sheet = createOneSheet(WorksheetName);
				sheet.Name= WorksheetName;

				sheet.Cells[3,1].Value = Region;
				if (this.ProjectIn.IndexOf("INF") >= 0){
					if(formID.Equals("269S"))
					{
						sheet.Cells[3,6].Value = "                WIC INFRASTRUCTURE (SF - 269A SHORT)";
					}
					else 
					{
                         sheet.Cells[3,6].Value = "                WIC INFRASTRUCTURE (SF - " + formID+")";
					}
				}
				else {

					if(formID.Equals("269S"))
					{
						sheet.Cells[3,6].Value = "                WIC EBT (SF - 269A SHORT)";
					}
					else 
					{
						sheet.Cells[3,6].Value = "                WIC EBT (SF - " + formID+")";
					}
					  
				   }
				sheet.Cells[6,4].Value = "";
				sheet.Cells[6,5].Value = "";
				sheet.Cells[2,1].Value = State;
				sheet.Cells[4,6].Value = FYHeader;
				sheet.Cells[1,9].Value = "DATE:";
				sheet.Cells[2,9].Value = "TIME:";			
				sheet.Cells[1,10].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,10].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

				for (int i=9;i<=50;i++) sheet.Cells[i,5].Value = "";//To clear the Quarter column. 
               
				//string ProgramId passes the string "programid = 'wic----'"
				//For showing "Total other"
				sql1 = GetSqlRegion(timeStr, regionId,CYMonthStart, CYMonthEnd, ProgramId,WorksheetName, OnCYMonthEnd, Oncymonth) ;
				dataSRregion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql1);
				
				sheet.Cells[9,3].Value = "Nation";
				sheet.Cells[9,4].Value = "Total";
				if (dataSRregion.Tables[0].Rows.Count > 0)
				{
					for (int i=0;i<countrows;i++)
					{
						sheet.Cells[9+i,6].Value = dataSRregion.Tables[0].Rows[0+i]["RowDescription"];
						if(formID.Equals("425") && i==0)
						{
							sheet.Cells[9+i,7].Value ="";
						}
						else
						{
							sheet.Cells[9+i,7].Value = dataheader.Tables[0].Rows[i]["Ordering"];
						}
						sheet.Cells[9+i,9].Value = dataSRregion.Tables[0].Rows[0+i]["Cellvalue"];
						//A[i] = Convert.ToInt32(dataSRregion.Tables[0].Rows[0+i]["Cellvalue"]); 
					}
				}
				else 
				{
					for (int i=0;i<countrows;i++)
					{
						sheet.Cells[9+i,6].Value = dataheader.Tables[0].Rows[i]["RowDescription"];
						if(formID.Equals("425") && i==0)
						{
							sheet.Cells[9+i,7].Value ="";
						}
						else
						{
							sheet.Cells[9+i,7].Value = dataheader.Tables[0].Rows[i]["Ordering"];
						}
						sheet.Cells[9+i,9].Value = " ";	//dataheader.Tables[0].Rows[i]["Cellvalue"];
						//A[i] = Convert.ToInt32(dataheader.Tables[0].Rows[i]["Cellvalue"]); 					
					}
				}
				
				sheet.Cells[20,1].Value = "Note:";//After clearing up the data in 38, then place the Note there.
				sheet.Cells[20,3].Value =  Note;
				sheet.Cells[21,3].Value =  Note1;

				//Need to remove the text from previous worksheet showing in the US worksheet.
				sheet.Cells[9,1].Value = "";				
				for (int i=10;i<19;i++)
				{
					for (int j=1;j<6;j++)
					{sheet.Cells[i,j].Value = "";}
				}
						
				for (int row=21; row<=150; row++)
					for (int col=1; col<=10; col++)
					{
						sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpAll, SABorderLineStyle.sadgNone);
					}

			}
			else 
			{			
				string sqlAgencyIds = GetSqlAgencyIds(timeStr, locationStr, CYMonthStart,CYMonthEnd, ProgramId);//"(APFW.ProgramId = 'WIC-INF' OR APFW.PROGRAMID = 'WIC')");
				DataSet dataAgencyIds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlAgencyIds);
			
				count = (dataAgencyIds.Tables[0].Rows.Count) * 9;//This gives the total number of AgencyIds.
			
				worksheetCount++;
				sheet = createOneSheet(WorksheetName);
				sheet.Name= WorksheetName;
				// Report Header:
				if (this.ProjectIn.IndexOf("INF") >= 0)
				{
					if(formID.Equals("269S"))
					{
						sheet.Cells[3,6].Value = "                WIC INFRASTRUCTURE (SF - 269A SHORT)";
					}
					else 
					{
						sheet.Cells[3,6].Value = "                WIC INFRASTRUCTURE (SF - " + formID+")";
					}
				}
				else 
				{
				   if(formID.Equals("269S"))
				  {
					 sheet.Cells[3,6].Value = "                WIC EBT (SF - 269A SHORT)";
				  }
				 else 
				 {
					 sheet.Cells[3,6].Value = "                WIC EBT (SF - " + formID+")";
				 }
				}
				if (this.ProjectIn.IndexOf("INF") >= 0){sheet.Cells[6,5].Value = "Status";}
				else {sheet.Cells[6,5].Value = "Qtr";}
				sheet.Cells[3,1].Value = Region;
				sheet.Cells[2,1].Value = State;
				sheet.Cells[4,6].Value = FYHeader;
				sheet.Cells[1,9].Value = "DATE:";
				sheet.Cells[2,9].Value = "TIME:";			
				sheet.Cells[1,10].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,10].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
            
				if (dataAgencyIds.Tables[0].Rows.Count>0)
				{
					for (int i=0;i<dataAgencyIds.Tables[0].Rows.Count;i++)
					{
						string location = dataAgencyIds.Tables[0].Rows[i][0].ToString();
						string sqlsubmission = GetcheckSubmissionid(timeStr, location, CYMonthStart, CYMonthEnd, ProgramId,OnCYMonthStart,OnCYMonthEnd,Oncymonth);//"(t2.ProgramId like 'WIC-INF' or t2.programid = 'wic')") ;
						DataSet Submissionvalue = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlsubmission);

						if (Submissionvalue.Tables[0].Rows[0][0] != DBNull.Value)
						{
							sql = GetSql(timeStr, location,CYMonthStart, CYMonthEnd, ProgramId, OnCYMonthStart, OnCYMonthEnd, Oncymonth);
							dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
							Populateworksheet(dataSR, cntvalue, countrows);
							cntvalue++;
						}
						else 
						{
							sql = GetnoSubmissionid(timeStr,location,CYMonthStart, CYMonthEnd, ProgramId);//"ProgramId like 'WIC-INF'", "ProgramId = 'WIC'") ;
							DataSet datanosubmission = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
							Populateworksheet(datanosubmission ,cntvalue, countrows);
							cntvalue++;
						}
						
					}
					cntvalue = 0;
				}
				//To page break at line 44 when number of Agencyids is more than 4.
				/*if (dataAgencyIds.Tables[0].Rows.Count > 4)
				{d = sheet.Cells.get_Cell("A44");
					sheet.Cells.HPageBreak(d);}*/

				if (Convert.ToInt32(locationStr) > 0)
					sql1 = GetSqlRegion(timeStr, regionId,CYMonthStart, CYMonthEnd, ProgramId,WorksheetName,OnCYMonthEnd, Oncymonth);
				else sql1 = GetSqlRegion(timeStr, locationStr,CYMonthStart, CYMonthEnd, ProgramId,WorksheetName,OnCYMonthEnd, Oncymonth);
				dataSRregion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql1);

				//For showing "Total other"
				if (Convert.ToInt32(locationStr) > 0)
					sheet.Cells[9+count,3].Value = RegionShortname;
				else sheet.Cells[9+count,3].Value = WorksheetName;
				sheet.Cells[9+count,4].Value = "Total";
				if (dataSRregion.Tables[0].Rows.Count > 0)
				{
					for (int i=0;i<countrows;i++)
					{
						sheet.Cells[9+count+i,6].Value = dataSRregion.Tables[0].Rows[0+i]["RowDescription"];
						if(formID.Equals("425") && i==0)
						{
							sheet.Cells[9+count+i,7].Value ="";
						}
						else
						{
							sheet.Cells[9+count+i,7].Value = dataSRregion.Tables[0].Rows[0+i]["Ordering"];
						}
						sheet.Cells[9+count+i,9].Value = dataSRregion.Tables[0].Rows[0+i]["Cellvalue"];
						//A[i] = Convert.ToInt32(dataSRregion.Tables[0].Rows[0+i]["Cellvalue"]);
					}
				}
				else 
				{
					for (int i=0;i<countrows;i++)
					{
						sheet.Cells[9+count+i,6].Value = dataheader.Tables[0].Rows[i]["RowDescription"];
						if(formID.Equals("425") && i==0)
						{
							sheet.Cells[9+count+i,7].Value ="";
						}
						else 
						{
							sheet.Cells[9+count+i,7].Value = dataheader.Tables[0].Rows[i]["Ordering"];
						}
						sheet.Cells[9+count+i,9].Value = " ";	//dataheader.Tables[0].Rows[i]["Cellvalue"];
						//A[i] = Convert.ToInt32(dataheader.Tables[0].Rows[0+i]["Cellvalue"]);
					}
				}
				//Note:
				sheet.Cells[21+count,1].Value = "Note: ";
				sheet.Cells[21+count,3].Value = Note;
				sheet.Cells[22+count,3].Value = Note1;
				
		
				//Pagebreak
			 	int c1 = count;
				//int c2 = countEBT;
				
				c3 = 22 + c1;
				sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,c3,10);
				                
				//Region total all ends here				
				int time = Convert.ToInt32(timeStr);
				
			}
		}
			//if (dataSR.Tables[0].Rows[0][0] != DBNull.Value)
		void Populateworksheet(DataSet ds, int cntvalue, int countrows)
		{               
			for (int i=0;i<countrows;i++)
			{
				if (ds.Tables[0].Rows[0]["LetterofCreditNumber"] != DBNull.Value)//now1
				sheet.Cells[9+(cntvalue*9),1].Value  = ds.Tables[0].Rows[0]["LetterofCreditNumber"];
				sheet.Cells[9+(cntvalue*9),1].Format.Number = "0000";
				sheet.Cells[9+(cntvalue*9),3].Value  = ds.Tables[0].Rows[0]["StateName"];
				sheet.Cells[10+(cntvalue*9),3].Value = ds.Tables[0].Rows[0]["AgencyName"];
				sheet.Cells[11+(cntvalue*9),3].Value = ds.Tables[0].Rows[0]["AgencyId"];
				sheet.Cells[11+(cntvalue*9),3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
				sheet.Cells[11+(cntvalue*9),3].Format.Number = "0000000";
				
				sheet.Cells[9+(cntvalue*9),4].Value  = "FY " + ds.Tables[0].Rows[0]["ONYEAR"];
				if (sheet.Cells[9+(cntvalue*9),4].Value.ToString() == "FY ") sheet.Cells[9+(cntvalue*9),4].Value = "";
				sheet.Cells[9+(cntvalue*9),5].Value  = ds.Tables[0].Rows[0]["MaxSubmissionWeight"];
				sheet.Cells[9+(cntvalue*9),5].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;

				sheet.Cells[9+i+(cntvalue*9),9].Value  = ds.Tables[0].Rows[0+i]["Cellvalue"];
				sheet.Cells[9+i+(cntvalue*9),6].Value  = ds.Tables[0].Rows[0+i]["RowDescription"];
				if(formID.Equals("425") && i==0)
				{
					sheet.Cells[9+i+(cntvalue*9),7].Value ="";
				}
				else
				{
					sheet.Cells[9+i+(cntvalue*9),7].Value  = ds.Tables[0].Rows[0+i]["Ordering"];
				}
				
			}
		}
			
		private string GetRegionName(DataTable dtRegion, string RegionId)
		{
			string RegionName = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					if (dtRegion.Rows[i][0].ToString() == RegionId)
					{
						RegionName = dtRegion.Rows[i][1].ToString();
						break;
					}
				}
			}

			return RegionName;
		}

		private string GetRegionShortName(DataTable dtRegion, string RegionId)
		{
			string Name = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					if (dtRegion.Rows[i][0].ToString() == RegionId)
					{
						Name = dtRegion.Rows[i][2].ToString();
						break;
					}
				}
			}

			return Name;
		}		
			
		private SAWorksheet createOneSheet(string WorksheetName) 
		{
			//if (worksheetCount > 1 ) 
			xlApp.Worksheets[worksheetCount].Copy();		
			SAWorksheet sheet = xlApp.Worksheets[worksheetCount];			
			
			//Need to clear up the whole worksheet in order to show the next region's data for All selection
			//Also need to clear up the formatting and borders from the previous worksheet.
			for (int i=9;i<250;i++)
			{
				for (int j=1;j<11;j++)
				{
					sheet.Cells[i,j].ClearContents();
					sheet.Cells[i,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpAll, SABorderLineStyle.sadgNone);
                    sheet.Cells[i,j].Format.Font.Bold = 0;
					//sheet.Cells[i,j].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaGeneral;
					sheet.Cells.set_RowHeight(i,11.25);				
				}
			}
			//
			if (WorksheetName == "US") sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,38,10);
			//else sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,c3,10);
			sheet.PageSetup.SetPrintTitleRows(6,1);
			sheet.ShowGridlines = 0;
			SetFooter(sheet);
			return sheet; 
		}

		private string GetProjectList()
		{
			string programidsel;
			if (this.ProjectIn.IndexOf("INF") >= 0)
			{				
				programidsel = "ProgramId = 'WIC-INF'";
				return programidsel;
			}
			else 
			{
                programidsel = "ProgramId = 'WIC-EBT'";
				return programidsel;
			}				
		}

		
		public void SetFooter(SAWorksheet sheet)
		{
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only. Not Authorized for Release.";
			sheet.PageSetup.LeftFooter = "&8Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
			sheet.PageSetup.RightFooter = "&8Page &P of &N";
		}
				
		protected override void GetTimeList() 
		{	
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			timeStr = timeIn[0].ToString();
			GrantYear = Convert.ToInt32(timeIn[0].Substring(0,4));
		
			/*if (this.ProjectIn.IndexOf("INF") >= 0)
			FiscalYearDef = Convert.ToString(GrantYear+1);
			else FiscalYearDef = Convert.ToString(GrantYear+6);*/
		}

		protected override void GetLocationList() 
		{		
		}		
	}
}
