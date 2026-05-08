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
	public class NdbFBCI : NdbReport 
	{
		protected string[] timeArray;
		protected string ProgramId,CYMonthStart,CYMonthEnd;	
		protected int locationId, reportyear;		
						
		protected string reportName,reportTemplatePath,WorksheetName;
		object[,] empData1 = new Object[1, 45];
		object[,] empData2 = new Object[1, 45];
		object[,] empData3 = new Object[1, 45];
		object[,] empData4 = new Object[1, 45];
		object[,] empData5 = new Object[1, 45];
		object[,] empData6 = new Object[1, 45];
		object[,] empData7 = new Object[1, 45];
		string[] Programnames = new string[] {"CN-CACFP","CN-SBP","CN-NSLP","CN-SFSP","CSFP","WIC","TEFAP"};		

		int[] StatesNotPartCSFP = new int[] {01,05,09,10,12,13,15,16,23,24,25,34,40,43,44,49,52,51,54,56};
				
		
				
		public NdbFBCI() 
		{
			this.ReportName = "FBCI";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{			
			init();
			//Dataset for list of all states.
			string sql = "SELECT Name,Stateid  FROM TSTATE where stateid < 57 and stateid not in (14,3) order by name,stateid";
			DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

			//Dataset for 1st 7 sheets:
	
			DataSet dataSR1 = getReportData("CN-CACFP",locationId,CYMonthStart,CYMonthEnd);
			DataSet dataSR2 = getReportData("CN-SBP",locationId,CYMonthStart,CYMonthEnd);
			DataSet dataSR3 = getReportData("CN-NSLP",locationId,CYMonthStart,CYMonthEnd);
			DataSet dataSR4 = getReportData("CN-SFSP",locationId,CYMonthStart,CYMonthEnd);
			DataSet dataSR5 = getReportData("CSFP",locationId,CYMonthStart,CYMonthEnd);
			DataSet dataSR6 = getReportData("WIC",locationId,CYMonthStart,CYMonthEnd);
			DataSet dataSR7 = getReportData("TEFAP",locationId,CYMonthStart,CYMonthEnd);
			//end of dataset for 7 sheets

			//////////////////////
			reportName = this.ReportName;
			this.reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".")+"/template/"+this.reportName+".xlsx";
			SAExcelApplication xlApp = new SAExcelApplication();
						
			xlw.Open(reportTemplatePath);
			

			//SAWorksheet sheet = xlApp.Worksheets[1];
	
			for ( int i = 0; i < 45; i++)
				empData1[0,i] = " ";		
			for ( int i = 0; i < 45; i++)
				empData2[0,i] = " ";
			for ( int i = 0; i < 45; i++)
				empData3[0,i] = " ";		
			for ( int i = 0; i < 45; i++)
				empData4[0,i] = " ";
			for ( int i = 0; i < 45; i++)
				empData5[0,i] = " ";		
			for ( int i = 0; i < 45; i++)
				empData6[0,i] = " ";
			for ( int i = 0; i < 45; i++)
				empData7[0,i] = " ";		
			
			
			int count1 = dataSR1.Tables[0].Rows.Count;
			int count2 = dataSR2.Tables[0].Rows.Count;
			int count3 = dataSR3.Tables[0].Rows.Count;
			int count4 = dataSR4.Tables[0].Rows.Count;
			int count5 = dataSR5.Tables[0].Rows.Count;
			int count6 = dataSR6.Tables[0].Rows.Count;
			int count7 = dataSR7.Tables[0].Rows.Count;
			//Data binding
			if (count1 < 1) xlw.set_DataSource("", 65000, empData1); 
			else xlw.set_DataSource("", 65000, dataSR1);
			if (count2 < 1) xlw.set_DataSource("", 65000, empData2); 
			else xlw.set_DataSource("", 65000, dataSR2);
			if (count3 < 1) xlw.set_DataSource("", 65000, empData3); 
			else xlw.set_DataSource("", 65000, dataSR3);
			if (count4 < 1) xlw.set_DataSource("", 65000, empData4); 
			else xlw.set_DataSource("", 65000, dataSR4);
			if (count5 < 1) xlw.set_DataSource("", 65000, empData5); 
			else xlw.set_DataSource("", 65000, dataSR5);
			if (count6 < 1) xlw.set_DataSource("", 65000, empData6); 
			else xlw.set_DataSource("", 65000, dataSR6);
			if (count7 < 1) xlw.set_DataSource("", 65000, empData7); 
			else xlw.set_DataSource("", 65000, dataSR7);

			//Summary sheet state lists
			//xlw.set_DataSource("", 65000, dsState);
			
			//Header
			xlw.set_DataSource("GenerateDate", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));
			xlw.set_DataSource("reportyear", 65000, "Fiscal Year: " +reportyear.ToString());
			//For loop for getting Summary sheet:
			for (int j=1;j<=dsState.Tables[0].Rows.Count;j++) {
				string Name = dsState.Tables[0].Rows[j-1]["Name"].ToString();
				string stateid = dsState.Tables[0].Rows[j-1]["Stateid"].ToString();
				xlw.set_DataSource("S" + j, 65000, Name);

				for (int i = 0; i < Programnames.Length; i++) {
					string ProgramName = Programnames[i];
					DataSet datacheck = getchecksubmission(stateid, ProgramName, CYMonthStart, CYMonthEnd);
					if (datacheck.Tables[0].Rows.Count > 0) {
						if (ProgramName == "CN-CACFP") xlw.set_DataSource("A" + j, 65000, "X");
						else if (ProgramName == "CN-SBP") xlw.set_DataSource("B" + j, 65000, "X");
						else if (ProgramName == "CN-NSLP") xlw.set_DataSource("C" + j, 65000, "X");
						else if (ProgramName == "CN-SFSP") xlw.set_DataSource("D" + j, 65000, "X");
						else if (ProgramName == "CSFP") xlw.set_DataSource("E" + j, 65000, "X");
						else if (ProgramName == "WIC") xlw.set_DataSource("F" + j, 65000, "X");
						else if (ProgramName == "TEFAP") xlw.set_DataSource("G" + j, 65000, "X");
					}
					else {
						switch (ProgramName) {
							case "CN-CACFP": xlw.set_DataSource("A" + j, 65000, ""); break;
							case "CN-SBP": xlw.set_DataSource("B" + j, 65000, ""); break;
							case "CN-NSLP": xlw.set_DataSource("C" + j, 65000, ""); break;
							case "CN-SFSP": xlw.set_DataSource("D" + j, 65000, ""); break;
							case "TEFAP": xlw.set_DataSource("G" + j, 65000, ""); break;
							case "WIC": {
								if (!((stateid == "43") || (stateid == "52")))
									xlw.set_DataSource("F" + j, 65000, "");
								else xlw.set_DataSource("F" + j, 65000, "N/A");
							}
								break;
							case "CSFP": {
								if (returnboolean(stateid) == true)
									xlw.set_DataSource("E" + j, 65000, "");
								else xlw.set_DataSource("E" + j, 65000, "N/A");
							} break;
						}
					}
				}									
			}
     
			string name = Convert.ToString(lookup.GetName(locationId));
			if (locationId > 0) 
			{
					
				string sql1 = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationId;
				DataSet dsregion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql1);
				string RegionId = dsregion.Tables[0].Rows[0][0].ToString();
				string Region = dsregion.Tables[0].Rows[0][1].ToString();
				Region = Region.Replace(" Region", "");
				xlw.set_DataSource("Region", 65000, "Region: ");
				xlw.set_DataSource("Regionname", 65000, Region);
				xlw.set_DataSource("State", 65000, "State: ");
				xlw.set_DataSource("Statename", 65000, name);			
			}
			else if (locationId < 0) 
			{
				xlw.set_DataSource("Region", 65000, "Region: ");
				xlw.set_DataSource("Regionname", 65000, name.Replace(" Region", ""));
				xlw.set_DataSource("State", 65000, "");
				xlw.set_DataSource("Statename", 65000, "");
			}
			else 
			{
				xlw.set_DataSource("Region", 65000, "National");
				xlw.set_DataSource("Regionname", 65000, "");
				xlw.set_DataSource("State", 65000, "");
				xlw.set_DataSource("Statename", 65000, "");
			}

			//SetFooter();
			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);	
			return xlApp;				
		}

		/*private bool returnboolean(string stateid)
		{
			bool returnvalue= true;
			for (int i=0;i<20;i++)
			{
				if (Convert.ToInt32(stateid) == StatesNotPartCSFP[i]) returnvalue=false;
			}
			return returnvalue;

	     }*/
		private bool returnboolean(string stateid)
		{
			bool returnvalue= true;
			foreach (int i in StatesNotPartCSFP)
			{
				if (Convert.ToInt32(stateid) == i) returnvalue=false;
			}
			return returnvalue;

		}

		public void init()
		{
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			reportyear = Convert.ToInt32(timeStr.Substring(0,4));
			CYMonthStart = (reportyear-1) + "10";
			CYMonthEnd = reportyear + "09";

			//Location
			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			locationId = Convert.ToInt32(locationStr);			

		}

		private DataSet getReportData(string programid,int location,string CYMonthStart,string CYMonthEnd)
		{
			StringBuilder sql = new StringBuilder(@"
Declare  @Toutput Table
(
RowId	int identity,
submissionid decimal(14,0),
formid varchar(10),
--agencyid varchar(10),
lookupid varchar(30),
Provider_Name varchar(500),
City varchar(500),
State varchar(500),
Amount decimal(19,6),
Type varchar(500)
)

INSERT INTO @Toutput (SubmissionId,formid,lookupid,provider_name,city,state,Amount,Type) 

SELECT T1.Submissionid,T1.Formid,--T1.AGENCYID,
TSDTR.lookupid,MAX(CASE WHEN TSDTR.FORMCELLID = 'FBCI.200510.1.A' THEN TSDTR.CELLVALUE ELSE NULL END) AS Provider_name, 
         MAX(CASE WHEN TSDTR.FORMCELLID = 'FBCI.200510.1.B' THEN TSDTR.CELLVALUE ELSE NULL END) AS City,
         MAX(CASE WHEN TSDTR.FORMCELLID = 'FBCI.200510.1.C' THEN TSDTR.CELLVALUE ELSE NULL END) AS State,
--CASE WHEN CONVERT(VARCHAR(1000),MAX(CASE WHEN TSDR.FORMCELLID = 'FBCI.200610.1.D' THEN TSDR.CELLVALUE ELSE NULL END)) IS NULL THEN '--' ELSE NULL END AS Amount,
--CASE WHEN CONVERT(VARCHAR(1000),MAX(CASE WHEN TSDR.FORMCELLID = 'FBCI.200610.1.D' THEN TSDR.CELLVALUE ELSE NULL END)) IS NULL THEN '--' ELSE 
--CONVERT(VARCHAR(1000),MAX(CASE WHEN TSDR.FORMCELLID = 'FBCI.200610.1.D' THEN TSDR.CELLVALUE ELSE NULL END)) END AS Amount,
MAX(CASE WHEN TSDR.FORMCELLID = 'FBCI.200510.1.D' THEN TSDR.CELLVALUE ELSE NULL END) as Amount,

         MAX(CASE WHEN TSDTR.FORMCELLID = 'FBCI.200510.1.E' THEN TSDTR.CELLVALUE ELSE NULL END) AS Type  
FROM 
(select t3.submissionid,t2.FORMID,t2.AGENCYID,t2.programid,t2.forcymonth,t2.REVISION 
from tsubmissionfbci T3 inner join 
(SELECT FORMID,AGENCYID,programid,forcymonth,MAX(REVISION) REVISION FROM TSUBMISSIONFBCI TS WHERE TS.STATUSID = 'P' 
AND TS.FORMID= 'FBCI' AND TS.PROGRAMID = '$programid$' AND TS.FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$  
AND AGENCYID IN  
(SELECT A.AgencyId FROM TAgency A INNER JOIN TState S 
   ON A.StateId = S.StateId 
   $Location$ 
  -- AND S.stateid  = 04  
)GROUP BY FORMID,AGENCYID,programid,forcymonth) 
T2 
on t3.agencyid=t2.agencyid and t3.formid = t2.formid and t3.programid = t2.programid and t3.forcymonth=t2.forcymonth 
and t3.revision=t2.revision )

/*
(SELECT SUBMISSIONID,FORMID,AGENCYID,MAX(REVISION) MAXREVISION FROM TSUBMISSIONFBCI TS WHERE TS.STATUSID = 'P' 
AND TS.FORMID= 'FBCI' AND TS.PROGRAMID = '$programid$' AND TS.FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$  
AND AGENCYID IN  
(SELECT A.AgencyId FROM TAgency A INNER JOIN TState S 
   ON A.StateId = S.StateId 
   $Location$ 
   --AND S.stateid  = 01 
)GROUP BY SUBMISSIONID,FORMID,AGENCYID) 
*/
T1 
inner join TSUBMISSIONDATATEXTROWFBCI TSDTR 
on T1.submissionid=TSDTR.submissionid and T1.Formid=TSDTR.Formid 
left join TSUBMISSIONDATAROWFBCI TSDR on TSDTR.SUBMISSIONID = TSDR.SUBMISSIONID AND 
TSDTR.LOOKUPID = TSDR.LOOKUPID AND TSDTR.FORMID = TSDR.FORMID  and T1.submissionid=TSDR.submissionid and 
T1.Formid = TSDR.Formid 
GROUP BY T1.Submissionid,T1.Formid, TSDTR.lookupid--,T1.AGENCYId 
ORDER BY Provider_name 

select * from @Toutput
");
			sql.Replace("$CYMonthStart$",CYMonthStart);
			sql.Replace("$CYMonthEnd$",CYMonthEnd);
			sql.Replace("$programid$",programid);
			
			if (location > 0) sql.Replace("$Location$","and S.stateid = " + location);
			else if (location < 0) sql.Replace("$Location$","and S.regionid = " + location);
			else sql.Replace("$Location$","");

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
		}

		private DataSet getchecksubmission(string stateid,string ProgramName,string CYMonthStart,string CYMonthEnd)
		{
			StringBuilder sql = new StringBuilder(@"	
		SELECT T1.Submissionid,T1.Formid 
		FROM 
        (SELECT SUBMISSIONID,FORMID FROM TSUBMISSIONFBCI TS WHERE TS.STATUSID = 'P' 
		AND TS.FORMID= 'FBCI' AND TS.PROGRAMID = '$Program$' AND TS.FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$  
		AND AGENCYID IN  
		(SELECT A.AgencyId FROM TAgency A INNER JOIN TState S 
		ON A.StateId = S.StateId AND S.stateid  in ( $location$ ) 
		)) T1 ");

		sql.Replace("$Program$",ProgramName);
		sql.Replace("$location$",stateid);
		sql.Replace("$CYMonthStart$",CYMonthStart);
		sql.Replace("$CYMonthEnd$",CYMonthEnd);

		return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
		}

				
		
		/*public void SetFooter(SAWorksheet sheet)
		{
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&L&09&B&I&UInternal Use Only. Not Authorized for Release.";
			sheet.PageSetup.LeftFooter = "&8Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
			sheet.PageSetup.RightFooter = "&8Page &P of &N";
		}*/
				
		protected override void GetTimeList() 
		{		
		}

		protected override void GetLocationList() 
		{		
		}		
	}
}
