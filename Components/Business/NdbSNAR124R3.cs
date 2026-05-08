/*
 * SNAR124R3
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAR124R3.cs 2     6/06/13 1:21p Jshi $
 * WIC State Agency Data Quality Analysis Report
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

using System.Collections;

namespace Ndb8.Business {

	public class NdbSNAR124R3: NdbReport {
		protected int cyMonth;	//store selected month
		protected int monthCount;	//count month number
		
		string[] tmpStr;	//store the month list
		protected string locationId;	//code from menu
	
		int sheetNumber;
		int pfy;	//physical year
		string con = NdbConfiguration.ConnectionString;
		bool sum = false;	//region and national total
		
		bool all;		//selected ALL
		
		int pismonth;	//each pisical year start month
		
		
		
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN","DOD"};
		
		
		int countX;		//count month for mean
		int countY;		//for count Closed out month
		decimal	 tot17;		//store total for (17)
		
		decimal tot4;		//store diff for (4)
		decimal tot5;		//store diff for (5)
		decimal tot9;		//store diff for (9)
		decimal tot10;		//store diff for (10)

		DataTable tablepage, tablepage99, tabledata, tabledata99, tablere, tablere99, tableretot;
		DataTable tablere14, tablere1499, tablere14tot, tablere3, tablere399, tablere3tot; 
		
		double [] de = new double [12];		//sotre line26 data
		double [] cop = new double [12];	//store line18e data
		
		
		public NdbSNAR124R3() {
			sheetNumber = 0;
			
		}


		public override SAExcelApplication GenerateWorkBook() {
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR124R3.xlsx",false);
			locationId = LocationIn.Replace(",","");
			long type =0;
			if("X".Equals(locationId))	//selected all
				all= true;
			else 
                type = Convert.ToInt64(locationId);
			pismonth = GetFiMonth(cyMonth);	//get physical year start month
			
			GetMonthList(cyMonth.ToString());
			
			if(all)	
			{
				for (int i = -8; i<= -2; i++) 
					PutData(xlApp,i.ToString(), cyMonth); 
				PutData(xlApp,"0",cyMonth);					//US total
			}
			else if(type == 0)				//US total only
				PutData(xlApp,"0",cyMonth);
			else							//region and state
			{
                PutData(xlApp,locationId, cyMonth);
				PutData(xlApp,"0",cyMonth);
			}
			return xlApp;
		}


		//get physical year start month
		protected int GetFiMonth(int cyMonth) 
		{
			int monthC;
			if(cyMonth > 9999)
			{
				int cy = Convert.ToInt32(cyMonth.ToString().Substring(4));
				if (cy>9)
					monthC = cy-9;
				else 
					monthC = cy+3;
				return lookup.GetCYMonth(cyMonth, 1-monthC);
			}
			else
				return Convert.ToInt32(cyMonth-1 + "10");
			
		}


		

		private void PutData(SAExcelApplication xl, string locationId, int cyMonth) 
		{
			
			if(!locationId.Equals("0"))		//not US TOTAL only
			{
				DataSet dspage = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPage(locationId,cyMonth));	//layout data 
				DataSet dsdata = SqlAccess.ExecuteDataset(con, CommandType.Text, GetData(locationId,cyMonth));	//state data
			
				tablepage = dspage.Tables[0];	//state
				tablepage99 = dspage.Tables[1];	//IND

				int nRowCount = tablepage.Rows.Count;

				if(nRowCount!=0)
				{

					if (Convert.ToInt32(locationId)> 0)
						locationId = (string) tablepage.Rows[0].ItemArray.GetValue(5).ToString();	//get regionid
					DataSet dsredata = SqlAccess.ExecuteDataset(con, CommandType.Text, GetReData(locationId,cyMonth));	//region and US total data 
					DataSet dsre14 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRe14Data(locationId,cyMonth));	//for sum (11) and (13) 
					DataSet dsre3 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRe3Data(locationId,cyMonth));	//for sum (3) and (8)
		
					tabledata = dsdata.Tables[0];
					tabledata99 = dsdata.Tables[1];
			
					tablere = dsredata.Tables[0];
					tablere99 = dsredata.Tables[1];
					tableretot = dsredata.Tables[2];

					tablere14 = dsre14.Tables[0];
					tablere1499 = dsre14.Tables[1];
					tablere14tot = dsre14.Tables[2];

					tablere3 = dsre3.Tables[0];
					tablere399 = dsre3.Tables[1];
					tablere3tot = dsre3.Tables[2];
			
			
				
					int nRowCount99 = tablepage99.Rows.Count; 
					int nRowRe99 = tablere99.Rows.Count; 
				
					for(int index = 0; 	index < nRowCount; index ++)	//state
						PutPage(xl, tablepage, index, 0 , tabledata, null, null);
				 
					sum =true;	//region state total
					PutPage(xl, tablepage, 0, 1 , tablere, tablere14, tablere3);
					sum =false;
				
					for(int index = 0; 	index < nRowCount99; index ++)	//IND
						PutPage(xl, tablepage99, index, 0, tabledata99, null, null);
								
					if(nRowRe99>0)
					{
						sum =true;
						PutPage(xl, tablepage, 0, 199, tablere99, tablere1499, tablere399 );		//region IND total
						PutPage(xl, tablepage, 0, 299, tableretot, tablere14tot, tablere3tot );		//region TOT
						sum =false;
					}
				}
				else
				{
					SAWorksheet sheet = createOneSheet(false);	//not data for this state
					sheet.Cells[6,2].Value = "No data found for the selected state";
				}
			}
			else	//US TOTAL
			{
				DataSet dsredata = SqlAccess.ExecuteDataset(con, CommandType.Text, GetReData(locationId,cyMonth));
				DataSet dsre14 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRe14Data(locationId,cyMonth)); 
				DataSet dsre3 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRe3Data(locationId,cyMonth)); 
				
				tablere = dsredata.Tables[0];
				tablere99 = dsredata.Tables[1];
				tableretot = dsredata.Tables[2];

				tablere14 = dsre14.Tables[0];
				tablere1499 = dsre14.Tables[1];
				tablere14tot = dsre14.Tables[2];

				tablere3 = dsre3.Tables[0];
				tablere399 = dsre3.Tables[1];
				tablere3tot = dsre3.Tables[2];

				sum =true;
				PutPage(xl, null, 0, 399 , tablere, tablere14, tablere3);			//US state total	
				PutPage(xl, null, 0, 499, tablere99, tablere1499, tablere399 );		//US IND total	
				PutPage(xl, null, 0, 599, tableretot, tablere14tot, tablere3tot );	//US total
			}
		} 



		//get agency list for State or Region
		private string GetPage(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT APFW.AgencyId, T.LetterofCreditNumber LOC, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $CYMONTH$ AND CYMonthEnd >= $SM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId 
				LEFT JOIN TLETTEROFCREDIT T ON T.Agencyid = APFW.Agencyid and $CYMONTH$ between T.Cymonthstart and T.Cymonthend and Programid = 'WIC'
				where $LOCATION$"
				+
				@" 
				SELECT APFW.AgencyId, T.LetterofCreditNumber LOC, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $CYMONTH$ AND CYMonthEnd >= $SM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId 
				LEFT JOIN TLETTEROFCREDIT T ON T.Agencyid = APFW.Agencyid and $CYMONTH$ between T.Cymonthstart and T.Cymonthend and Programid = 'WIC'
				where $LOCATION$");	
			
			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			sql.Replace("$SM$", pismonth.ToString());
			if (Convert.ToInt32(locationId)> 0)
				sql.Replace("$LOCATION$","S.STATEID = " + locationId.ToString()); 
			else
				sql.Replace("$LOCATION$","S.REGIONID = " + locationId.ToString()); 
				
			return sql.ToString(); 
		} 
		
	
		private string GetData(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME FROM
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $CM$ AND CYMonthEnd >= $SM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId where $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH BETWEEN $SM$ AND $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MX.ONCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $CM$ AND CYMonthEnd >= $SM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId where $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH BETWEEN $SM$ AND $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH, ONCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.ONCYMONTH = MA.ONCYMONTH AND RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('3', '13', '14', '18e', '26')
				ORDER BY AGENCYID,FORCYMONTH, ONCYMONTH, ROWNUMBER desc, COLUMNNUMBER"
				+
				@" 
				SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME FROM
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $CM$ AND CYMonthEnd >= $SM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId where $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH BETWEEN $SM$ AND $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MX.ONCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $CM$ AND CYMonthEnd >= $SM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId where $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH BETWEEN $SM$ AND $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH, ONCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.ONCYMONTH = MA.ONCYMONTH AND RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('3', '13', '14', '18e', '26')
				ORDER BY AGENCYID,FORCYMONTH, ONCYMONTH, ROWNUMBER desc, COLUMNNUMBER"); 
			
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			if (Convert.ToInt32(locationId)> 0)
				sql.Replace("$LOCATION$","S.STATEID = " + locationId.ToString()); 
			else
				sql.Replace("$LOCATION$","S.REGIONID = " + locationId.ToString()); 
		
			return sql.ToString();
		} 

		
		private string GetReData(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
				(SELECT FORCYMONTH, ONCYMONTH, FORMCELLID, SUM(CELLVALUE) CELLVALUE FROM 
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(SELECT RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH BETWEEN $SM$ AND $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MX.ONCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH BETWEEN $SM$ AND $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH, ONCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.ONCYMONTH = MA.ONCYMONTH AND RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID ) TT group by FORMCELLID, FORCYMONTH, ONCYMONTH
				) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('3', '18e')
				ORDER BY FORCYMONTH, ONCYMONTH, ROWNUMBER desc, COLUMNNUMBER"
				+
				@" 
				SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
				(SELECT FORCYMONTH, ONCYMONTH, FORMCELLID, SUM(CELLVALUE) CELLVALUE FROM 
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(SELECT RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH BETWEEN $SM$ AND $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MX.ONCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH BETWEEN $SM$ AND $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH, ONCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.ONCYMONTH = MA.ONCYMONTH AND RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID ) TT group by FORMCELLID, FORCYMONTH, ONCYMONTH
				) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('3', '18e')
				ORDER BY FORCYMONTH, ONCYMONTH, ROWNUMBER desc, COLUMNNUMBER"
				+
				@" 
				SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
				(SELECT FORCYMONTH, ONCYMONTH, FORMCELLID, SUM(CELLVALUE) CELLVALUE FROM 
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(SELECT RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH BETWEEN $SM$ AND $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MX.ONCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH BETWEEN $SM$ AND $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH, ONCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.ONCYMONTH = MA.ONCYMONTH AND RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID ) TT group by FORMCELLID, FORCYMONTH, ONCYMONTH
				) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('3', '18e')
				ORDER BY FORCYMONTH, ONCYMONTH, ROWNUMBER desc, COLUMNNUMBER"
				); 
			
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			if (Convert.ToInt32(locationId)< 0)
				sql.Replace("$LOCATION$","where S.REGIONID = " + locationId.ToString()); 
			else
				sql.Replace("$LOCATION$","");
		
			return sql.ToString();
		} 



		private string GetRe14Data(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT  FD.FORCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
				(SELECT FORCYMONTH, FORMCELLID, SUM(CELLVALUE) CELLVALUE FROM 
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$  AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH between $SM$ and $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId FROM (Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$ ) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH between $SM$ and $CM$) MX GROUP BY AGENCYID, FORCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.WEIGHT = MA.WEIGHT ) SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) TT group by FORMCELLID, FORCYMONTH
				) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID and ROWNUMBER IN('14', '26')
				ORDER BY FORCYMONTH, ROWNUMBER, COLUMNNUMBER"
				+
				@" 
				SELECT  FD.FORCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
				(SELECT FORCYMONTH, FORMCELLID, SUM(CELLVALUE) CELLVALUE FROM 
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$  AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH between $SM$ and $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId FROM (Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$ ) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH between $SM$ and $CM$) MX GROUP BY AGENCYID, FORCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) TT group by FORMCELLID, FORCYMONTH
				) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID and ROWNUMBER IN('14', '26')
				ORDER BY FORCYMONTH, ROWNUMBER, COLUMNNUMBER"
				+
				@" 
				SELECT  FD.FORCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
				(SELECT FORCYMONTH, FORMCELLID, SUM(CELLVALUE) CELLVALUE FROM 
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$  AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH between $SM$ and $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId FROM (Select Agencyid FROM TAgency_Program_FormWhen where Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$ ) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH between $SM$ and $CM$) MX GROUP BY AGENCYID, FORCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) TT group by FORMCELLID, FORCYMONTH
				) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID and ROWNUMBER IN('14', '26')
				ORDER BY FORCYMONTH, ROWNUMBER, COLUMNNUMBER"
				); 
			
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			if (Convert.ToInt32(locationId)< 0)
				sql.Replace("$LOCATION$","where S.REGIONID = " + locationId.ToString()); 
			else
				sql.Replace("$LOCATION$","");
		
			return sql.ToString();
		} 

		
		private string GetRe3Data(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				Select FORCYMONTH, ROWNUMBER, COLUMNNUMBER, SUM(CELLVALUE) CELLVALUE FROM 
				(SELECT BB.* FROM (SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE, FD.AGENCYID,FD.STATE,FD.NAME FROM
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH = $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH = $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH) MA WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('13') ) AA, 
				(SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE, FD.AGENCYID,FD.STATE,FD.NAME FROM
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, (select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH = $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)!='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH = $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('14','18e')
				) BB where AA.FORCYMONTH =BB.FORCYMONTH AND AA.COLUMNNUMBER=BB.COLUMNNUMBER
				AND AA.CELLVALUE ='1' AND AA.AGENCYID=BB.AGENCYID AND AA.STATE =BB.STATE
				AND AA.NAME = BB.NAME ) TT GROUP BY FORCYMONTH, ROWNUMBER, COLUMNNUMBER
				ORDER BY FORCYMONTH, ROWNUMBER, COLUMNNUMBER"
				+
				@" 
				Select FORCYMONTH, ROWNUMBER, COLUMNNUMBER, SUM(CELLVALUE) CELLVALUE FROM 
				(SELECT BB.* FROM (SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE, FD.AGENCYID,FD.STATE,FD.NAME FROM
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH = $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH = $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH) MA WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('13') ) AA, 
				(SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE, FD.AGENCYID,FD.STATE,FD.NAME FROM
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, (select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH = $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where substring(Agencyid,3,2)='99' and Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH = $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('14','18e')
				) BB where AA.FORCYMONTH =BB.FORCYMONTH AND AA.COLUMNNUMBER=BB.COLUMNNUMBER
				AND AA.CELLVALUE ='1' AND AA.AGENCYID=BB.AGENCYID AND AA.STATE =BB.STATE
				AND AA.NAME = BB.NAME ) TT GROUP BY FORCYMONTH, ROWNUMBER, COLUMNNUMBER
				ORDER BY FORCYMONTH, ROWNUMBER, COLUMNNUMBER"
				+
				@" 
				Select FORCYMONTH, ROWNUMBER, COLUMNNUMBER, SUM(CELLVALUE) CELLVALUE FROM 
				(SELECT BB.* FROM (SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE, FD.AGENCYID,FD.STATE,FD.NAME FROM
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, 
				(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH = $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH = $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH) MA WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('13') ) AA, 
				(SELECT  FD.FORCYMONTH,FD.ONCYMONTH, FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE, FD.AGENCYID,FD.STATE,FD.NAME FROM
				(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.FORCYMONTH, SU.ONCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
				TSUBMISSIONDATA798 SD, (select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.FORCYMONTH, RI.ONCYMONTH, RI.WEIGHT FROM 
				(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  TS.ONCYMONTH,
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS,  (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID AND FORCYMONTH = $CM$ )RI, 
				(select MX.AGENCYID, MX.FORCYMONTH, MAX(WEIGHT) WEIGHT FROM
				(SELECT   TS.AGENCYID, TS.SUBMISSIONID, TS.FORCYMONTH ,  TS.ONCYMONTH, 
				(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*100+10 +REVISION) else (ONCYMONTH*100+REVISION) end) weight
				FROM TSUBMISSION798 TS, (SELECT APFW.AgencyId FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '798' and
				Programid = 'WIC' AND CYMonthStart <= $SM$ AND CYMonthEnd >= $CM$) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId $LOCATION$
				) AG WHERE TS.AGENCYID = AG.AGENCYID 
				AND FORCYMONTH = $CM$)
				MX GROUP BY AGENCYID, FORCYMONTH) MA 
				WHERE RI.AGENCYID = MA.AGENCYID AND RI.FORCYMONTH = MA.FORCYMONTH AND 
				RI.WEIGHT = MA.WEIGHT )SU
				WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
				and ROWNUMBER IN('14','18e')
				) BB where AA.FORCYMONTH =BB.FORCYMONTH AND AA.COLUMNNUMBER=BB.COLUMNNUMBER
				AND AA.CELLVALUE ='1' AND AA.AGENCYID=BB.AGENCYID AND AA.STATE =BB.STATE
				AND AA.NAME = BB.NAME ) TT GROUP BY FORCYMONTH, ROWNUMBER, COLUMNNUMBER
				ORDER BY FORCYMONTH, ROWNUMBER, COLUMNNUMBER"
				); 
			
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$SM$", pismonth.ToString());
			if (Convert.ToInt32(locationId)< 0)
				sql.Replace("$LOCATION$","where S.REGIONID = " + locationId.ToString());
			else
				sql.Replace("$LOCATION$","");
		
			return sql.ToString();
		} 


		private void PutPage(SAExcelApplication xl, DataTable table1, int index, int area, DataTable table2, DataTable table3, DataTable table4) 
		{ 
			
			SAWorksheet sheet = createOneSheet(false);
			if(area ==0)
			{
				try
				{
					sheet.Name = table1.Rows[index].ItemArray.GetValue(4).ToString(); 
				}	
				catch{ sheet.Name = (string) table1.Rows[index].ItemArray.GetValue(0); }

                //CR 2333 - Ignore Letter Of Credit
                string stateLOC = table1.Rows[index].IsNull(1) ? "" : (string)table1.Rows[index].ItemArray.GetValue(1); 
				string IDCODE = (string) table1.Rows[index].ItemArray.GetValue(0); 
				string agencyname = (string) table1.Rows[index].ItemArray.GetValue(3); 

				sheet.Cells[2,1].Value = "AGENCY : " + agencyname;
				sheet.Cells[3,1].Value = "LOC : " + stateLOC;
				sheet.Cells[3,3].Value = "IDCODE : " + IDCODE;
			}
			else if(area ==1)
			{
				try
				{
					sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5))]; 
				}
				catch{ }
				sheet.Cells[2,1].Value = "REGION : " + regionName[8+Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5))];
				sheet.Cells[3,1].Value = " TOTAL STATE AGENCIES";
			}

			else if(area ==199)
			{
				try
				{
					sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5))] + " IDN"; 
				}
				catch{ }
				sheet.Cells[2,1].Value = "REGION : " + regionName[8+Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5))];
				sheet.Cells[3,1].Value = " TOTAL INDIAN TRIBES";
			}
			else if(area ==299)
			{
				try
				{
					sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5))] + " TOT"; 
				}
				catch{ }
				sheet.Cells[2,1].Value = "REGION : " + regionName[8+Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(5))];
				sheet.Cells[3,1].Value = " TOTAL TOTAL & IND. TRIBES";
			}

			else if(area ==399)
			{
				try
				{
					sheet.Name = "US State"; 
				}
				catch{ }
				sheet.Cells[2,1].Value = "NATIONAL TOTAL";
				sheet.Cells[3,1].Value = " TOTAL STATE AGENCIES";
			}
			else if(area ==499)
			{
				try
				{
					sheet.Name = "US IND"; 
				}
				catch{ }
				sheet.Cells[2,1].Value = "NATIONAL TOTAL";
				sheet.Cells[3,1].Value = " TOTAL INDIAN TRIBES";
			}
			else if(area ==599)
			{
				try
				{
					sheet.Name = "US TOT"; 
				}
				catch{ }
				sheet.Cells[2,1].Value = "NATIONAL TOTAL";
				sheet.Cells[3,1].Value = " TOTAL STATES & IND. TRIBES";
			}

			
			sheet.Cells[4,5].Value = "FISCAL YEAR " + pfy;
			sheet.Cells[3,5].Value = "THRU REPORT YEAR/MONTH : " + getMonth(cyMonth.ToString());
			sheet.Cells[1,13].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,13].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
		
			if(area < 1)
				table2.DefaultView.RowFilter = "AgencyId = '" + (string) table1.Rows[index].ItemArray.GetValue(0) + "'";
			
			DataView dv = table2.DefaultView;
			
			foreach (DataRowView row in dv)//loop starts here
			{
				string cymonth = row[0].ToString();
				string onmonth = row[1].ToString();
				string rw = row[2].ToString();
				string col = row[3].ToString();
				double cellvalue = Convert.ToDouble(row[4]);
				
				for(int k =0; k< monthCount; k++)
				{
					string mth = tmpStr[k];
					if(mth.Equals(cymonth)
						&&mth.Equals(onmonth)
						&&rw.Equals("3")&&col.Equals((k+1).ToString()))		//(1)
							sheet.Cells[11+k,2].Value = cellvalue;
						
					if(mth.Equals(cymonth)
						&&mth.Equals(onmonth)
						&&rw.Equals("3")&&col.Equals(k.ToString()))		//(2)
							sheet.Cells[10+k,3].Value = cellvalue;
							
					if(mth.Equals(cymonth)
						&&mth.Equals(onmonth)
						&&rw.Equals("18e")&&col.Equals((k+1).ToString()))		//(6)
							sheet.Cells[11+k,9].Value = cellvalue;
							
					if(mth.Equals(cymonth)
						&&mth.Equals(onmonth)
						&&rw.Equals("18e")&&col.Equals(k.ToString()))		//(7)
							sheet.Cells[10+k,10].Value = cellvalue;

					if(tmpStr[monthCount-1].Equals(cymonth)
						&&rw.Equals("14")&&col.Equals((k+1).ToString()))		//(11)
							sheet.Cells[33+k, 2].Value = cellvalue;
					
					if(tmpStr[monthCount-1].Equals(cymonth)					//store line18e data
						&&rw.Equals("18e")&&col.Equals((k+1).ToString()))		
							cop[k] = cellvalue;
					
					if(tmpStr[monthCount-1].Equals(cymonth)
						&&rw.Equals("13")&&col.Equals((k+1).ToString())&&cellvalue.ToString().Equals("1"))
					{
						sheet.Cells[11+k, 4].Value = sheet.Cells[33+k, 2].Value;		//(3)
						sheet.Cells[11+k, 11].Value = cop[k];						//(8)
						if(countY< k)
							countY = k;
					}
					//has a problem in here 

					if(pfy<=2009)
					{
						if(mth.Equals(cymonth)
							&&rw.Equals("26"))
						{
							de[k] = cellvalue;
						}
					}
					else 
					{

						if(tmpStr[monthCount-1].Equals(cymonth)
							&&rw.Equals("26")&&col.Equals((k+1).ToString()))						
						{
																			
							sheet.Cells[33+k, 4].Value = cellvalue;
						
						
						}               //store line 26 data
					}
						
				}	//end FOR
				
				if(tmpStr[monthCount-1].Equals(cymonth)
					&&lookup.GetCYMonth(Convert.ToInt32(tmpStr[monthCount-1]), 1).ToString().Equals(onmonth)
					&&rw.Equals("3")&&col.Equals(monthCount.ToString()))		//last (2)
						sheet.Cells[10+monthCount, 3].Value = cellvalue;
				
				if(tmpStr[monthCount-1].Equals(cymonth)
					&&lookup.GetCYMonth(Convert.ToInt32(tmpStr[monthCount-1]), 1).ToString().Equals(onmonth)
					&&rw.Equals("18e")&&col.Equals(monthCount.ToString()))		//last (7)
						sheet.Cells[10+monthCount, 10].Value = cellvalue;
				
				if(sheet.Cells[33,2].Value!=null)
				{
					if(pfy<=2009) 
					{

						for(int k =0; k<monthCount-1; k++)				//(13)
						{
						
							sheet.Cells[34+k,4].Value = de[k+1]-de[k];
						}					
						sheet.Cells[33,4].Value = de[0];
					}
				}

			}//end of loop

			

			de = new double [12];	//reset
			cop = new double [12]; 

			if(sum)	//for regiona and US total
			{
				
				DataView dv2 = table3.DefaultView;
				foreach (DataRowView row in dv2)//loop starts here
				{
					string cymonth = row[0].ToString();
					string rw = row[1].ToString();
					string col = row[2].ToString();
					double cellvalue = Convert.ToDouble(row[3]);
				
					for(int k =0; k< monthCount; k++)
					{
						string mth = tmpStr[k];
						if(tmpStr[monthCount-1].Equals(cymonth)
							&&rw.Equals("14")&&col.Equals((k+1).ToString()))		//(11)
								sheet.Cells[33+k, 2].Value = cellvalue;
					
						if(pfy<=2009)
						{
							if(mth.Equals(cymonth)
								&&rw.Equals("26"))
							{
								de[k] = cellvalue;
							}
						}
						else 
						{

							if(tmpStr[monthCount-1].Equals(cymonth)
								&&rw.Equals("26")&&col.Equals((k+1).ToString()))						
							{
																			
								sheet.Cells[33+k, 4].Value = cellvalue;
						
						
							}               //store line 26 data
						}
					}
					
					if(sheet.Cells[33,2].Value!=null)
					{
						if(pfy<=2009)
						{
							for(int k =0; k<monthCount-1; k++)		//(13)
							{							
							
							    sheet.Cells[34+k,4].Value = de[k+1]-de[k];							
							}
						
							sheet.Cells[33,4].Value = de[0];
						}
					}

				}//end of loop

				DataView dv3 = table4.DefaultView;
				foreach (DataRowView row in dv3)//loop starts here
				{
					string cymonth = row[0].ToString();
					string rw = row[1].ToString();
					string col = row[2].ToString();
					double cellvalue = Convert.ToDouble(row[3]);
				
					for(int k =0; k< monthCount; k++)
					{
						string mth = tmpStr[k];
						if(tmpStr[monthCount-1].Equals(cymonth)
							&&rw.Equals("14")&&col.Equals((k+1).ToString()))		//(3)
								sheet.Cells[11+k, 4].Value = cellvalue;
					
						if(tmpStr[monthCount-1].Equals(cymonth)
							&&rw.Equals("18e")&&col.Equals((k+1).ToString()))		//(8)
						{
							sheet.Cells[11+k, 11].Value = cellvalue;
							if(countY< k)
								countY =k;
						}
					}
				}//end of loop
					
			} 

			
			for(int s =11; s<23; s++)
			{
                if (sheet.Cells[23, 2].Value.ToString().Equals(""))
                    sheet.Cells[23, 2].Value = 0;
                if (sheet.Cells[23, 3].Value.ToString().Equals(""))
                    sheet.Cells[23, 3].Value = 0;
                if (sheet.Cells[23, 4].Value.ToString().Equals(""))
                    sheet.Cells[23, 4].Value = 0;
                if (sheet.Cells[23, 9].Value.ToString().Equals(""))
                    sheet.Cells[23, 9].Value = 0;
                if (sheet.Cells[23, 10].Value.ToString().Equals(""))
                    sheet.Cells[23, 10].Value = 0;
                if (sheet.Cells[23, 11].Value.ToString().Equals(""))
                    sheet.Cells[23, 11].Value = 0;

                if (sheet.Cells[s, 2].Value != null && !sheet.Cells[s, 2].Value.ToString().Equals(""))
                    sheet.Cells[23, 2].Value = Convert.ToDecimal(sheet.Cells[23, 2].Value) + Convert.ToDecimal(sheet.Cells[s, 2].Value);

                if (sheet.Cells[s, 3].Value != null && !sheet.Cells[s, 3].Value.ToString().Equals(""))
					sheet.Cells[23,3].Value = Convert.ToDecimal(sheet.Cells[23,3].Value) + Convert.ToDecimal(sheet.Cells[s,3].Value);

                if (sheet.Cells[s, 4].Value != null && !sheet.Cells[s, 4].Value.ToString().Equals(""))
					sheet.Cells[23,4].Value = Convert.ToDecimal(sheet.Cells[23,4].Value) + Convert.ToDecimal(sheet.Cells[s,4].Value);

                if (sheet.Cells[s, 9].Value != null && !sheet.Cells[s, 9].Value.ToString().Equals(""))
					sheet.Cells[23,9].Value = Convert.ToDecimal(sheet.Cells[23,9].Value) + Convert.ToDecimal(sheet.Cells[s,9].Value);

                if (sheet.Cells[s, 10].Value != null && !sheet.Cells[s, 10].Value.ToString().Equals(""))
					sheet.Cells[23,10].Value = Convert.ToDecimal(sheet.Cells[23,10].Value) + Convert.ToDecimal(sheet.Cells[s,10].Value);

                if (sheet.Cells[s, 11].Value != null && !sheet.Cells[s, 11].Value.ToString().Equals(""))
					sheet.Cells[23,11].Value = Convert.ToDecimal(sheet.Cells[23,11].Value) + Convert.ToDecimal(sheet.Cells[s,11].Value);
			}

			for(int s =33; s<45; s++)
			{
                if (sheet.Cells[45, 2].Value.ToString().Equals(""))
                    sheet.Cells[45, 2].Value = 0;
                if (sheet.Cells[45, 4].Value.ToString().Equals(""))
                    sheet.Cells[45, 4].Value = 0;
                if (sheet.Cells[s, 2].Value != null && !sheet.Cells[s, 2].Value.ToString().Equals(""))
					sheet.Cells[45,2].Value = Convert.ToDecimal(sheet.Cells[45,2].Value) + Convert.ToDecimal(sheet.Cells[s,2].Value);

                if (sheet.Cells[s, 4].Value != null && !sheet.Cells[s, 4].Value.ToString().Equals(""))
					sheet.Cells[45,4].Value = Convert.ToDecimal(sheet.Cells[45,4].Value) + Convert.ToDecimal(sheet.Cells[s,4].Value);
				
				
				
			}
			
			if(sheet.Cells[33,2].Value!=null)
				countX =monthCount;
			else
				countX =monthCount-1;
			sheet.Cells[24, 2].Value = Convert.ToDecimal(sheet.Cells[23,2].Value)/countX;
			if(countX==12&&sheet.Cells[22,3].Value!=null)
				sheet.Cells[24, 3].Value = Convert.ToDecimal(sheet.Cells[23,3].Value)/countX;
			else if(countX==1)
				sheet.Cells[24, 3].Value = null;
			else 
				sheet.Cells[24, 3].Value = Convert.ToDecimal(sheet.Cells[23,3].Value)/(countX-1);
			if(sheet.Cells[23,4].Value!=null)
				sheet.Cells[24, 4].Value = Convert.ToDecimal(sheet.Cells[23,4].Value)/(countY+1);
			
			sheet.Cells[24, 9].Value = Convert.ToDecimal(sheet.Cells[23,9].Value)/countX;
			if(countX ==12&&sheet.Cells[22,10].Value!=null)
				sheet.Cells[24, 10].Value = Convert.ToDecimal(sheet.Cells[23,10].Value)/countX;
			else if(countX==1)
				sheet.Cells[24, 10].Value = null;
			else 
				sheet.Cells[24, 10].Value = Convert.ToDecimal(sheet.Cells[23,10].Value)/(countX-1);
			if(sheet.Cells[23,11].Value!=null)
				sheet.Cells[24, 11].Value = Convert.ToDecimal(sheet.Cells[23,11].Value)/(countY+1);
            if (sheet.Cells[45, 2].Value.ToString().Equals(""))
                sheet.Cells[45, 2].Value = 0;
            if (sheet.Cells[45, 4].Value.ToString().Equals(""))
                sheet.Cells[45, 4].Value = 0;
            if (sheet.Cells[45, 6].Value.ToString().Equals(""))
                sheet.Cells[45, 6].Value = 0;
            
			if(sheet.Cells[45,2].Value!=null)
				sheet.Cells[46, 2].Value = Convert.ToDecimal(sheet.Cells[45,2].Value)/countX;
			if(sheet.Cells[45,4].Value!=null)
				sheet.Cells[46, 4].Value = Convert.ToDecimal(sheet.Cells[45,4].Value)/countX;
			if(sheet.Cells[45,6].Value!=null)
				sheet.Cells[46, 6].Value = Convert.ToDecimal(sheet.Cells[45,6].Value)/countX;

			for(int c =11; c< 23; c++)
			{
                if (sheet.Cells[c, 2].Value.ToString().Equals(""))
                    sheet.Cells[c, 2].Value = 0;
                if (sheet.Cells[c, 3].Value.ToString().Equals(""))
                    sheet.Cells[c, 3].Value = 0;
                if (sheet.Cells[c, 4].Value.ToString().Equals(""))
                    sheet.Cells[c, 4].Value = 0;
                if (sheet.Cells[c, 9].Value.ToString().Equals(""))
                    sheet.Cells[c, 9].Value = 0;
                if (sheet.Cells[c, 10].Value.ToString().Equals(""))
                    sheet.Cells[c, 10].Value = 0;
                if (sheet.Cells[c, 11].Value.ToString().Equals(""))
                    sheet.Cells[c, 11].Value = 0;
				if(sheet.Cells[c,2].Value!=null&&sheet.Cells[c,4].Value!=null&&Convert.ToDecimal(sheet.Cells[c,2].Value)!=0)
				{
                    decimal tt4 = Convert.ToDecimal(sheet.Cells[c,4].Value)-Convert.ToDecimal(sheet.Cells[c,2].Value);
					sheet.Cells[c,5].Value=tt4*100/Convert.ToDecimal(sheet.Cells[c,2].Value);
					if(tt4>0)
						tot4 =tot4 + tt4;
					else 
						tot4 = tot4 -tt4;
				}
				if(sheet.Cells[c,3].Value!=null&&sheet.Cells[c,4].Value!=null&&Convert.ToDecimal(sheet.Cells[c,3].Value)!=0)
				{
                    decimal tt5 = Convert.ToDecimal(sheet.Cells[c,4].Value)-Convert.ToDecimal(sheet.Cells[c,3].Value);
					sheet.Cells[c,6].Value=tt5*100/Convert.ToDecimal(sheet.Cells[c,3].Value);
					if(tt5>0)
						tot5 =tot5 + tt5;
					else 
						tot5 = tot5 -tt5;
				}
				if(sheet.Cells[c,9].Value!=null&&sheet.Cells[c,11].Value!=null&&Convert.ToDecimal(sheet.Cells[c,9].Value)!=0)
				{
					decimal tt9 = Convert.ToDecimal(sheet.Cells[c,11].Value)-Convert.ToDecimal(sheet.Cells[c,9].Value);
					sheet.Cells[c,12].Value= tt9*100/Convert.ToDecimal(sheet.Cells[c,9].Value);
					if(tt9>0)
						tot9 =tot9 + tt9;
					else 
						tot9 = tot9 -tt9;
				}
				if(sheet.Cells[c,10].Value!=null&&sheet.Cells[c,11].Value!=null&&Convert.ToDecimal(sheet.Cells[c,10].Value)!=0)
				{
					decimal tt10 = Convert.ToDecimal(sheet.Cells[c,11].Value)-Convert.ToDecimal(sheet.Cells[c,10].Value);
					sheet.Cells[c,13].Value= tt10 *100/Convert.ToDecimal(sheet.Cells[c,10].Value);
					if (tt10> 0)
						tot10 = tot10 + tt10;
					else 
						tot10 = tot10 - tt10;
				}

				if(sheet.Cells[23,2].Value!=null&&sheet.Cells[23,4].Value!=null&&Convert.ToDecimal(sheet.Cells[23,2].Value)!=0)
					sheet.Cells[23,5].Value=tot4*100/Convert.ToDecimal(sheet.Cells[23,2].Value);	//(4) total 30 days
				
				if(sheet.Cells[23,3].Value!=null&&sheet.Cells[23,4].Value!=null&&Convert.ToDecimal(sheet.Cells[23,3].Value)!=0)
					sheet.Cells[23,6].Value=tot5*100/Convert.ToDecimal(sheet.Cells[23,3].Value);	//(5) total 60 days

				if(sheet.Cells[23,9].Value!=null&&sheet.Cells[23,11].Value!=null&&Convert.ToDecimal(sheet.Cells[23,9].Value)!=0)
					sheet.Cells[23,12].Value=tot9*100/Convert.ToDecimal(sheet.Cells[23,9].Value);	//(9) total 30 days

				if(sheet.Cells[23,10].Value!=null&&sheet.Cells[23,11].Value!=null&&Convert.ToDecimal(sheet.Cells[23,10].Value)!=0)
					sheet.Cells[23,13].Value=tot10*100/Convert.ToDecimal(sheet.Cells[23,10].Value);	//(10) total 60 days

				if(sheet.Cells[24,2].Value!=null&&sheet.Cells[24,4].Value!=null&&Convert.ToDecimal(sheet.Cells[24,2].Value)!=0)
				{
					decimal tt4 = Convert.ToDecimal(sheet.Cells[24,4].Value)-Convert.ToDecimal(sheet.Cells[24,2].Value);
					sheet.Cells[24,5].Value=tt4*100/Convert.ToDecimal(sheet.Cells[24,2].Value);		//(4) mean 30 days
				}
                if (sheet.Cells[24, 3].Value.ToString().Equals(""))
                    sheet.Cells[24, 3].Value = 0;
				if(sheet.Cells[24,3].Value!=null&&sheet.Cells[24,4].Value!=null&&Convert.ToDecimal(sheet.Cells[24,3].Value)!=0)
				{
					decimal tt5 = Convert.ToDecimal(sheet.Cells[24,4].Value)-Convert.ToDecimal(sheet.Cells[24,3].Value);
					sheet.Cells[24,6].Value=tt5*100/Convert.ToDecimal(sheet.Cells[24,3].Value);
				}
				if(sheet.Cells[24,9].Value!=null&&sheet.Cells[24,11].Value!=null&&Convert.ToDecimal(sheet.Cells[24,9].Value)!=0)
				{
					decimal tt9 = Convert.ToDecimal(sheet.Cells[24,11].Value)-Convert.ToDecimal(sheet.Cells[24,9].Value);
					sheet.Cells[24,12].Value= tt9*100/Convert.ToDecimal(sheet.Cells[24,9].Value);
				}
                if (sheet.Cells[24, 10].Value.ToString().Equals(""))
                    sheet.Cells[24, 10].Value = 0;
                if (sheet.Cells[24, 11].Value.ToString().Equals(""))
                    sheet.Cells[24, 11].Value = 0;
                if(sheet.Cells[24,10].Value!=null&&sheet.Cells[24,11].Value!=null&&Convert.ToDecimal(sheet.Cells[24,10].Value)!=0)
				{
					decimal tt10 = Convert.ToDecimal(sheet.Cells[24,11].Value)-Convert.ToDecimal(sheet.Cells[24,10].Value);
					sheet.Cells[24,13].Value= tt10 *100/Convert.ToDecimal(sheet.Cells[24,10].Value);
				}


			}

            for (int c = 33; c < 47; c++)
            {
                if (sheet.Cells[c, 2].Value.ToString().Equals(""))
                    sheet.Cells[c, 2].Value = 0;
                if (sheet.Cells[c, 4].Value.ToString().Equals(""))
                    sheet.Cells[c, 4].Value = 0;
                if (sheet.Cells[c, 2].Value != null || sheet.Cells[c, 4].Value != null)
                    sheet.Cells[c, 6].Value = Convert.ToDecimal(sheet.Cells[c, 2].Value) + Convert.ToDecimal(sheet.Cells[c, 4].Value);
            }

			for(int c=33; c<44; c++)
			{
				if(sheet.Cells[c,2].Value!=null&&sheet.Cells[c+1,2].Value!=null&&Convert.ToDecimal(sheet.Cells[c,2].Value)!=0)
					sheet.Cells[c+1,3].Value=(Convert.ToDecimal(sheet.Cells[c+1,2].Value)-Convert.ToDecimal(sheet.Cells[c,2].Value))*100/Convert.ToDecimal(sheet.Cells[c,2].Value);
				if(sheet.Cells[c,4].Value!=null&&sheet.Cells[c+1,4].Value!=null&&Convert.ToDecimal(sheet.Cells[c,4].Value)!=0)
					sheet.Cells[c+1,5].Value=(Convert.ToDecimal(sheet.Cells[c+1,4].Value)-Convert.ToDecimal(sheet.Cells[c,4].Value))*100/Convert.ToDecimal(sheet.Cells[c,4].Value);
				if(sheet.Cells[c,6].Value!=null&&sheet.Cells[c+1,6].Value!=null&&Convert.ToDecimal(sheet.Cells[c,6].Value)!=0)
					sheet.Cells[c+1,7].Value=(Convert.ToDecimal(sheet.Cells[c+1,6].Value)-Convert.ToDecimal(sheet.Cells[c,6].Value))*100/Convert.ToDecimal(sheet.Cells[c,6].Value);
			}

			for(int c=11; c<23; c++)	
			{
				//(17)
				if(sheet.Cells[c,11].Value!=null&&sheet.Cells[c+22,2].Value!=null&&Convert.ToDecimal(sheet.Cells[c,11].Value)!=0)
				{
					sheet.Cells[c+22,10].Value= Convert.ToDecimal(sheet.Cells[c+22,2].Value)/Convert.ToDecimal(sheet.Cells[c,11].Value);
					
					tot17 = tot17 + Convert.ToDecimal(sheet.Cells[c,11].Value);
				}
				else if(sheet.Cells[c,10].Value!=null&&Convert.ToDecimal(sheet.Cells[c,10].Value)!=0)	//CER1347
				{
					tot17 = tot17 + Convert.ToDecimal(sheet.Cells[c,10].Value);
					sheet.Cells[c+22,10].Value= Convert.ToDecimal(sheet.Cells[c+22,2].Value)/Convert.ToDecimal(sheet.Cells[c,10].Value);
				}
				else if(sheet.Cells[c,9].Value!=null&&Convert.ToDecimal(sheet.Cells[c,9].Value)!=0)
				{
					tot17 = tot17 + Convert.ToDecimal(sheet.Cells[c,9].Value);
					sheet.Cells[c+22,10].Value= Convert.ToDecimal(sheet.Cells[c+22,2].Value)/Convert.ToDecimal(sheet.Cells[c,9].Value);
				}
				//(19)
				if(sheet.Cells[c,11].Value!=null&&sheet.Cells[c+22,4].Value!=null&&Convert.ToDecimal(sheet.Cells[c,11].Value)!=0)
				
					sheet.Cells[c+22,12].Value= Convert.ToDecimal(sheet.Cells[c+22,4].Value)/Convert.ToDecimal(sheet.Cells[c,11].Value);
				else if(sheet.Cells[c,10].Value!=null&&Convert.ToDecimal(sheet.Cells[c,10].Value)!=0)
					sheet.Cells[c+22,12].Value= Convert.ToDecimal(sheet.Cells[c+22,4].Value)/Convert.ToDecimal(sheet.Cells[c,10].Value);
				else if(sheet.Cells[c,9].Value!=null&&Convert.ToDecimal(sheet.Cells[c,9].Value)!=0)
					sheet.Cells[c+22,12].Value= Convert.ToDecimal(sheet.Cells[c+22,4].Value)/Convert.ToDecimal(sheet.Cells[c,9].Value);
			}
			
			if(tot17!=0&&sheet.Cells[45,2].Value!=null)
				sheet.Cells[46,10].Value = Convert.ToDecimal(sheet.Cells[45,2].Value)/tot17;	//(17) mean 

			if(tot17!=0&&sheet.Cells[45,4].Value!=null)
				sheet.Cells[46,12].Value = Convert.ToDecimal(sheet.Cells[45,4].Value)/tot17;	//(19) mean

			for(int c=33; c<44; c++)
			{
                if (sheet.Cells[c, 10].Value.ToString().Equals(""))
                    sheet.Cells[c, 10].Value = 0;
                if (sheet.Cells[c, 12].Value.ToString().Equals(""))
                    sheet.Cells[c, 12].Value = 0;
                if (sheet.Cells[c + 1, 10].Value.ToString().Equals(""))
                    sheet.Cells[c + 1, 10].Value = 0;
                if (sheet.Cells[c + 1, 12].Value.ToString().Equals(""))
                    sheet.Cells[c + 1, 12].Value = 0;
                if(sheet.Cells[c,10].Value!=null&&sheet.Cells[c+1,10].Value!=null&&Convert.ToDecimal(sheet.Cells[c,10].Value)!=0)	//(18) 
					sheet.Cells[c+1,11].Value=(Convert.ToDecimal(sheet.Cells[c+1,10].Value)-Convert.ToDecimal(sheet.Cells[c,10].Value))*100/Convert.ToDecimal(sheet.Cells[c,10].Value);
				if(sheet.Cells[c,12].Value!=null&&sheet.Cells[c+1,12].Value!=null&&Convert.ToDecimal(sheet.Cells[c,12].Value)!=0)	//(20) 
					sheet.Cells[c+1,13].Value=(Convert.ToDecimal(sheet.Cells[c+1,12].Value)-Convert.ToDecimal(sheet.Cells[c,12].Value))*100/Convert.ToDecimal(sheet.Cells[c,12].Value);
			}





			countX =0;
			countY=0;
			tot17=0;
			
			tot4=0;
			tot5=0;
			tot9=0;
			tot10=0;

		}

	
		
		//create sheet
		private SAWorksheet createOneSheet(bool IsSummaryPage) 
		{
			if (sheetNumber > 0) 
				xlApp.Worksheets[sheetNumber].Copy(); 
			sheetNumber++; 
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;
			//clear sheet content
			sheet.Cells[6,2].ClearContents();
			for ( int row = 2; row <= 3; row++)  
				for( int col =1; col<= 4; col++)
					sheet.Cells[row,col].ClearContents();
			for ( int row = 11; row <= 24; row++)  
			{
				for( int col = 2; col<= 6; col++)
					sheet.Cells[row,col].ClearContents();
			 	for( int col =9; col<= 13; col++)
					sheet.Cells[row,col].ClearContents();
			}
			for ( int row = 33; row <= 44; row++) 
			{
				for( int col =2; col<= 7; col++)
					sheet.Cells[row,col].ClearContents();
				for( int col =10; col<= 13; col++)
					sheet.Cells[row,col].ClearContents();
			}
			
			for( int col =2; col<= 6; col++)
					sheet.Cells[45,col++].ClearContents();
			for( int col =2; col<= 12; col++)
				sheet.Cells[46,col++].ClearContents();
			
			return sheet; 
		}
	
		
		//get report month list
		protected void GetMonthList(String onMonth) 
		{
			tmpStr = new string[12];
			int cyMonth = Convert.ToInt32(onMonth.Substring(4));
			int cm = Convert.ToInt32(onMonth);
			if (cyMonth>9)
				monthCount = cyMonth-9;
			else 
				monthCount = cyMonth+3;
			this.TimeList= "";
			for(int i= monthCount-1; i > 0; i--)
			{
				int pm = lookup.GetCYMonth(cm, -i);
				this.TimeList = this.TimeList + pm.ToString() + "," ;
			}
			this.TimeList = this.TimeList + onMonth;
			tmpStr = this.TimeList.Split(new Char[] {','});
			return;
		}

	//get print string for oncymonth
		private string getMonth(string Max_OnCYMonth) 
		{
			int onCYMonth = Convert.ToInt32(Max_OnCYMonth==""?"0":Max_OnCYMonth);
			int n = onCYMonth % 100;
			int year = onCYMonth/100;
			return year.ToString() + " " + (new DateTime(1900,n,1)).ToString("MMMM").ToUpper();
		}


		
		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			int cm = Convert.ToInt32(timeIn[0]);
			int pm = lookup.GetCYMonth(cm, -1);
			if(cm > 9999)
                pfy = lookup.GetFiscalYear(cm);
			else
				pfy = cm;
			int pfym = lookup.GetCYMonth(cm, -12);
			this.TimeList = cm.ToString() + "," + pm.ToString() + "," + pfy.ToString() + "," + pfym.ToString();
			this.TimeArray = new int[4] {cm, pm, pfy-1, pfym};
			cyMonth = cm;
			if(cm < 9999)
			{
				int cmm = Convert.ToInt32(cm.ToString() + "09");
				int cutoff = Convert.ToInt32(lookup.GetReportCutOffTime("SNAR124R3", NdbConstant.DB_ANALYSIS).ToString());
				if(cmm > cutoff)
					cyMonth = cutoff;
				else 
					cyMonth = cmm;				
			}

		}

		

		protected override void GetLocationList() {
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
			locationId = locationIn[0].ToString();
		}

	}
}
