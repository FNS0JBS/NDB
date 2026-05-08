/*
 * SNFA019R1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbRAWICEBT.cs 2     6/05/13 2:57p Jshi $
 * WIC SPECIAL PROJECT FULL GRANT (SF-269A SHORT)
 */
using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;


namespace Ndb8.Business 
{

	public class NdbRAWICEBT : NdbReport 
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		
		protected int sheetNumber;
		

		private string sqlTime,OnCYMonthStart,OnCYMonthEnd;//sqlLocation,
		private string  FiscalYearDef,PrevForCYMonthEnd, ForCYMonthEnd, PrevOnCYMonthEnd, ForCYMonthStart;
		int GrantYear,OnFiscalYear;
		bool ndata = false;		//if no data for selected criteria
	
		int it = 0;		//step count
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN"};
		
		public NdbRAWICEBT() 
		{
			this.ReportName = "RAWICEBT";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			FYHeader = "GRANT YEAR " + year ;
			int yearInt = int.Parse(year);
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/RAWICEBT.xls", false);

			string location = this.LocationIn.Split(new Char[]{','})[0];
			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			

			if (this.FiscalYear != "")
			{
				OnFiscalYear = Convert.ToInt32(this.FiscalYear);
				OnCYMonthStart = (OnFiscalYear-1) + "10";
				OnCYMonthEnd = OnFiscalYear + "09";
			}
			else 
			{
				OnFiscalYear = Convert.ToInt32(FiscalYearDef);
				OnCYMonthStart = (OnFiscalYear-1) + "10";
				OnCYMonthEnd = OnFiscalYear + "09";
			}

			if (this.FiscalQuarter != "")
			{
				string Quarter = this.FiscalQuarter;
				string Quarter1 = Quarter.Substring(1,1);
				OnFiscalYear = Convert.ToInt32(this.FiscalYear);
				OnCYMonthStart = (OnFiscalYear-1) + "10";
				ForCYMonthStart = (yearInt-1) + "10";
				
				//Assigning OnCYMonth and PrevOnCYMonth
				switch (Quarter1)
				{
					case "1":	
						OnCYMonthEnd = (OnFiscalYear-1) + "12";
						PrevOnCYMonthEnd = (OnFiscalYear-1) + "09";
						//Oncymonth = OnCYMonthEnd;
						break;
					
					case "2":	
						
						OnCYMonthEnd = (OnFiscalYear) + "03";
						PrevOnCYMonthEnd = (OnFiscalYear-1) + "12";
						//Oncymonth = OnCYMonthEnd;
						break;

					case "3":	
						OnCYMonthEnd = (OnFiscalYear) + "06";
						PrevOnCYMonthEnd = (OnFiscalYear) + "03";
						//Oncymonth = OnCYMonthEnd;
						break;

					case "4":	
						OnCYMonthEnd = (OnFiscalYear) + "09";
						PrevOnCYMonthEnd = (OnFiscalYear) + "06";
						//Oncymonth = OnCYMonthEnd;
						break;

				}
			

				if(OnFiscalYear==GrantYear)
				{
					//ForCYMonthStart = GrantYear+"10";
					switch (Quarter1)
					{
						case "1":	
							ForCYMonthEnd = (GrantYear-1) + "12";
							//PrevForCYMonthEnd = (GrantYear-1) + "09";
							break;

						case"2":
							ForCYMonthEnd = (GrantYear) + "03";
							PrevForCYMonthEnd = (GrantYear-1) + "12";
							break;

						case"3":
							ForCYMonthEnd = (GrantYear) + "06";
							PrevForCYMonthEnd = (GrantYear) + "03";
							break;

						case"4":
							ForCYMonthEnd = (GrantYear) + "09";
							PrevForCYMonthEnd = (GrantYear) + "06";
							break;


					}
				}
				else
				{
					ForCYMonthEnd = (GrantYear) + "09";
					PrevForCYMonthEnd = (GrantYear) + "09";				
				
				}
	
			}
			else
			{
				ForCYMonthStart= (yearInt-1) + "10";
				ForCYMonthEnd = (GrantYear) + "09";
				PrevForCYMonthEnd = (GrantYear) + "06";
				PrevOnCYMonthEnd=(OnFiscalYear) + "06";
			
			
			}
			
			if (location == "X")
			{
				/******************************************
				 ALL - include States, Regions, and US
				*******************************************/
				//
				// Loop through each region and individual states within region
				//
				for (int l = -8; l < -1; l++)
				{
					ShowData(l.ToString(),ForCYMonthStart,ForCYMonthEnd,OnCYMonthEnd,PrevForCYMonthEnd,PrevOnCYMonthEnd);	}
				ShowData("0",ForCYMonthStart,ForCYMonthEnd,OnCYMonthEnd,PrevForCYMonthEnd,PrevOnCYMonthEnd);	//US total
			}
			
			else if (Convert.ToInt32(location) < 0) 
			{
				/**********
				 Region
				***********/


				ShowData(location,ForCYMonthStart,ForCYMonthEnd,OnCYMonthEnd,PrevForCYMonthEnd,PrevOnCYMonthEnd);				
				ShowData("0",ForCYMonthStart,ForCYMonthEnd,OnCYMonthEnd,PrevForCYMonthEnd,PrevOnCYMonthEnd);
				//ShowData(location,cyMonth, syMonth);
				//ShowData("0",cyMonth, syMonth);	//US total
				
			}
			else if (Convert.ToInt32(location) > 0) 
			{
				/**********
				 State
				***********/
				//
				//	Process the selected individual state
				//
				
				//ShowData(location,cyMonth, syMonth);		//State and Regional total only
				//ShowData("0",cyMonth, syMonth);		//US total

				ShowData(location,ForCYMonthStart,ForCYMonthEnd,OnCYMonthEnd,PrevForCYMonthEnd,PrevOnCYMonthEnd); 
				//US total
				ShowData("0",ForCYMonthStart,ForCYMonthEnd,OnCYMonthEnd,PrevForCYMonthEnd,PrevOnCYMonthEnd);
		
			}

	
			return xlApp;
		}

		
		//the data for page format
		private DataSet GetPage(string location, string endForCYmonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT distinct APFW.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '425' and
				Programid = 'RA-WIC-EBT' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId 
				where $LOCATION$");	
			
			sql.Replace("$CYMONTH$", endForCYmonth.ToString()); 
			
			if (Convert.ToInt32(location)> 0)
				sql.Replace("$LOCATION$","S.STATEID = " + location.ToString()); 
			else
				sql.Replace("$LOCATION$","S.REGIONID = " + location.ToString()); 
				
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 
  
		
		//get STATE data
		private DataSet GetData(string location, string stForCYmonth, string endForCYmonth, string endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.CELLVALUE, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME, FD.FORCYMONTH, FD.SUBMISSIONTYPEID, FD.REVISION, FD.ONCYMonth FROM
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH, SU.ONCYMonth, SU.SUBMISSIONTYPEID, SU.REVISION FROM
			TSUBMISSIONDATA425 SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH, RI.OnCYMonth,RI.SUBMISSIONTYPEID, RI.REVISION FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION,
			TS.FORCYMONTH,TS.ONCYMonth FROM TSUBMISSION425 TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'RA-WIC-EBT' AND $EM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='RA-WIC-EBT' AND TS.FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.OnCYmonth between $SM$ and $CM$
			and TS.StatusId = 'P')RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION425 TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'RA-WIC-EBT' AND $EM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = 'RA-WIC-EBT' and TS.OnCYmonth between $SM$ and $CM$ and TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			AND TS.StatusId = 'P') MX GROUP BY AGENCYID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('1') ORDER BY AGENCYID,ROWNUMBER
			");
			if (location == "ALL")
				sql.Replace("$LO$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LO$", " WHERE S.StateId = " + location.ToString());
				
			sql.Replace("$CM$", endOnCYMonth.ToString());
			sql.Replace("$SM$",stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());


				
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}       



		//Get State/Agency FEDERAL SHARE OF EXPENDITURES (Net)
 
		private DataSet GetSTNetData(string AgencyID,string stForCYmonth, string endForCYmonth, string endOnCYMonth,  string preEndForCYmonth, string preEndOnCYMonth)
		{
			StringBuilder sql = new StringBuilder(@"
         select L.cellvalue -isnull(P.cellValue,0) from 
         (
           SELECT  FM.ROWNUMBER, FD.CELLVALUE,FD.AGENCYID, FD.FORCYMONTH, FD.SUBMISSIONTYPEID, FD.REVISION FROM
           (SELECT SU.AGENCYID,SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH,SU.SUBMISSIONTYPEID, SU.REVISION 
             FROM   TSUBMISSIONDATA425 SD, 
             (select RI.AGENCYID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH,RI.SUBMISSIONTYPEID,RI.REVISION 
              FROM 
                     (SELECT  TS.AGENCYID, TS.SUBMISSIONID,  
                              (CASE 
                               when SUBMISSIONTYPEID = 'Close' 
                               then (1000000 +ONCYMONTH*10 + REVISION) 
                                else (ONCYMONTH*10 + REVISION) 
                                end) weight, 
                            SUBMISSIONTYPEID, REVISION, TS.FORCYMONTH 
                      FROM TSUBMISSION425 TS                         
                      WHERE TS.AGENCYID = '$AgencyID$' AND 
                            TS.PROGRAMID='RA-WIC-EBT' AND 
                            TS.FORCYMONTH BETWEEN $SM$ AND $EM$
							AND TS.StatusId = 'P' 
                      )RI, 
                     (select MX.AGENCYID, MAX(WEIGHT) WEIGHT 
                      FROM
                          (SELECT TS.AGENCYID,
                                 (CASE 
                                  when SUBMISSIONTYPEID = 'Close' 
                                  then (1000000 +ONCYMONTH*10 + REVISION)
                                  else (ONCYMONTH*10 + REVISION) 
                                  end) weight
                           FROM TSUBMISSION425 TS                            
                           WHERE TS.AGENCYID = '$AgencyID$' AND 
                                 TS.PROGRAMID = 'RA-WIC-EBT' and 
                                 TS.OnCYmonth between $SM$ and $CM$  and 
                                 TS.FORCYMONTH BETWEEN $SM$ AND $EM$       
								AND TS.StatusId = 'P'                       
                           ) MX 
                      GROUP BY AGENCYID
                     )  MA 
            WHERE RI.AGENCYID = MA.AGENCYID AND 
                   RI.WEIGHT = MA.WEIGHT 
            )SU 
           WHERE SU.SUBMISSIONID =SD.SUBMISSIONID
           )FD, TFORMCELL FM 
      WHERE FM.FORMCELLID = FD.FORMCELLID 
            and Columnnumber IN('1') 
            and  RowNumber='10E'
       ) as L
     left outer join 
      (SELECT  FM.ROWNUMBER, FD.CELLVALUE,FD.AGENCYID, FD.FORCYMONTH, FD.SUBMISSIONTYPEID, FD.REVISION FROM
         (SELECT SU.AGENCYID,SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, 
                 SU.FORCYMONTH,SU.SUBMISSIONTYPEID, SU.REVISION 
          FROM   TSUBMISSIONDATA425 SD, 
                 (select RI.AGENCYID, RI.SUBMISSIONID, RI.WEIGHT,
                         RI.FORCYMONTH,RI.SUBMISSIONTYPEID,RI.REVISION 
                   FROM 
                         (SELECT  TS.AGENCYID, TS.SUBMISSIONID,  
                                  (CASE 
                                   when SUBMISSIONTYPEID = 'Close' 
                                   then (1000000 +ONCYMONTH*10 + REVISION) 
                                   else (ONCYMONTH*10 + REVISION) 
                                   end) weight, 
                                   SUBMISSIONTYPEID, REVISION, TS.FORCYMONTH 
                         FROM TSUBMISSION425 TS                         
                         WHERE TS.AGENCYID = '$AgencyID$' AND 
                               TS.PROGRAMID='RA-WIC-EBT' AND 
                               TS.FORCYMONTH BETWEEN $SM$ AND $PrevEM$
								AND TS.StatusId = 'P' 
                         )RI, 
                        (select MX.AGENCYID, MAX(WEIGHT) WEIGHT 
                         FROM
                              (SELECT TS.AGENCYID,
                                     (CASE 
                                      when SUBMISSIONTYPEID = 'Close' 
                                      then (1000000 +ONCYMONTH*10 + REVISION)
                                      else (ONCYMONTH*10 + REVISION) 
                                      end) weight
                               FROM TSUBMISSION425 TS                            
                               WHERE TS.AGENCYID = '$AgencyID$' AND 
                                     TS.PROGRAMID = 'RA-WIC-EBT' and 
                                     TS.OnCYmonth between $SM$ and $PreCM$ and 
                                     TS.FORCYMONTH BETWEEN $SM$ AND $PrevEM$
									AND TS.StatusId = 'P'
                              ) MX 
                         GROUP BY AGENCYID
                        )  MA 
                 WHERE RI.AGENCYID = MA.AGENCYID AND 
                       RI.WEIGHT = MA.WEIGHT 
               )SU 
            WHERE SU.SUBMISSIONID =SD.SUBMISSIONID
           )FD, TFORMCELL FM 
        WHERE FM.FORMCELLID = FD.FORMCELLID 
              and Columnnumber IN('1') 
               and  RowNumber='10E'
        ) as P
       on P.AgencyID=L.AgencyID ");
	   
			sql.Replace("$SM$",stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());
			sql.Replace("$PrevEM$",preEndForCYmonth.ToString());
			sql.Replace("$CM$",endOnCYMonth.ToString());
			sql.Replace("$PreCM$",preEndOnCYMonth.ToString());
			sql.Replace("$AgencyID$",AgencyID);
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}


		
		//get regional or US total 
		private DataSet GetReData(string location, string stForCYmonth, string endForCYmonth, string endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.CELLVALUE FROM
			(select formcellid, sum(cellvalue) cellvalue from 
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH FROM
			TSUBMISSIONDATA425 SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
			TS.FORCYMONTH FROM TSUBMISSION425 TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'RA-WIC-EBT' AND $EM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='RA-WIC-EBT' AND TS.FORCYMONTH BETWEEN $SM$ AND $EM$ AND TS.ONCYMONTH BETWEEN $SM$ AND $CM$ 
			AND TS.StatusId = 'P')RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION425 TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'RA-WIC-EBT' AND $EM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = 'RA-WIC-EBT'and TS.OnCYmonth between $SM$ and $CM$ AND TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			AND TS.StatusId = 'P') MX GROUP BY AGENCYID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID)
			TT Group by formcellid
			) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('1')
			ORDER BY ROWNUMBER
			");
			
			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			
			sql.Replace("$CM$", endOnCYMonth.ToString());	
			sql.Replace("$SM$",stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  

		private DataSet GetReNetData(string location, string stForCYmonth, string endForCYmonth, string endOnCYMonth, string preEndForCYMonth,string preEndOnCYMonth)
		{
			StringBuilder sql=new StringBuilder(@"
            select L.cellValue - isnull(P.cellValue,0)
            from
                 (SELECT  FM.ROWNUMBER, FD.CELLVALUE FROM
                 (select formcellid, sum(cellvalue) cellvalue from 
                   (SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH 
                    FROM TSUBMISSIONDATA425 SD, 
                         (select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH 
                          FROM 
                              (SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
                                        (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
                                         TS.FORCYMONTH 
                               FROM TSUBMISSION425 TS,  
                                    (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID 
                                     FROM
                                          (Select Agencyid 
                                           FROM TAgency_Program_FormWhen 
                                           where Programid = 'RA-WIC-EBT' AND 
                                                 $CM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                    INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                    INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                    ) AG 
                              WHERE TS.AGENCYID = AG.AGENCYID AND 
                                    TS.PROGRAMID='RA-WIC-EBT' AND 
                                    TS.FORCYMONTH BETWEEN $SM$ AND $EM$
									and TS.StatusId = 'P' 
                                   
                            )RI, 
                       (select MX.AGENCYID, MAX(WEIGHT) WEIGHT 
                         FROM
                               (SELECT   TS.AGENCYID,
                                         (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
                               FROM TSUBMISSION425 TS,  
                                    (SELECT APFW.AgencyId 
                                     FROM
                                          (Select Agencyid 
                                           FROM TAgency_Program_FormWhen 
                                           where Programid = 'RA-WIC-EBT' AND 
                                                 $CM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                          INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                          INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                     ) AG 
                               WHERE TS.AGENCYID = AG.AGENCYID AND 
                                     TS.PROGRAMID = 'RA-WIC-EBT' and 
                                     TS.OnCYMonth between $SM$ and $CM$ and
                                     TS.FORCYMONTH BETWEEN $SM$ AND $EM$ 
									AND TS.StatusId = 'P'                               
                               ) MX 
                          GROUP BY AGENCYID
                          ) MA 
                      WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                 )SU 
                WHERE SU.SUBMISSIONID =SD.SUBMISSIONID
          ) TT Group by formcellid
    ) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
   and Columnnumber IN('1') and  ROWNUMBER='10E'
    ) as L

  left outer join 
    (SELECT  FM.ROWNUMBER, FD.CELLVALUE FROM
                 (select formcellid, sum(cellvalue) cellvalue from 
                   (SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH 
                    FROM TSUBMISSIONDATA425 SD, 
                         (select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH 
                          FROM 
                              (SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
                                        (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
                                         TS.FORCYMONTH 
                               FROM TSUBMISSION425 TS,  
                                    (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID 
                                     FROM
                                          (Select Agencyid 
                                           FROM TAgency_Program_FormWhen 
                                           where Programid = 'RA-WIC-EBT' AND 
                                                 $CM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                    INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                    INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                    ) AG 
                              WHERE TS.AGENCYID = AG.AGENCYID AND 
                                    TS.PROGRAMID='RA-WIC-EBT' AND 
                                    TS.FORCYMONTH BETWEEN $SM$ AND $preEM$
									and TS.StatusId = 'P' 
                                   
                            )RI, 
                       (select MX.AGENCYID, MAX(WEIGHT) WEIGHT 
                         FROM
                               (SELECT   TS.AGENCYID,
                                         (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
                               FROM TSUBMISSION425 TS,  
                                    (SELECT APFW.AgencyId 
                                     FROM
                                          (Select Agencyid 
                                           FROM TAgency_Program_FormWhen 
                                           where Programid = 'RA-WIC-EBT' AND 
                                                 $CM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                          INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                          INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                     ) AG 
                               WHERE TS.AGENCYID = AG.AGENCYID AND 
                                     TS.PROGRAMID = 'RA-WIC-EBT' and 
                                     TS.OnCYMonth between $SM$ and $preCM$ and
                                     TS.FORCYMONTH BETWEEN $SM$ AND $preEM$     
									AND TS.StatusId = 'P'                           
                               ) MX 
                          GROUP BY AGENCYID
                          ) MA 
                      WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                 )SU 
                WHERE SU.SUBMISSIONID =SD.SUBMISSIONID
          ) TT Group by formcellid
    ) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
   and Columnnumber IN('1') and  ROWNUMBER='10E'
    ) as P
 on p.RowNumber=L.RowNumber");

			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());

			sql.Replace("$CM$", endOnCYMonth.ToString());	
			sql.Replace("$SM$",stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());
			
			sql.Replace("$preCM$", preEndOnCYMonth.ToString());			
			sql.Replace("$preEM$", preEndForCYMonth.ToString());

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}


		//show data on pages
		private void ShowData(string location, string ForCYmonth, string endForCYmonth, string endOnCYMonth, string preEndForCYMonth, string preEndOnCYmonth)
		{
			DataSet dspage,ds;
			DataTable table1;
            
			dspage = GetPage(location,endForCYmonth);	
			table1 = dspage.Tables[0];	
			int count = table1.Rows.Count;
			ds = GetData(location, ForCYMonthStart, endForCYmonth, endOnCYMonth);	//state data
			if(!location.Equals("0"))	//not US total
			{
				if(count ==0)	//no agency for report
				{
					SAWorksheet sheet;
					sheet = createOneSheet();
					sheet.Cells[3,2].Value = FYHeader;
					sheet.Cells[1,6].Value = reportDate;
					sheet.Cells[2,6].Value = reportTime;
					if(sheetNumber<2)	//if first page
					{
					
						sheet.Cells[3,1].Value = "There is no data.";
						//sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(location)];
						
						//sheet.Name = regionName[8+Convert.ToInt32(location)];
						for(int j = 0; j< 9; j++)	//clean page 
						{
							sheet.Cells[6+j,4].Value = null;
							sheet.Cells[6+j,5].Value = null;
						}
						
						ndata = true;
					}
					else	//write region name and sheet name
					{
						sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(location)];
					
						sheet.Name = regionName[8+Convert.ToInt32(location)];
					}
					return;
				}
				else 
					ndata = false;
			} 
			if(location.Equals("0") && ndata==true)
			{
				SAWorksheet sheet;
				sheet = createOneSheet();
				
				// Report Header
				sheet.Cells[3,2].Value = FYHeader;
				sheet.Cells[1,6].Value = reportDate;
				sheet.Cells[2,6].Value = reportTime;
				sheet.Cells[2,1].Value = "NATIONAL";
				sheet.Name = "US";
						
			}

			
			if(!ndata)	//if there is data
			{
				SAWorksheet sheet;
				sheet = createOneSheet();
				
				// Report Header
				sheet.Cells[3,2].Value = FYHeader;
				sheet.Cells[1,6].Value = reportDate;
				sheet.Cells[2,6].Value = reportTime;
				DataSet dsre;
				
				if(location.Equals("0"))	//US total
				{
					sheet.Cells[2,1].Value = "NATIONAL";
					sheet.Name = "US";
					//sheet.Cells[16, 1].Value = "NOTE: THIS REPORT IS BASED IN PART ON PRELIMINARY DATA SUBMITTED BY STATES. USERS SHOULD ANTICIPATE CHANGES IN FUTURE REPORTS AS STATES FINALIZE MONTHLY DATA.";
				}
				else
				{
					
					//int p = 2;	//count regional pages number on bottom tag
							
					DataTable table2 = ds.Tables[0];	//state data table
			
					sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					
					for( int i =0; i < count; i++)		//loop page data
					{
						
						table2.DefaultView.RowFilter = "AgencyId = '" + (string) table1.Rows[i].ItemArray.GetValue(0) + "'";
						
						sheet.Cells[6+it,1].Value = (string) table1.Rows[i].ItemArray.GetValue(0);		//agencyid
						sheet.Cells[6+it,2].Value = (string) table1.Rows[i].ItemArray.GetValue(2);		//name
			
						
						DataView dv = table2.DefaultView;
			
						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							double cellvalue = Convert.ToDouble(row[1]);
							
							string onYear = row[9].ToString().Substring(0,4);
							string forYear = row[6].ToString().Substring(0,4);
							
							int onYearInt = Convert.ToInt32(onYear);
							int forYearInt = Convert.ToInt32(forYear);
							
							switch(row[9].ToString().Substring(4,2))	//Qtr
							{									
								
									
								case "12" : if(forYearInt>=onYearInt)sheet.Cells[6+it,3].Value = (onYearInt+1) + " Q1";
									else sheet.Cells[6+it,3].Value = (onYear) + " Q1";
									break;
								case "03" : sheet.Cells[6+it,3].Value = onYear + " Q2";
									break;
								case "06" : sheet.Cells[6+it,3].Value = onYear + " Q3";
									break;
								case "09" : sheet.Cells[6+it,3].Value = onYear + " Q4";
									break;
							}
							if(row[7].ToString().Equals("CLOSE"))
							{
								switch(row[9].ToString().Substring(4,2))	//Qtr
								{
									case "12" : 									    
										sheet.Cells[6+it,3].Value = (Convert.ToInt32(row[9].ToString().Substring(0,4))+1).ToString() + " F" + Convert.ToInt32(row[8]);
										break;
									case "03" : 
										sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) +  " F" + Convert.ToInt32(row[8]);	//forcymonth
										break;
									case "06" : 
										sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) +  " F" + Convert.ToInt32(row[8]);;	//forcymonth
										break;
									case "09" : 
										sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) + " F" + Convert.ToInt32(row[8]);;	//forcymonth
										break;
								}								
							}
							
							if(rw.ToUpper().Equals("10D"))		
								sheet.Cells[6+it,6].Value = cellvalue;
							if(rw.ToUpper().Equals("10E"))		
							{
								sheet.Cells[7+it,6].Value = cellvalue;
						
							
								if(this.FiscalQuarter.Equals("Q1") && this.FiscalYear == GrantYear.ToString()) 
							
									sheet.Cells[11+it,6].Value=cellvalue;
							
								else 
								{
									DataSet dsNetValue=GetSTNetData(table1.Rows[i].ItemArray.GetValue(0).ToString(),ForCYMonthStart,endForCYmonth,endOnCYMonth,preEndForCYMonth,preEndOnCYmonth);
									if (dsNetValue.Tables[0].Rows.Count>0)
									{								
										if(dsNetValue.Tables[0].Rows[0].ItemArray.GetValue(0)!=DBNull.Value && !(dsNetValue.Tables[0].Rows[0].ItemArray.GetValue(0).ToString().Equals("0")))
										{
											sheet.Cells[11+it,6].Value=dsNetValue.Tables[0].Rows[0].ItemArray.GetValue(0);
										}
									}
						
								}
							}
							if(rw.ToUpper().Equals("10F"))		
								sheet.Cells[8+it,6].Value = cellvalue;
							if(rw.ToUpper().Equals("10G"))		
								sheet.Cells[9+it,6].Value = cellvalue;
							if(rw.ToUpper().Equals("10H"))		
								sheet.Cells[10+it,6].Value = cellvalue;
							

						}
						
						it =it + 9;		//next state
						
						/*if (it> 43)		//next page
						{	
							//sheet.Cells[it - 6, 2].Value = "NOTE: THIS REPORT IS BASED IN PART ON PRELIMINARY DATA SUBMITTED BY STATES. USERS SHOULD ANTICIPATE CHANGES IN FUTURE REPORTS AS STATES FINALIZE MONTHLY DATA.";
							sheet = createOneSheet();
							sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))]+ p++;
							it = 0;
						}*/

						for(int j = 0; j< 9; j++)	//copy cloum 4, 5
						{
							sheet.Cells[6+it+j,4].Value = sheet.Cells[6+j,4].Value;
							sheet.Cells[6+it+j,5].Value = sheet.Cells[6+j,5].Value;
						}
					
					}

					if (Convert.ToInt32(location)> 0)
						location = (string) table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid
				}//end of state loop
					
				dsre = GetReData(location,ForCYMonthStart, endForCYmonth, endOnCYMonth);//region or US total data
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
			
				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[1]);
								
					if(rw.ToUpper().Equals("10D"))		
						sheet.Cells[6+it,6].Value = cellvalue;
					if(rw.ToUpper().Equals("10E"))	
					{
						sheet.Cells[7+it,6].Value = cellvalue;
						if(this.FiscalQuarter.Equals("Q1")&& this.FiscalYear == GrantYear.ToString()) 
					
							sheet.Cells[11+it,6].Value=cellvalue;
					
						else 
						{
							DataSet dsReNetValue=GetReNetData(location,ForCYMonthStart,endForCYmonth,endOnCYMonth,preEndForCYMonth,preEndOnCYmonth);
							if (dsReNetValue.Tables[0].Rows.Count>0)
							{								
								if(dsReNetValue.Tables[0].Rows[0].ItemArray.GetValue(0)!=DBNull.Value && !(dsReNetValue.Tables[0].Rows[0].ItemArray.GetValue(0).ToString().Equals("0")))
								{
									sheet.Cells[11+it,6].Value=dsReNetValue.Tables[0].Rows[0].ItemArray.GetValue(0);
								}
							}
						}
					}
				
					if(rw.ToUpper().Equals("10F"))		
						sheet.Cells[8+it,6].Value = cellvalue;
					if(rw.ToUpper().Equals("10G"))		
						sheet.Cells[9+it,6].Value = cellvalue;
					if(rw.ToUpper().Equals("10H"))		
						sheet.Cells[10+it,6].Value = cellvalue;
				}

				sheet.Cells[16+it,1].Value = "NOTE:";
				//sheet.Cells.MergeCells(16+it,2,1,5);
				sheet.Cells[16+it,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
				sheet.Cells[16+it,2].Value = "THIS REPORT IS BASED IN PART ON PRELIMINARY DATA SUBMITTED BY STATES." 	;	
				//sheet.Cells.MergeCells(17+it,2,1,5);
				sheet.Cells[17+it,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
				sheet.Cells[17+it,2].Value = "USERS SHOULD ANTICIPATE CHANGES IN FUTURE REPORTS AS STATES FINALIZE MONTHLY DATA.";
		
					
				if(location.Equals("0"))	//US total
					sheet.Cells[6,2].Value = "NATIONAL TOTAL";
				else
					sheet.Cells[6+it,2].Value = "REGIONAL TOTAL";
					
				for(int j = 0; j< 9; j++)
				{
					sheet.Cells[6+it+j,4].Value = sheet.Cells[6+j,4].Value;
					sheet.Cells[6+it+j,5].Value = sheet.Cells[6+j,5].Value;
				}


					
				//sheet.Cells[17+it, 1].Value = "NOTE: ";
				//sheet.Cells[17+it, 2].Value = " THIS REPORT IS BASED IN PART ON PRELIMINARY DATA SUBMITTED BY STATES.";
				//sheet.Cells[18+it, 2].Value = " USERS SHOULD ANTICIPATE CHANGES IN FUTURE REPORTS AS STATES FINALIZE MONTHLY DATA.";
				it = 0;

			}//end of no data
				
		}//end of void


		private SAWorksheet createOneSheet() 
		{
			if (sheetNumber > 0 ) 
				xlApp.Worksheets[sheetNumber].Copy(); 
			
			sheetNumber++; 

			SAWorksheet sheet = xlApp.Worksheets[sheetNumber];  
			sheet.ShowGridlines = 0;
			
			//clearn page content
			for(int i = 6; i < 1000; i ++)
			{
				for(int j = 1; j < 4; j++)
					sheet.Cells[i,j].Value=null;
				sheet.Cells[i,6].Value=null;
			}

			for(int i = 14; i < 1000; i ++)
				for(int j = 4; j < 6; j++)
					sheet.Cells[i,j].Value=null;
					
			return sheet; 
		}


		
		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();
			year = timeIn[0].Substring(0,4);
			GrantYear = Convert.ToInt32(year);
			FiscalYearDef = Convert.ToString(GrantYear+6);

			sqlTime = "FiscalYear = " + GrantYear;
			string FYHeader = "GRANT YEAR " + GrantYear;
			//CYMonthStart = (GrantYear-1) + "10";
			//CYMonthEnd = GrantYear + "09";

		
		}

	


		
		protected override void GetLocationList() 
		{
			//			//this.LocationList = "0";
			//			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			//			this.LocationList = locationIn[0].ToString();
		}


		

		
		
	}
}