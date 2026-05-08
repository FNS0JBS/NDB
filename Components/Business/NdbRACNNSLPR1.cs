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
	/// <summary>
	/// Summary -description for RACNNSLPR1.
	/// </summary>99
	public class NdbRACNNSLPR1:NdbReport 
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		protected int sheetNumber;		
		protected int totalSheetNumber;
		protected int forCYMonthEnd, forCYMonthStart,OnCYMonthEnd;
		protected int preforCYMonthEnd, preOnCYMonthEnd;
		bool ndata = false;		//if no data for selected criteria
		int it = 0;		//step count
		
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN"};

		public NdbRACNNSLPR1()
		{
			this.ReportName = "RACNNSLPR1";
		}
		public override SAExcelApplication GenerateWorkBook() 
		{
			FYHeader = "GRANT YEAR " + year ;
				
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/RACNNSLPR1.xls", false);

			string location = this.LocationIn.Split(new Char[]{','})[0];
			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			
			if (location == "X")
			{
				/******************************************
				 ALL - include States, Regions, and US
				*******************************************/
				//
				// Loop through each region and individual states within region
				//
				totalSheetNumber=8;
				for(int j=1; j<8;j++)
				{
					xlApp.Worksheets[1].Copy();
				}
				xlApp.Worksheets[8].Cells[6,2].Value = "NATIONAL TOTAL";
				xlApp.Worksheets[8].Cells[2,1].Value="NATIONAL";
				xlApp.Worksheets[8].Name="US";
				for (int l = -8; l < -1; l++)
				{					
					ShowData(l.ToString(),forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				}
				//US total
				ShowData("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
			}
			
			else if (location.Equals("0")) 
			{
				totalSheetNumber=1;
				xlApp.Worksheets[1].Cells[6,2].Value = "NATIONAL TOTAL";
				xlApp.Worksheets[1].Cells[2,1].Value="NATIONAL";
				xlApp.Worksheets[1].Name="US";
				ShowData("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
			}
			else if (Convert.ToInt32(location) < 0) 
			{
				/**********
				 Region
				***********/
				DataSet ds;					
				ds=GetPage(location,forCYMonthEnd);
				if (ds.Tables[0].Rows.Count>0) 
				{
					totalSheetNumber=2;
					xlApp.Worksheets[1].Copy();
					xlApp.Worksheets[2].Cells[6,2].Value = "NATIONAL TOTAL";
					xlApp.Worksheets[2].Cells[2,1].Value="NATIONAL";
					xlApp.Worksheets[2].Name="US";
					ShowData(location,forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);				
					ShowData("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				}
				else 
				{	
					totalSheetNumber=1;				
					xlApp.Worksheets[1].ShowGridlines=0;
					ShowData(location,forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);				
				}
				
			}
			else if (Convert.ToInt32(location) > 0) 
			{
				/**********
				 State
				***********/
				//
				//	Process the selected individual state
				//
				DataSet ds;					
				ds=GetPage(location,forCYMonthEnd);
				if (ds.Tables[0].Rows.Count>0) 
				{
					totalSheetNumber=2;
					xlApp.Worksheets[1].Copy();
					xlApp.Worksheets[2].Cells[6,2].Value = "NATIONAL TOTAL";
					xlApp.Worksheets[2].Cells[2,1].Value="NATIONAL";
					xlApp.Worksheets[2].Name="US";
					//State and Regional total only
					ShowData(location,forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd); 
					//US total
					ShowData("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				}
				else 
				{
					totalSheetNumber=1;
                    xlApp.Worksheets[1].ShowGridlines=0;
					ShowData(location,forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);				

				}
			}

	
			return xlApp;
		}

		//get the region based on StateID
		private DataSet GetRegion(string location)
		{
			StringBuilder sql=new StringBuilder(@" 
                                                select regionID
                                                from TState 
                                                where StateID=$LOCATION$");
			sql.Replace("$LOCATION$",location);
			DataSet ds=SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString,CommandType.Text,sql.ToString());
			return ds;
		}

		//the data for page format
		private DataSet GetPage(string location, int endForCYmonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT distinct APFW.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '425' and
				Programid = 'RA-CN-NSLP' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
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
		private DataSet GetData(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth)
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
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'RA-CN-NSLP' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='RA-CN-NSLP' AND TS.FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.OnCYmonth between $SM$ and $CM$
			and TS.StatusId = 'P')RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION425 TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'RA-CN-NSLP' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = 'RA-CN-NSLP' and TS.OnCYmonth between $SM$ and $CM$ and TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			and TS.StatusId = 'P') MX GROUP BY AGENCYID) MA 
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
 
		private DataSet GetSTNetData(string AgencyID,int stForCYmonth, int endForCYmonth, int endOnCYMonth,  int preEndForCYmonth, int preEndOnCYMonth)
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
                            TS.PROGRAMID='RA-CN-NSLP' AND 
                             TS.StatusId = 'P' and
                            TS.FORCYMONTH BETWEEN $SM$ AND $EM$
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
                                 TS.PROGRAMID = 'RA-CN-NSLP' and 
                                 TS.OnCYmonth between $SM$ and $CM$ and 
                                 TS.FORCYMONTH BETWEEN $SM$ AND $EM$ 
								and TS.StatusId = 'P'                           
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
            and  RowNumber='10e'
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
                               TS.PROGRAMID='RA-CN-NSLP' AND 
                                TS.StatusId = 'P' and
                               TS.FORCYMONTH BETWEEN $SM$ AND $PrevEM$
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
                                     TS.PROGRAMID = 'RA-CN-NSLP' and 
                                     TS.OnCYmonth between $SM$ and $PreCM$ and 
                                     TS.FORCYMONTH BETWEEN $SM$ AND $PrevEM$
										and TS.StatusId = 'P'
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
               and  RowNumber='10e'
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
		private DataSet GetReData(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth)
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
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'RA-CN-NSLP' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='RA-CN-NSLP' and TS.FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.OnCYmonth between $SM$ and $CM$
			and TS.StatusId = 'P')RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION425 TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'RA-CN-NSLP' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = 'RA-CN-NSLP'  and TS.OnCYmonth between $SM$ and $CM$ and TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			and TS.StatusId = 'P') MX GROUP BY AGENCYID) MA 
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

		private DataSet GetReNetData(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth, int preEndForCYMonth,int preEndOnCYMonth)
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
                                           where Programid = 'RA-CN-NSLP' AND 
                                                 $CM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                    INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                    INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                    ) AG 
                              WHERE TS.AGENCYID = AG.AGENCYID AND 
                                    TS.PROGRAMID='RA-CN-NSLP' AND 
                                    TS.StatusId = 'P' and
                                    TS.FORCYMONTH BETWEEN $SM$ AND $EM$
                                   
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
                                           where Programid = 'RA-CN-NSLP' AND 
                                                 $CM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                          INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                          INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                     ) AG 
                               WHERE TS.AGENCYID = AG.AGENCYID AND 
                                     TS.PROGRAMID = 'RA-CN-NSLP' and 
                                     TS.OnCYMonth between $SM$ and $CM$ and
                                     TS.FORCYMONTH BETWEEN $SM$ AND $EM$ 
										and TS.StatusId = 'P'                               
                               ) MX 
                          GROUP BY AGENCYID
                          ) MA 
                      WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                 )SU 
                WHERE SU.SUBMISSIONID =SD.SUBMISSIONID
          ) TT Group by formcellid
    ) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
   and Columnnumber IN('1') and  ROWNUMBER='10e'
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
                                           where Programid = 'RA-CN-NSLP' AND 
                                                 $CM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                    INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                    INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                    ) AG 
                              WHERE TS.AGENCYID = AG.AGENCYID AND 
                                    TS.PROGRAMID='RA-CN-NSLP' AND 
                                     TS.StatusId = 'P' and
                                    TS.FORCYMONTH BETWEEN $SM$ AND $preEM$
                                   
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
                                           where Programid = 'RA-CN-NSLP' AND 
                                                 $CM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                          INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                          INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                     ) AG 
                               WHERE TS.AGENCYID = AG.AGENCYID AND 
                                     TS.PROGRAMID = 'RA-CN-NSLP' and                               
                                     TS.OnCYMonth between $SM$ and $preCM$ and
                                     TS.FORCYMONTH BETWEEN $SM$ AND $preEM$   
									and TS.StatusId = 'P'                             
                               ) MX 
                          GROUP BY AGENCYID
                          ) MA 
                      WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                 )SU 
                WHERE SU.SUBMISSIONID =SD.SUBMISSIONID
          ) TT Group by formcellid
    ) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
   and Columnnumber IN('1') and  ROWNUMBER='10e'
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
		private void ShowData(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth, int preEndForCYMonth, int preEndOnCYmonth)
		{
			DataSet dspage,ds;
			DataTable table1;
            
			dspage = GetPage(location,endForCYmonth);	
			table1 = dspage.Tables[0];	
			int count = table1.Rows.Count;			
		    ds = GetData(location, stForCYmonth, endForCYmonth, endOnCYMonth);	//state data			
			if(!location.Equals("0"))	//not US total
			{
				if(count ==0)	//no agency for report
				{
					SAWorksheet sheet;
					sheet = createOneSheet();
					sheet.Cells[3,2].Value = FYHeader;
					sheet.Cells[1,6].Value = reportDate;
					sheet.Cells[2,6].Value = reportTime;

					if(Convert.ToInt32(location)>0) 
					{
						DataSet dRegion=GetRegion(location);
						sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
						sheet.Cells[6,2].Value = "REGIONAL TOTAL";
						sheet.Name = regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
					}

						//if location tree is Region 
						//we will directly put the region value in the cell [2,1] and sheet name
					else if (Convert.ToInt32(location)<0)
					{
						sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(location)];
						sheet.Cells[6,2].Value = "REGIONAL TOTAL";
						sheet.Name = regionName[8+Convert.ToInt32(location)];
					}	

					if(sheetNumber<2)	//if first page
					{
					
						sheet.Cells[7,2].Value = "There is no data for the selected criteria.";
						for(int j = 0; j< 6; j++)	//clean page 
						{
							sheet.Cells[6+j,4].Value = null;
							sheet.Cells[6+j,5].Value = null;
						}
												
					}
					else	//write region name and sheet name
					{
                        sheet.Cells[7,2].Value = "There is no data.";						
						for(int j = 0; j< 6; j++)	//clean page 
						{
							sheet.Cells[6+j,4].Value = null;
							sheet.Cells[6+j,5].Value = null;
						}
					}
					ndata = true;
					return;
				}
				else 
					ndata = false;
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

						FormatData(sheet);

						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							double cellvalue = Convert.ToDouble(row[1]);
							switch(row[9].ToString().Substring(4,2))	//Qtr
							{
								case "12" : 									    
									sheet.Cells[6+it,3].Value = (Convert.ToInt32(row[9].ToString().Substring(0,4))+1).ToString() + " Q1";	//forcymonth
									break;
								case "03" : 
									sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) + " Q2";	//forcymonth
									break;
								case "06" : 
									sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) + " Q3";	//forcymonth
									break;
								case "09" : 
									sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) + " Q4";	//forcymonth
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
								if(TimeList.Substring(4,2).Equals("Q1")) 
								{
									sheet.Cells[11+it,6].Value=cellvalue;
								}
								else 
								{
									DataSet dsNetValue=GetSTNetData(table1.Rows[i].ItemArray.GetValue(0).ToString(),stForCYmonth,endForCYmonth,endOnCYMonth,preEndForCYMonth,preEndOnCYmonth);
									if (dsNetValue.Tables[0].Rows.Count>0)
									{								
										if(dsNetValue.Tables[0].Rows[0].ItemArray.GetValue(0)!=DBNull.Value)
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
						
						it =it + 7;		//next state												
					
					}

					if (Convert.ToInt32(location)> 0)
						location = (string) table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid
				}//end of state loop
				
				
				dsre = GetReData(location,stForCYmonth, endForCYmonth, endOnCYMonth);	//region or US total data
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
				FormatData(sheet);
										
				
				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[1]);
								
					if(rw.ToUpper().Equals("10D"))		
						sheet.Cells[6+it,6].Value = cellvalue;
					if(rw.ToUpper().Equals("10E"))
					{
						sheet.Cells[7+it,6].Value = cellvalue;
						if(TimeList.Substring(4,2).Equals("Q1")) 
						{
							sheet.Cells[11+it,6].Value=cellvalue;
						}
						else 
						{
							DataSet dsReNetValue=GetReNetData(location,stForCYmonth,endForCYmonth,endOnCYMonth,preEndForCYMonth,preEndOnCYmonth);
							if (dsReNetValue.Tables[0].Rows.Count>0)
							{								
								if(dsReNetValue.Tables[0].Rows[0].ItemArray.GetValue(0)!=DBNull.Value)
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
					
				if(location.Equals("0"))	//US total
					sheet.Cells[6,2].Value = "NATIONAL TOTAL";
				else
					sheet.Cells[6+it,2].Value = "REGIONAL TOTAL";
					
				it = 0;
			}//end of no data
				
		}//end of void


		private SAWorksheet createOneSheet() 
		{

			if (sheetNumber == 0 ) 
			{
				sheetNumber=1;
			}
			else 
			{
				sheetNumber++; 
			}
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber];  
			sheet.ShowGridlines = 0;
			return sheet; 			
		}
    
		protected void FormatData(SAWorksheet sheet)
		{
			if((it!=0))
			{
				for(int j = 0; j< 6; j++)	//copy cloum 4, 5
				{
					for(int r=1; r<7;r++)
					{
						sheet.Cells[6+it+j,r].Style = sheet.Cells[6+j,r].Style;
						sheet.Cells[6+it+j,r].Format = sheet.Cells[6+j,r].Format;
						if((r==4)||(r==5))
						{
							sheet.Cells[6+it+j,r].Value = sheet.Cells[6+j,r].Value;
						}
					}				
				}	
			}
		}

		
		protected override void GetTimeList() 
		{			
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();
			year = timeIn[0].Substring(0,4);
			int reportYear = Convert.ToInt32(year);
			forCYMonthStart=(reportYear-1)*100+10;
			switch (timeIn[0].Substring(4,2))
			{
				case "Q1":
					forCYMonthEnd = (reportYear-1)*100 + 12; 
					OnCYMonthEnd = (reportYear-1)*100 +12;					
					break;
				case "Q2":
				     preforCYMonthEnd=(reportYear-1)*100+12;
					 preOnCYMonthEnd=(reportYear-1)*100 +12;
					 forCYMonthEnd = reportYear*100 + 3;	
				 	 OnCYMonthEnd = reportYear*100 + 3;					
					break;
				case "Q3":
					preforCYMonthEnd=reportYear*100+3;
					preOnCYMonthEnd=reportYear*100 +3;
					forCYMonthEnd = reportYear*100 +6;	
					OnCYMonthEnd = reportYear*100 + 6;					
					break;
				case "Q4":		
					preforCYMonthEnd=reportYear*100+6;
					preOnCYMonthEnd=reportYear*100 +6;	
					forCYMonthEnd = reportYear*100+9;
					OnCYMonthEnd = reportYear*100+9;
					break;
				case "Q5":	
					preforCYMonthEnd=reportYear*100+9;
					preOnCYMonthEnd=reportYear*100 +9;
					forCYMonthEnd = reportYear*100 + 9; 
					OnCYMonthEnd = reportYear*100 + 12;
					break;
				case "Q6":	
					preforCYMonthEnd=reportYear*100+9;
					preOnCYMonthEnd=reportYear*100 +12;
					forCYMonthEnd = reportYear*100 + 9; 
					OnCYMonthEnd = (reportYear+1)*100 + 3;
					break;
				case "Q7":	
					preforCYMonthEnd=reportYear*100+9;
					preOnCYMonthEnd=(reportYear+1)*100 +3;
					forCYMonthEnd = reportYear*100 + 9; 	
					OnCYMonthEnd = (reportYear+1)*100 + 6;
					break;
				case "Q8":	
					preforCYMonthEnd=reportYear*100+9;
					preOnCYMonthEnd=(reportYear+1)*100 +6;
					forCYMonthEnd = reportYear*100 + 9; 	
					OnCYMonthEnd = (reportYear+1)*100 + 9;
					break;
			}

		}

		protected override void GetLocationList() 
		{			
		}
		
	}
}
