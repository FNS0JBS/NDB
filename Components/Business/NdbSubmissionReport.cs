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
	public abstract class NdbSubmissionReport:NdbReport 
	{
		protected int _sheetNumber;				
		protected int _forCYMonthEnd, _forCYMonthStart,_onCYMonthEnd;	
		protected int _preforCYMonthEnd, _preOnCYMonthEnd;
		protected string _programId;
		protected string _formId;
		protected string _columnNumber;
		public NdbSubmissionReport()
		{
			this.programId=ReportName;
		}
		
		protected int sheetNumber
		{
			get { return _sheetNumber; }
			set { _sheetNumber = value; }
		}
		protected string formId
		{
			get { return _formId; }
			set { _formId = value; }
		}

		protected string programId
		{
			get { return _programId; }
			set { _programId = value; }
		}

		protected string columnNumber
		{
			get { return _columnNumber; }
			set { _columnNumber = value; }
		}

		protected int forCYMonthEnd 
		{
			get { return _forCYMonthEnd;}
			set {_forCYMonthEnd=value;}
		}
		protected int forCYMonthStart
		{
			get { return _forCYMonthStart;}
			set {_forCYMonthStart=value;}
		}

		protected int onCYMonthEnd
		{
			get { return _onCYMonthEnd;}
			set {_onCYMonthEnd=value;}
		}

		protected int preforCYMonthEnd
		{
			get { return _preforCYMonthEnd;}
			set {_preforCYMonthEnd=value;}
		}

		protected int preOnCYMonthEnd
		{
			get {return _preOnCYMonthEnd;}
			set {_preOnCYMonthEnd=value;}
		}
		//the data for page format
		protected virtual DataSet GetPage(string location, int endForCYmonth, string formId, string programId) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT distinct APFW.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid ='$formId$' and
				Programid ='$programId$' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId 
				$LOCATION$");	
			
			sql.Replace("$CYMONTH$", endForCYmonth.ToString()); 
			sql.Replace("$formId$", formId);
			sql.Replace("$programId$",programId);
			if (Convert.ToInt32(location)> 0)
				sql.Replace("$LOCATION$"," where S.STATEID = " + location.ToString()); 
			else if (Convert.ToInt32(location)==0)
			    sql.Replace("$LOCATION$","");
			else 
				sql.Replace("$LOCATION$","  where S.REGIONID = " + location.ToString()); 

				
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 

		//get STATE data
		protected virtual DataSet GetData(string location, string formId, string programId, string columnNumber, int beginForCYmonth, int endForCYmonth, int endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.CELLVALUE, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME, FD.FORCYMONTH, FD.SUBMISSIONTYPEID, FD.REVISION, FD.ONCYMonth FROM
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH, SU.ONCYMonth, SU.SUBMISSIONTYPEID, SU.REVISION FROM
			TSUBMISSIONDATA$formId$ SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH, RI.OnCYMonth,RI.SUBMISSIONTYPEID, RI.REVISION FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION,
			TS.FORCYMONTH,TS.ONCYMonth FROM TSUBMISSION$formId$ TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid ='$programId$'  AND $EM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='$programId$'  And TS.StatusId = 'P' AND TS.FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.OnCYmonth between $SM$ and $CM$
			)RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION$formId$ TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = '$programId$' AND $EM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='$programId$'  And TS.StatusId = 'P' and TS.OnCYmonth between $SM$ and $CM$ and TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			) MX GROUP BY AGENCYID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('$columnNumber$') ORDER BY AGENCYID,ROWNUMBER
			");
			if (location == "ALL")
				sql.Replace("$LO$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LO$", " WHERE S.StateId = " + location.ToString());
				
			sql.Replace("$CM$", endOnCYMonth.ToString());
			sql.Replace("$SM$",beginForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());
			sql.Replace("$formId$", formId);
			sql.Replace("$programId$",programId);
			sql.Replace("$columnNumber$",columnNumber);
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}   
  
		/*get regional or US total 
         * revised for  CR1910 
         * the reason is that for multiple year grant program will use new form version in the submission data after oncymonth>201209
         * we cannot directly use formcellid as a condition. We need to get last 5 charaters to get the sum of cellvalue.
         */ 

		protected virtual DataSet GetReData(string location,string formId, string programId, string columnNumber, int beginForCYmonth, int endForCYmonth, int endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT   ROWNUMBER, SUM(cellValue) FROM
			(select TT.formcellid, cellvalue, Agencyid, State, Name, REgionID, SubmissionID,  ForCYMonth, RowNumber 
			 from 
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH FROM
			TSUBMISSIONDATA$formId$ SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
			TS.FORCYMONTH FROM TSUBMISSION$formId$ TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid ='$programId$' AND $EM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='$programId$' AND  TS.StatusId = 'P' and TS.FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.OnCYmonth between $SM$ and $CM$
			)RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION$formId$ TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid ='$programId$' AND $EM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='$programId$' and  TS.StatusId = 'P' and TS.OnCYmonth between $SM$ and $CM$ and TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			) MX GROUP BY AGENCYID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID)
			TT 
            inner join TFormCell TFC on TFC.FormCellId=TT.FormCellId and TFC.ColumnNumber in ('$columnNumber$')
			) FF
			Group by Substring(formcellid, LEN(formcellid)-4,5),RowNumber 			
			ORDER BY ROWNUMBER
			");
			
			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			

			sql.Replace("$CM$", endOnCYMonth.ToString());	
			sql.Replace("$SM$",beginForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());
			sql.Replace("$formId$", formId);
			sql.Replace("$programId$",programId);
			sql.Replace("$columnNumber$",columnNumber);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  



		//Get State/Agency FEDERAL SHARE OF EXPENDITURES (Net)
 
		protected virtual DataSet GetSTNetData(string AgencyID, string formId, string programId, string columnNumber, string rowNumber,int forCYmonth, int onCYMonth,  int preForCYmonth, int preOnCYMonth)
		{


			StringBuilder sql = new StringBuilder(@"
         select isnull(L.cellvalue,0) -isnull(P.cellValue,0) from 
         (
           SELECT  FM.ROWNUMBER, FD.CELLVALUE,FD.AGENCYID, FD.FORCYMONTH, FD.SUBMISSIONTYPEID, FD.REVISION FROM
           (SELECT SU.AGENCYID,SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH,SU.SUBMISSIONTYPEID, SU.REVISION 
             FROM   TSUBMISSIONDATA$formId$ SD, 
             (
               select S.Agencyid, S.SUBMISSIONID, FORCYMONTH,SUBMISSIONTYPEID,REVISION
               from
             (select AGENCYID, SUBMISSIONID, FORCYMONTH,SUBMISSIONTYPEID,REVISION,(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
              FROM TSUBMISSION425 TS                         
              WHERE TS.AGENCYID = '$AgencyID$' AND 
                    TS.PROGRAMID='$programId$' AND 
                    TS.StatusId = 'P' and
                    TS.FORCYMONTH=$EM$ and 
                    TS.OnCYMonth=$CM$
            )S 
            INNER JOIN 
            (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION425 TS
			 WHERE TS.AGENCYID = '$AgencyID$' AND 
                    TS.PROGRAMID='$programId$' AND 
                    TS.StatusId = 'P' and
                    TS.FORCYMONTH=$EM$ and 
                    TS.OnCYMonth=$CM$
            ) MX
			GROUP BY Agencyid
           ) SA
            on S.weight =SA.weight and S.Agencyid=SA.Agencyid
          )Su
           WHERE SD.SUBMISSIONID =Su.SUBMISSIONID
           )FD, TFORMCELL FM 
      WHERE FM.FORMCELLID = FD.FORMCELLID 
            and Columnnumber IN('$columnNumber$') 
            and  RowNumber='$rowNumber$'
       ) as L
     full outer join 
      (SELECT  FM.ROWNUMBER, FD.CELLVALUE,FD.AGENCYID, FD.FORCYMONTH, FD.SUBMISSIONTYPEID, FD.REVISION FROM
         (SELECT SU.AGENCYID,SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, 
                 SU.FORCYMONTH,SU.SUBMISSIONTYPEID, SU.REVISION 
          FROM   TSUBMISSIONDATA$formId$ SD, 
                 (
               select S.Agencyid, S.SUBMISSIONID, FORCYMONTH,SUBMISSIONTYPEID,REVISION
               from
             (select AGENCYID, SUBMISSIONID, FORCYMONTH,SUBMISSIONTYPEID,REVISION,(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
              FROM TSUBMISSION425 TS                         
              WHERE TS.AGENCYID = '$AgencyID$' AND 
                    TS.PROGRAMID='$programId$' AND 
                    TS.StatusId = 'P' and
                    TS.FORCYMONTH=$PrevEM$ and 
                    TS.OnCYMonth=$PrevCM$
            )S 
            INNER JOIN 
            (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION425 TS
			 WHERE TS.AGENCYID = '$AgencyID$' AND 
                    TS.PROGRAMID='$programId$' AND 
                    TS.StatusId = 'P' and
                    TS.FORCYMONTH=$PrevEM$ and 
                    TS.OnCYMonth=$PrevCM$
            ) MX
			GROUP BY Agencyid
           ) SA
            on S.weight =SA.weight and S.Agencyid=SA.Agencyid
          )Su
           WHERE SD.SUBMISSIONID =Su.SUBMISSIONID
           )FD, TFORMCELL FM 
      WHERE FM.FORMCELLID = FD.FORMCELLID 
            and Columnnumber IN('$columnNumber$') 
            and  RowNumber='$rowNumber$'
        ) as P
       on P.AgencyID=L.AgencyID ");
	   
			
	        sql.Replace("$EM$", forCYmonth.ToString());
			sql.Replace("$PrevEM$",preForCYmonth.ToString());
			sql.Replace("$CM$",onCYMonth.ToString());
			sql.Replace("$PrevCM$",preOnCYMonth.ToString());
			sql.Replace("$AgencyID$",AgencyID);
			sql.Replace("$formId$", formId);
			sql.Replace("$programId$",programId);
			sql.Replace("$columnNumber$",columnNumber);
			sql.Replace("$rowNumber$",rowNumber);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}

        /*Get region or US Net Value 
         * revised for  CR1910 
         * the reason is that for multiple year grant program will use new form version in the submission data after oncymonth>201209
         * we cannot directly use formcellid as a condition. We need to get last 5 charaters to get the sum of cellvalue.
         */

        protected virtual DataSet GetReNetData(string location, string formId, string programId, string columnNumber, string rowNumber, int beginForCYmonth, int endForCYmonth, int endOnCYMonth, string submissionTypeName)
		{
			StringBuilder sql=new StringBuilder(@"
            select isnull(L.cellValue,0) - isnull(P.cellValue,0) 
            from
                 (SELECT ROWNUMBER, SUM(cellValue) as cellvalue FROM
                 (select TT.formcellid, cellvalue, Agencyid, State, Name, REgionID, SubmissionID,  ForCYMonth, RowNumber from
                   (SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH 
                    FROM TSUBMISSIONDATA$formId$ SD, 
                         (select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH 
                          FROM 
                              (SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
                                        (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
                                         TS.FORCYMONTH 
                               FROM TSUBMISSION$formId$ TS,  
                                    (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID 
                                     FROM
                                          (Select Agencyid 
                                           FROM TAgency_Program_FormWhen 
                                           where Programid = '$programId$' AND 
                                                 $EM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                    INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                    INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                    ) AG 
                              WHERE TS.AGENCYID = AG.AGENCYID AND 
                                    TS.PROGRAMID='$programId$' AND 
                                    TS.StatusId = 'P' and
                                    TS.FORCYMONTH BETWEEN $SM$ AND $EM$
                                   
                            )RI, 
                       (select MX.AGENCYID, MAX(WEIGHT) WEIGHT 
                         FROM
                               (SELECT   TS.AGENCYID,
                                         (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
                               FROM TSUBMISSION$formId$ TS,  
                                    (SELECT APFW.AgencyId 
                                     FROM
                                          (Select Agencyid 
                                           FROM TAgency_Program_FormWhen 
                                           where Programid = '$programId$' AND 
                                                 $EM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                          INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                          INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                     ) AG 
                               WHERE TS.AGENCYID = AG.AGENCYID AND 
                                     TS.PROGRAMID = '$programId$' and 
                                      TS.StatusId = 'P' and
                                     TS.OnCYMonth between $SM$ and $CM$ and
                                     TS.FORCYMONTH BETWEEN $SM$ AND $EM$                                
                               ) MX 
                          GROUP BY AGENCYID
                          ) MA 
                      WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                 )SU 
                WHERE SU.SUBMISSIONID =SD.SUBMISSIONID
          )  TT
			inner join TFormCell TFC on TFC.FormCellId=TT.FormCellId and TFC.ColumnNumber in ('$columnNumber$') and  ROWNUMBER='$rowNumber$'
		  ) FF
			Group by Substring(formcellid, LEN(formcellid)-4,5),RowNumber  
    ) as L

  full outer join 
    (SELECT ROWNUMBER, SUM(cellValue) as cellvalue FROM
(

select TT.formcellid, cellvalue, Agencyid,  SubmissionID,  ForCYMonth, RowNumber FROM

(

SELECT SU.AGENCYID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH 
                    FROM TSUBMISSIONDATA$formId$ SD,
(
	  
	  SELECT D.Agencyid, D.submissionID, D.forCYMonth,d.weight,D.OnCYMonth
	  FROM 
	  ( SELECT   TS.AGENCYID,  TS.SUBMISSIONID,  
                                        (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +TS.ONCYMONTH*10 + REVISION) else (TS.ONCYMONTH*10 + REVISION) end) weight, 
                                         TS.FORCYMONTH,TS.OnCYMonth
       FROM TSUBMISSION$formId$ TS,   
	   (SELECT  AgencyId ,
        CASE WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 12 ) THEN 0
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 3 )
             THEN ( ForCYMonth / 100 - 1 ) * 100 + 12
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 6 ) THEN ForCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth = OnCYMonth ) THEN ForCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth ) THEN ForCYMonth
					
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 3 )
             THEN 0         
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth = OnCYMonth ) THEN ForCYMonth - 6
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth ) THEN ForCYMonth 
             WHEN '$submissionTypeName$'='ANNUAL'
			      AND (ForCYMonth=OnCYMonth) THEN 0
			WHEN '$submissionTypeName$'='ANNUAL'
			      AND (ForCYMonth<OnCYMonth) THEN ForCYMonth
        END forCYMonth ,
        CASE WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 12 ) THEN 0
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 3 )
             THEN ( ForCYMonth / 100 - 1 ) * 100 + 12
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 6 ) THEN ForCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth = OnCYMonth ) THEN ForCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 12 ) THEN OnCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 9 ) THEN OnCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 6 ) THEN OnCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 3 )
             THEN ( OnCYMonth / 100 - 1 ) * 100 + 12
		
            WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 3 )
             THEN 0
            
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth = OnCYMonth ) THEN ForCYMonth - 6
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 9 ) THEN OnCYMonth -6 
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 3 ) THEN ( OnCYMonth / 100 - 1 ) * 100 + 9
			WHEN '$submissionTypeName$'='ANNUAL' AND (ForCYMonth=OnCYMonth) THEN 0
			WHEN '$submissionTypeName$'='ANNUAL' AND (ForCYMonth<OnCYMonth) THEN ( OnCYMonth / 100 - 1 ) * 100 + 9

        END OnCYMonth
        FROM    ( SELECT    RI.AgencyId ,
                    RI.ForCYMonth ,
                    RI.OnCYMonth
          FROM      ( SELECT    TS.AgencyId ,
                                AG.STATE ,
                                AG.Name ,
                                AG.RegionId ,
                                TS.SubmissionId ,
                                ( CASE WHEN SubmissionTypeId = 'Close'
                                       THEN ( 1000000 + OnCYMonth * 10
                                              + Revision )
                                       ELSE ( OnCYMonth * 10 + Revision )
                                  END ) weight ,
                                TS.ForCYMonth ,
                                TS.OnCYMonth
           FROM      TSUBMISSION$formId$ TS ,
                                ( SELECT    APFW.AgencyId ,
                                            S.Name STATE ,
                                            A.Name ,
                                            S.RegionId
                                  FROM      ( SELECT    AgencyId
                                              FROM      TAgency_Program_FormWhen
                                              WHERE     ProgramId = '$programId$'
                                                        AND  $EM$ between CYMonthStart AND CYMonthEnd
                                            ) APFW
                                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId
                                            INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                ) AG
                                 WHERE TS.AGENCYID = AG.AGENCYID AND 
                                     TS.PROGRAMID = '$programId$' and 
                                      TS.StatusId = 'P' and
                                     TS.OnCYMonth between $SM$ and $CM$ and
                                     TS.FORCYMONTH BETWEEN $SM$ AND $EM$    
                                     )RI, 
                       (select MX.AGENCYID, MAX(WEIGHT) WEIGHT 
                         FROM
                               (SELECT   TS.AGENCYID,
                                         (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
                               FROM TSUBMISSION$formId$ TS,  
                                    (SELECT APFW.AgencyId 
                                     FROM
                                          (Select Agencyid 
                                           FROM TAgency_Program_FormWhen 
                                           where Programid = '$programId$' AND 
                                                  $EM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                          INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                          INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                     ) AG 
                               WHERE TS.AGENCYID = AG.AGENCYID AND 
                                     TS.PROGRAMID = '$programId$' and 
                                      TS.StatusId = 'P' and
                                     TS.OnCYMonth between $SM$ and $CM$ and
                                     TS.FORCYMONTH BETWEEN $SM$ AND $EM$                                 
                               ) MX 
                          GROUP BY AGENCYID
                          ) MA 
                      WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                 )A
               )B
               WHERE  B.Agencyid=TS.agencyid AND B.forCYMonth=TS.ForCYMonth AND B.OnCYMonth=TS.OnCYMonth AND ts.StatusId='p' AND TS.PROGRAMID = '$programId$'
			 
		 
		 ) D
	 
	    INNER join

		(SELECT Agencyid, MAX(weight) weight
		FROM 

		 (SELECT   TS.AGENCYID,  TS.SUBMISSIONID,  
                                        (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +TS.ONCYMONTH*10 + REVISION) else (TS.ONCYMONTH*10 + REVISION) end) weight, 
                                         TS.FORCYMONTH 
       FROM TSUBMISSION$formId$ TS,   
	   (SELECT  AgencyId ,
        CASE WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 12 ) THEN 0
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 3 )
             THEN ( ForCYMonth / 100 - 1 ) * 100 + 12
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 6 ) THEN ForCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth = OnCYMonth ) THEN ForCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth ) THEN ForCYMonth
					
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 3 )
             THEN 0         
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth = OnCYMonth ) THEN ForCYMonth - 6
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth ) THEN ForCYMonth 
             WHEN '$submissionTypeName$'='ANNUAL'
			      AND (ForCYMonth=OnCYMonth) THEN 0
			WHEN '$submissionTypeName$'='ANNUAL'
			      AND (ForCYMonth<OnCYMonth) THEN ForCYMonth
        END forCYMonth ,
        CASE WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 12 ) THEN 0
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 3 )
             THEN ( ForCYMonth / 100 - 1 ) * 100 + 12
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 6 ) THEN ForCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth = OnCYMonth ) THEN ForCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 12 ) THEN OnCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 9 ) THEN OnCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 6 ) THEN OnCYMonth - 3
             WHEN '$submissionTypeName$' = 'QUARTERLY'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 3 )
             THEN ( OnCYMonth / 100 - 1 ) * 100 + 12
		
            WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 3 )
             THEN 0
            
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth = OnCYMonth ) THEN ForCYMonth - 6
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 9 ) THEN OnCYMonth -6 
             WHEN '$submissionTypeName$' = 'SEMI-ANNUAL'
                  AND ( ForCYMonth % 100 = 9 )
                  AND ( ForCYMonth < OnCYMonth )
                  AND ( OnCYMonth % 100 = 3 ) THEN ( OnCYMonth / 100 - 1 ) * 100 + 9
			WHEN '$submissionTypeName$'='ANNUAL' AND (ForCYMonth=OnCYMonth) THEN 0
			WHEN '$submissionTypeName$'='ANNUAL' AND (ForCYMonth<OnCYMonth) THEN ( OnCYMonth / 100 - 1 ) * 100 + 9

        END OnCYMonth
        FROM    ( SELECT    RI.AgencyId ,
                    RI.ForCYMonth ,
                    RI.OnCYMonth
          FROM      ( SELECT    TS.AgencyId ,
                                AG.STATE ,
                                AG.Name ,
                                AG.RegionId ,
                                TS.SubmissionId ,
                                ( CASE WHEN SubmissionTypeId = 'Close'
                                       THEN ( 1000000 + OnCYMonth * 10
                                              + Revision )
                                       ELSE ( OnCYMonth * 10 + Revision )
                                  END ) weight ,
                                TS.ForCYMonth ,
                                TS.OnCYMonth
           FROM      TSUBMISSION$formId$ TS ,
                                ( SELECT    APFW.AgencyId ,
                                            S.Name STATE ,
                                            A.Name ,
                                            S.RegionId
                                  FROM      ( SELECT    AgencyId
                                              FROM      TAgency_Program_FormWhen
                                              WHERE     ProgramId = '$programId$'
                                                        AND   $EM$ between CYMonthStart AND CYMonthEnd
                                            ) APFW
                                            INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId
                                            INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                ) AG
                                 WHERE TS.AGENCYID = AG.AGENCYID AND 
                                     TS.PROGRAMID = '$programId$' and 
                                      TS.StatusId = 'P' and
                                     TS.OnCYMonth between $SM$ and $CM$ and
                                     TS.FORCYMONTH BETWEEN $SM$ AND $EM$      
                                     )RI, 
                       (select MX.AGENCYID, MAX(WEIGHT) WEIGHT 
                         FROM
                               (SELECT   TS.AGENCYID,
                                         (CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
                               FROM TSUBMISSION$formId$ TS,  
                                    (SELECT APFW.AgencyId 
                                     FROM
                                          (Select Agencyid 
                                           FROM TAgency_Program_FormWhen 
                                           where Programid = '$programId$' AND 
                                                  $EM$ between CYMonthStart AND CYMonthEnd
                                           ) APFW
                                          INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
                                          INNER JOIN TState S ON A.StateId = S.StateId $LO$
                                     ) AG 
                               WHERE TS.AGENCYID = AG.AGENCYID AND 
                                     TS.PROGRAMID = '$programId$' and 
                                      TS.StatusId = 'P' and
                                     TS.OnCYMonth between $SM$ and $CM$ and
                                     TS.FORCYMONTH BETWEEN $SM$ AND $EM$                                    
                               ) MX 
                          GROUP BY AGENCYID
                          ) MA 
                      WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
                 )A
               )B
               WHERE  B.Agencyid=TS.agencyid AND B.forCYMonth=TS.ForCYMonth AND B.OnCYMonth=TS.OnCYMonth  AND ts.StatusId='p' AND TS.PROGRAMID = '$programId$'
		) C
		GROUP BY Agencyid
		) E
	ON D.Agencyid=E.AgencyId AND D.weight=E.weight
) Su
WHERE sd.SubmissionId=Su.SubmissionId
) TT
inner join TFormCell TFC on TFC.FormCellId=TT.FormCellId and TFC.ColumnNumber in ('$columnNumber$') and  ROWNUMBER='$rowNumber$'
)  FF
Group by Substring(formcellid, LEN(formcellid)-4,5),RowNumber  
		 
    ) as P
 on p.RowNumber=L.RowNumber");

			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());

			sql.Replace("$CM$", endOnCYMonth.ToString());	
			sql.Replace("$SM$",beginForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());			
			sql.Replace("$submissionTypeName$", submissionTypeName.ToString());	
			sql.Replace("$formId$", formId);
			sql.Replace("$programId$",programId);
			sql.Replace("$columnNumber$",columnNumber);
            sql.Replace("$rowNumber$",rowNumber);
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}

		//get the region based on StateID
		protected virtual DataSet GetRegion(string location)
		{
			StringBuilder sql=new StringBuilder(@" 
                                                select regionID
                                                from TState 
                                                where StateID=$LOCATION$");
			sql.Replace("$LOCATION$",location);
			DataSet ds=SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString,CommandType.Text,sql.ToString());
			return ds;
		}
        

		//get the state name based on StateID  
		protected virtual DataSet GetState(string location)
		{
			StringBuilder sql=new StringBuilder(@" 
                                                select Name
                                                from TState 
                                                where StateID=$LOCATION$");
			sql.Replace("$LOCATION$",location);
			DataSet ds=SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString,CommandType.Text,sql.ToString());
			return ds;
		}

		protected virtual SAWorksheet createOneSheet() 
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


		//the data for page format
		protected DataSet GetReportInfo(string reportID) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT programId,FormID,Name,Description from TReport where reportID='$reportID$'");				
			sql.Replace("$reportID$", reportID); 							
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 
		protected DataSet GetProgramFormInfo(string formID, string programID, int cyMonth)
		{
			string[] formArray=formID.Split(new Char[] {','});
			string formIDs="";
			StringBuilder sql = new StringBuilder(@" 
				SELECT formID, UseGrantYear, GrantYearSpan from TProgram_Form  where formID in $formIDs$ and programID='$programID$' and $CYMonth$ between CYMonthStart and CYMonthEnd
               ");	
			
			for (int i=0;i<formArray.Length;i++)
			{
				if(formIDs.Length==0)
				{
					formIDs="('"+formArray[i]+"'";
				}
				else 
				{
					formIDs=formIDs+","+ "'"+formArray[i]+"'";
				}

			}
			formIDs=formIDs+")";
			sql.Replace("$formIDs$", formIDs);
			sql.Replace("$programID$",programID);
			sql.Replace("$CYMonth$",cyMonth.ToString());
			DataSet ds= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
			
		}
         

		protected virtual void ShowData(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth, int preEndForCYMonth, int preEndOnCYmonth)
		{
		}
		protected virtual void FormatData(SAWorksheet sheet)
		{
		}

	}
}
